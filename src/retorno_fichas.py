"""Registro das pastas que receberam fichas e gravação do JSON de retorno.

Sem dependência de Windows/pywinauto: pode ser testado em qualquer sistema.

Formato do arquivo (``--retorno``)::

    {
      "status": "sucesso",      # "sucesso" | "parcial" | "falha"
      "sucesso": true,          # == (status == "sucesso"); campo antigo, mantido
      "pastas_processadas": ["C:/Servidores/Servidor A"],   # só com PDF real em disco
      "total_pastas": 1,
      "total_fichas_salvas": 5,
      "falhas": [{"pasta": "C:/Servidores/Servidor A", "ano": 2019, "motivo": "..."}],
      "erro": ""                # erro geral (entrada inválida, interrupção...)
    }

- sucesso: todas as fichas pedidas foram salvas (sem falhas, sem erro).
- parcial: ao menos um PDF foi salvo, mas houve falha/erro.
- falha:   nenhum PDF foi salvo (``pastas_processadas`` fica vazio).
"""

from __future__ import annotations

import json
import os
import time
from pathlib import Path

STATUS_SUCESSO = "sucesso"
STATUS_PARCIAL = "parcial"
STATUS_FALHA = "falha"


def pdf_valido(caminho: str | Path) -> bool:
    """True se o arquivo existe e tem conteúdo (tamanho > 0)."""
    try:
        alvo = Path(caminho)
        return alvo.is_file() and alvo.stat().st_size > 0
    except OSError:
        return False


class RegistroFichas:
    """PDFs salvos por pasta (sem repetição, na ordem de processamento) e falhas."""

    def __init__(self) -> None:
        self._pdfs_por_pasta: dict[str, list[Path]] = {}
        self._falhas: list[dict] = []

    def registrar_ficha(self, pdf: str | Path) -> bool:
        """Registra um PDF salvo. Só aceita se o arquivo existir e tiver tamanho > 0.

        A pasta registrada é a do próprio PDF. Devolve False (e não registra
        nada) se o PDF não for válido em disco.
        """
        caminho = Path(pdf)
        if not pdf_valido(caminho):
            return False
        arquivos = self._pdfs_por_pasta.setdefault(caminho.parent.as_posix(), [])
        if caminho not in arquivos:  # regravar o mesmo PDF não conta duas vezes
            arquivos.append(caminho)
        return True

    def registrar_falha(self, motivo: str, ano: int | None = None,
                        pasta: str | Path | None = None) -> None:
        """Falha não cria pasta: pasta sem PDF salvo nunca entra na lista."""
        self._falhas.append({
            "pasta": Path(pasta).as_posix() if pasta is not None else None,
            "ano": ano,
            "motivo": str(motivo),
        })

    def _verificados(self) -> dict[str, list[Path]]:
        """Reconfere em disco: só pastas que ainda têm ao menos um PDF válido."""
        resultado = {}
        for pasta, arquivos in self._pdfs_por_pasta.items():
            validos = [a for a in arquivos if pdf_valido(a)]
            if validos:
                resultado[pasta] = validos
        return resultado

    @property
    def pastas(self) -> list[str]:
        return list(self._verificados())

    @property
    def total_fichas(self) -> int:
        return sum(len(v) for v in self._verificados().values())

    @property
    def falhas(self) -> list[dict]:
        return list(self._falhas)

    def para_dict(self, sucesso: bool, erro: str = "") -> dict:
        verificados = self._verificados()
        total = sum(len(v) for v in verificados.values())
        falhas = self.falhas

        if sucesso and not erro and not falhas and total > 0:
            status = STATUS_SUCESSO
        elif total > 0:
            status = STATUS_PARCIAL
        else:
            status = STATUS_FALHA
            if not erro and not falhas:
                erro = "Nenhuma ficha foi gerada."

        return {
            "status": status,
            "sucesso": status == STATUS_SUCESSO,
            "pastas_processadas": list(verificados),
            "total_pastas": len(verificados),
            "total_fichas_salvas": total,
            "falhas": falhas,
            "erro": erro,
        }


def gravar_retorno(caminho: str | Path | None, registro: RegistroFichas,
                   sucesso: bool, erro: str = "") -> bool:
    """Grava o JSON de forma atômica. Nunca lança exceção; devolve se gravou.

    Sem ``caminho`` (execução fora do painel) não faz nada e devolve True.
    """
    if not caminho:
        return True
    destino = Path(caminho)
    try:
        destino.parent.mkdir(parents=True, exist_ok=True)
        temporario = destino.with_name(destino.name + ".tmp")
        temporario.write_text(
            json.dumps(registro.para_dict(sucesso, erro), ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        os.replace(temporario, destino)  # o painel nunca vê um JSON pela metade
    except OSError as exc:
        print(f"[ERRO] Não foi possível gravar o retorno em {destino}: {exc}")
        return False
    print(f"Retorno gravado em: {destino}")
    return True


def confirmar_pdf_salvo(caminho: str | Path, a_partir_de: float,
                        limite: float = 30.0, intervalo: float = 0.3,
                        agora=time.monotonic, dormir=time.sleep) -> bool:
    """Confirma que o PDF existe, tem conteúdo, foi (re)gravado nesta tentativa e parou de crescer.

    ``a_partir_de`` é um ``time.time()`` anterior ao clique em Salvar; isso impede
    tomar por válido um PDF antigo que o salvamento não conseguiu substituir.
    A "Microsoft Print to PDF" grava de forma assíncrona, por isso há espera.
    """
    alvo = Path(caminho)
    prazo = agora() + limite
    tamanho_anterior = -1
    while True:
        try:
            info = alvo.stat()
        except OSError:
            info = None
        if info is not None and info.st_size > 0 and info.st_mtime >= a_partir_de:
            if info.st_size == tamanho_anterior:
                return True
            tamanho_anterior = info.st_size
        if agora() >= prazo:
            return False
        dormir(intervalo)
