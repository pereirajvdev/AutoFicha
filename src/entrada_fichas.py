"""Entradas do AutoFicha: parser da linha de comando, validação e leitura dos vínculos.

Sem dependência de Windows/pywinauto. Tudo aqui roda ANTES de a interface do
sistema ser aberta: qualquer entrada inválida levanta ``ErroEntrada``.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import unicodedata
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook

ANO_MIN, ANO_MAX = 1900, 2100   # mesma faixa que alterar_ano() aceita no campo
MATRICULA_PADRAO = 3198         # --padrao (inalterado)
ANO_PADRAO = 2026               # --padrao (inalterado)
LINHAS_PROCURA_CABECALHO = 20

_RE_ANOS = re.compile(r"(\d{4})(?:-(\d{4}))?", re.ASCII)
_RE_DIGITOS = re.compile(r"\d+", re.ASCII)


class ErroEntrada(ValueError):
    """Entrada inválida (argumentos, planilha ou JSON)."""


@dataclass(frozen=True)
class Plano:
    modo: str                      # "padrao" | "registros" | "planilha" | "manual"
    matriculas: list
    anos: list
    pasta_base: Path | None = None


# ======================================================================
# PARSER / AJUDA
# ======================================================================

def criar_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="main.py",
        description="Exporta a Ficha Financeira (RH e Folha) em PDF.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "exemplos:\n"
            "  python main.py vinculos.xlsx\n"
            "  python main.py vinculos.xlsx --pasta \"D:\\Fichas\"\n"
            "  python main.py 2017-2024 --mat 22057\n"
            "  python main.py 2019 --mat 22057 --pasta \"D:\\Fichas\"\n"
            "  python main.py --registros "
            "'[{\"matricula\":\"1234\",\"inicio\":2017,\"fim\":2019}]' --retorno ret.json\n"
            "  python main.py --padrao\n"
        ),
    )

    entradas = parser.add_argument_group("entradas (use exatamente um modo)")
    entradas.add_argument(
        "entrada", nargs="?", metavar="PLANILHA.xlsx | AAAA-AAAA",
        help="planilha .xlsx com as colunas matrícula, início e fim do vínculo "
             "(identificadas pelo cabeçalho), OU intervalo de anos AAAA-AAAA "
             "(ou um único ano AAAA); o intervalo exige --mat",
    )
    entradas.add_argument(
        "--mat", type=int, metavar="NUMERO",
        help="matrícula do processamento manual (usada com o intervalo de anos)",
    )
    entradas.add_argument(
        "--registros", metavar="JSON",
        help='lista JSON de vínculos: [{"matricula":"1234","inicio":2017,"fim":2019}]',
    )
    entradas.add_argument(
        "--padrao", action="store_true",
        help="compatibilidade com outro plugin: matrícula 3198, ano 2026",
    )

    saida = parser.add_argument_group("saída")
    saida.add_argument(
        "--pasta", metavar="PASTA",
        help="pasta-base onde salvar os PDFs (dentro dela: <servidor>/FICHA "
             "FINANCEIRA <ano>.pdf); sem ela usa o diretório padrão",
    )

    internas = parser.add_argument_group("opções internas")
    internas.add_argument(
        "--retorno", metavar="ARQUIVO.json",
        help="grava neste JSON o resultado (status, pastas com PDFs, falhas); "
             "usado pelo painel AutoArquivo",
    )
    internas.add_argument("--perf", action="store_true",
                          help="exibe relatório de desempenho")
    internas.add_argument("--debug", action="store_true",
                          help="exibe mensagens detalhadas de diagnóstico")
    return parser


# ======================================================================
# CONVERSÕES / VALIDAÇÕES BÁSICAS
# ======================================================================

def _vazio(valor) -> bool:
    return valor is None or (isinstance(valor, str) and not valor.strip())


def _converter_matricula(valor) -> int:
    """Devolve a matrícula como int > 0 ou levanta ValueError com o motivo."""
    if _vazio(valor):
        raise ValueError("matrícula ausente")
    if isinstance(valor, bool):
        raise ValueError(f"matrícula inválida: {valor!r}")

    if isinstance(valor, int):
        numero = valor
    elif isinstance(valor, float):
        if not valor.is_integer():
            raise ValueError(f"matrícula inválida: {valor!r}")
        numero = int(valor)
    elif isinstance(valor, str):
        texto = valor.strip()
        if texto.endswith(".0") and _RE_DIGITOS.fullmatch(texto[:-2]):
            texto = texto[:-2]
        if not _RE_DIGITOS.fullmatch(texto):
            raise ValueError(f"matrícula inválida: {valor!r}")
        numero = int(texto)
    else:
        raise ValueError(f"matrícula inválida: {valor!r}")

    if numero <= 0:
        raise ValueError(f"matrícula inválida: {valor!r}")
    return numero


def _checar_ano(ano: int, rotulo: str) -> int:
    if not ANO_MIN <= ano <= ANO_MAX:
        raise ValueError(f"{rotulo} fora de {ANO_MIN}-{ANO_MAX}: {ano}")
    return ano


def _converter_ano(valor, rotulo: str) -> int:
    if _vazio(valor):
        raise ValueError(f"{rotulo} ausente")
    if isinstance(valor, bool):
        raise ValueError(f"{rotulo} inválido: {valor!r}")
    try:
        if isinstance(valor, float) and not valor.is_integer():
            raise ValueError
        ano = int(valor.strip()) if isinstance(valor, str) else int(valor)
    except (ValueError, TypeError, OverflowError):
        raise ValueError(f"{rotulo} inválido: {valor!r}") from None
    return _checar_ano(ano, rotulo)


def _converter_data(valor, rotulo: str) -> date:
    if _vazio(valor):
        raise ValueError(f"{rotulo} ausente")
    if isinstance(valor, datetime):
        data = valor.date()
    elif isinstance(valor, date):
        data = valor
    elif isinstance(valor, str):
        for formato in ("%d/%m/%Y", "%Y-%m-%d"):
            try:
                data = datetime.strptime(valor.strip(), formato).date()
                break
            except ValueError:
                continue
        else:
            raise ValueError(f"{rotulo} inválido: {valor!r} (use DD/MM/AAAA)")
    else:
        raise ValueError(f"{rotulo} inválido: {valor!r}")
    _checar_ano(data.year, rotulo)
    return data


def parse_anos(texto: str) -> list:
    """'2017-2024' ou '2017' -> lista de anos."""
    casou = _RE_ANOS.fullmatch(texto.strip())
    if not casou:
        raise ErroEntrada(
            f"Intervalo de anos inválido: {texto!r}. Use AAAA-AAAA (ou AAAA)."
        )
    inicial = int(casou.group(1))
    final = int(casou.group(2) or casou.group(1))
    try:
        _checar_ano(inicial, "ano inicial")
        _checar_ano(final, "ano final")
    except ValueError as exc:
        raise ErroEntrada(str(exc)) from None
    if inicial > final:
        raise ErroEntrada(
            f"O ano inicial ({inicial}) não pode ser posterior ao final ({final})."
        )
    return list(range(inicial, final + 1))


# ======================================================================
# PLANILHA
# ======================================================================

def _normalizar_cabecalho(valor) -> str:
    texto = unicodedata.normalize("NFKD", str(valor))
    texto = texto.encode("ascii", "ignore").decode("ascii").casefold()
    return re.sub(r"[^a-z0-9]+", " ", texto).strip()


def _papel_cabecalho(valor):
    tokens = _normalizar_cabecalho(valor).split()
    if any(t == "mat" or t.startswith("matric") for t in tokens):
        return "matricula"
    if any(t in ("inicio", "inicial", "ini") for t in tokens):
        return "inicio"
    if any(t in ("fim", "final", "termino") for t in tokens):
        return "fim"
    return None


def _localizar_cabecalho(linhas):
    """Primeira linha (entre as primeiras) que tem matrícula, início e fim."""
    for numero, linha in linhas[:LINHAS_PROCURA_CABECALHO]:
        colunas, duplicadas = {}, set()
        for indice, celula in enumerate(linha):
            if _vazio(celula):
                continue
            papel = _papel_cabecalho(celula)
            if papel is None:
                continue
            if papel in colunas:
                duplicadas.add(papel)
            else:
                colunas[papel] = indice
        if len(colunas) == 3:
            if duplicadas:
                raise ErroEntrada(
                    f"Cabeçalho ambíguo na linha {numero}: coluna(s) repetida(s): "
                    f"{', '.join(sorted(duplicadas))}."
                )
            return numero, colunas
    raise ErroEntrada(
        "Cabeçalho não encontrado: a planilha precisa ter colunas de matrícula, "
        "início e fim do vínculo (ex.: Matrícula | Início | Fim)."
    )


def ler_vinculos(caminho_excel) -> list:
    """Lê o .xlsx pelos cabeçalhos. Devolve [{matricula:int, inicio:date, fim:date}].

    Linhas completamente vazias são ignoradas (e linhas sem nenhum dos três
    campos, pois não descrevem vínculo). Qualquer vínculo inválido impede o
    processamento inteiro, com o motivo e o número da linha.
    """
    caminho = Path(caminho_excel)
    if not caminho.is_file():
        raise ErroEntrada(f"Planilha não encontrada: {caminho}")

    try:
        wb = load_workbook(caminho, read_only=True, data_only=True)
    except Exception as exc:  # arquivo corrompido, não é xlsx, sem permissão...
        raise ErroEntrada(
            f"Não foi possível abrir a planilha {caminho}: {type(exc).__name__}: {exc}"
        ) from None

    try:
        linhas = list(enumerate(wb.active.iter_rows(values_only=True), start=1))
    finally:
        wb.close()

    numero_cabecalho, colunas = _localizar_cabecalho(linhas)

    def celula(linha, papel):
        indice = colunas[papel]
        return linha[indice] if indice < len(linha) else None

    vinculos, erros = [], []
    for numero, linha in linhas:
        if numero <= numero_cabecalho:
            continue
        if all(_vazio(c) for c in linha):
            continue
        mat_bruta, ini_bruto, fim_bruto = (
            celula(linha, "matricula"), celula(linha, "inicio"), celula(linha, "fim"),
        )
        if _vazio(mat_bruta) and _vazio(ini_bruto) and _vazio(fim_bruto):
            continue

        motivos, matricula, inicio, fim = [], None, None, None
        for rotulo, bruto, conversor in (
            ("matrícula", mat_bruta, lambda v, r: _converter_matricula(v)),
            ("início", ini_bruto, _converter_data),
            ("fim", fim_bruto, _converter_data),
        ):
            try:
                valor = conversor(bruto, rotulo)
            except ValueError as exc:
                motivos.append(str(exc))
                continue
            if rotulo == "matrícula":
                matricula = valor
            elif rotulo == "início":
                inicio = valor
            else:
                fim = valor

        if not motivos and inicio > fim:
            motivos.append(f"início ({inicio:%d/%m/%Y}) posterior ao fim ({fim:%d/%m/%Y})")

        if motivos:
            erros.append(f"linha {numero}: " + "; ".join(motivos))
        else:
            vinculos.append({"matricula": matricula, "inicio": inicio, "fim": fim})

    if erros:
        raise ErroEntrada(
            "Planilha com vínculos inválidos (nada foi processado):\n  - "
            + "\n  - ".join(erros)
        )
    if not vinculos:
        raise ErroEntrada("Nenhum vínculo encontrado abaixo do cabeçalho da planilha.")
    return vinculos


# ======================================================================
# --registros
# ======================================================================

def vinculos_de_registros(texto: str) -> list:
    """JSON do painel (anos) -> mesmo formato devolvido por ler_vinculos()."""
    try:
        dados = json.loads(texto)
    except json.JSONDecodeError as exc:
        raise ErroEntrada(f"--registros não é um JSON válido: {exc}") from None
    if not isinstance(dados, list) or not dados:
        raise ErroEntrada("--registros inválido: esperada uma lista não vazia")

    vinculos, erros = [], []
    for i, item in enumerate(dados, start=1):
        if not isinstance(item, dict):
            erros.append(f"registro {i}: esperado um objeto")
            continue
        try:
            matricula = _converter_matricula(item.get("matricula"))
            inicio = _converter_ano(item.get("inicio"), "início")
            fim = _converter_ano(item.get("fim"), "fim")
            if inicio > fim:
                raise ValueError("ano inicial maior que o final")
        except ValueError as exc:
            erros.append(f"registro {i}: {exc}")
            continue
        vinculos.append({
            "matricula": matricula,
            "inicio": date(inicio, 1, 1),
            "fim": date(fim, 12, 31),
        })

    if erros:
        raise ErroEntrada("--registros inválido: " + "; ".join(erros))
    return vinculos


# ======================================================================
# PLANO (lógica única para planilha e --registros)
# ======================================================================

def plano_de_vinculos(vinculos) -> tuple:
    # Sem duplicatas, mantendo a ordem de entrada.
    matriculas = list(dict.fromkeys(v["matricula"] for v in vinculos))

    # Todas as matrículas ficam na seleção ao mesmo tempo, então a ficha de
    # cada ano é gerada UMA vez, cobrindo a união dos anos de todos os vínculos.
    anos = sorted({
        ano
        for v in vinculos
        for ano in range(v["inicio"].year, v["fim"].year + 1)
    })
    return matriculas, anos


def validar_argumentos(args) -> Plano:
    """Ponto único de validação. Levanta ErroEntrada; não toca na interface."""
    pasta_base = None
    if args.pasta is not None:
        if not args.pasta.strip():
            raise ErroEntrada("--pasta está vazio.")
        pasta_base = Path(os.path.abspath(os.path.expanduser(args.pasta.strip())))
        if pasta_base.exists() and not pasta_base.is_dir():
            raise ErroEntrada(f"--pasta aponta para um arquivo, não uma pasta: {pasta_base}")

    entrada = args.entrada.strip() if args.entrada else None

    if args.padrao:
        conflitos = [nome for nome, usado in (
            ("a entrada posicional", entrada), ("--mat", args.mat is not None),
            ("--registros", args.registros)) if usado]
        if conflitos:
            raise ErroEntrada(f"--padrao não pode ser combinado com {', '.join(conflitos)}.")
        return Plano("padrao", [MATRICULA_PADRAO], [ANO_PADRAO], pasta_base)

    if args.registros is not None:
        if entrada or args.mat is not None:
            raise ErroEntrada(
                "--registros não pode ser combinado com planilha, intervalo de anos ou --mat."
            )
        matriculas, anos = plano_de_vinculos(vinculos_de_registros(args.registros))
        return Plano("registros", matriculas, anos, pasta_base)

    if not entrada:
        if args.mat is not None:
            raise ErroEntrada("--mat exige o intervalo de anos. Exemplo: 2017-2024 --mat 22057")
        raise ErroEntrada(
            "Informe uma planilha .xlsx, um intervalo de anos com --mat, --registros ou --padrao."
        )

    if _RE_ANOS.fullmatch(entrada):
        if args.mat is None:
            raise ErroEntrada("O intervalo de anos exige --mat NUMERO.")
        try:
            matricula = _converter_matricula(args.mat)
        except ValueError as exc:
            raise ErroEntrada(f"--mat: {exc}") from None
        return Plano("manual", [matricula], parse_anos(entrada), pasta_base)

    if entrada.lower().endswith(".xlsx"):
        if args.mat is not None:
            raise ErroEntrada("--mat não pode ser combinado com planilha .xlsx.")
        matriculas, anos = plano_de_vinculos(ler_vinculos(entrada))
        return Plano("planilha", matriculas, anos, pasta_base)

    raise ErroEntrada(
        f"Entrada não reconhecida: {entrada!r}. Use um arquivo .xlsx ou anos AAAA-AAAA."
    )


def preparar_pasta_base(plano: Plano) -> None:
    """Cria a pasta-base (se informada) antes de abrir a interface."""
    if plano.pasta_base is None:
        return
    try:
        plano.pasta_base.mkdir(parents=True, exist_ok=True)
    except OSError as exc:
        raise ErroEntrada(f"Não foi possível criar/acessar --pasta {plano.pasta_base}: {exc}") from None
