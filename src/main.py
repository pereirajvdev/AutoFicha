"""
Automação do Gerador de Relatórios (RH e Folha) para exportar a
Ficha Financeira em PDF.

Uso (ver `python main.py --help`):
    python main.py vinculos.xlsx                  # colunas (pelo cabeçalho): matrícula | início | fim
    python main.py 2017-2024 --mat 22057          # intervalo AAAA-AAAA (ou um ano AAAA) + matrícula
    python main.py --registros "<json>"           # [{"matricula":"1234","inicio":2017,"fim":2019}]
    python main.py --padrao                       # matrícula 3198, ano 2026 (outro plugin)

Opções: --pasta "<dir>"   pasta-base dos PDFs (<dir>/<servidor>/FICHA FINANCEIRA <ano>.pdf)
        --perf (relatório de tempos), --debug (diagnóstico detalhado)
        --retorno "<arquivo.json>"  grava status e as pastas que receberam fichas
                                    (usado pelo AutoArquivo para o "Gerar Excel das Fichas")

Toda a validação das entradas fica em entrada_fichas.py e roda ANTES de abrir
o sistema.
"""

import subprocess
import ctypes
import time
import sys
import re
from contextlib import contextmanager
from ctypes import wintypes
from functools import wraps
from pathlib import Path

from pywinauto import Desktop, keyboard, mouse

# Permite executar de qualquer diretório de trabalho (o painel usa cwd = pasta do script).
sys.path.insert(0, str(Path(__file__).resolve().parent))
from retorno_fichas import (  # noqa: E402
    RegistroFichas, confirmar_pdf_salvo, gravar_retorno, pdf_valido,
)
from entrada_fichas import (  # noqa: E402
    ErroEntrada, criar_parser, preparar_pasta_base, validar_argumentos,
)


# ======================================================================
# CONFIGURAÇÃO
# ======================================================================

TITULO_INICIAL = (
    "- Recursos Humanos e Folha de Pagamento "
    "[ Versão 3.02 - 17/06/2026 ] "
    "( 066 - RITA DE CASSIA CARVALHO BRANQUINHO )"
)
TITULO_PRINCIPAL = "PREFEITURA MUNICIPAL DE TRÊS CORAÇÕES - Recursos Humanos e Folha de Pagamento"
TITULO_GERADOR = (
    "Gerador de Relatórios "
    "( Versão: 4.0 ) - Recursos Humanos e Folha de Pagamento"
)
TITULO_ERRO = "Erro Não Previsto"
TITULO_NAO_ENCONTRADO = "Arquivo Não Encontrado"
TITULO_SAIDA_IMPRESSAO = "Salvar saída de impressão como"
TITULO_CONFIRMAR_SOBRESCRITA = "Confirmar Salvar como"
TITULO_FICHA = "Ficha_Financeira_Resumo_Geral"
TITULO_IMPRIMIR = "Imprimir"
TITULO_PREPARANDO_IMPRESSAO = "Preparando - Ficha_Financeira_Resumo_Geral"
TITULO_PREPARANDO_FICHA = "Preparando relatório - Ficha_Financeira_Resumo_Geral"
TITULO_PREPARANDO_LANCAMENTOS = "Preparando relatório - Lancamentos_Especificos__por_Ano"
TITULO_PREVIEW = "Print preview"
TITULO_TESTE = "Teste"

# Diretório padrão (usado quando --pasta não é informado).
DIRETORIO_PADRAO = Path(
    r"C:\Users\Joao Castro\Desktop\JOAO\Servidores"
)
# Pasta-base ATIVA nesta execução (--pasta ou o padrão); definida em main().
DIRETORIO_SERVIDORES = DIRETORIO_PADRAO

SCRIPT = Path(
    r"C:\Users\Joao Castro\Documents\FolhaInicio\src\main.py"
)

IMPRESSORA_PDF = "Microsoft Print to PDF"

TEMPO_FOLHA_INICIO = 180      # segundos para o FolhaInicio terminar
INTERVALO_TECLAS = 0.3        # pausa entre as teclas do atalho
ATALHO_FICHA = ("{VK_MENU}", "e", "0", "s")   # Alt (sozinho) -> E -> 0 -> S

# Coordenadas (tela) do botão de imprimir no preview.
BOTAO_PREVIEW_XY = (306, 39)

TEMPO_LIMITE = 60
TEMPO_RESULTADO = 180
INTERVALO_VERIFICACAO = 0.3
MAX_TENTATIVAS_FICHA = 3

PERF_ATIVO = False
DEBUG = False

# Pastas que receberam ao menos um PDF (preenchido em salvar_pdf, lido em main).
_REGISTRO = RegistroFichas()


# ======================================================================
# WIN32 (ctypes): enumeração rápida de janelas
# ======================================================================

_user32 = ctypes.windll.user32

_WNDENUMPROC = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)

_user32.EnumWindows.argtypes = [_WNDENUMPROC, wintypes.LPARAM]
_user32.EnumWindows.restype = wintypes.BOOL
_user32.IsWindow.argtypes = [wintypes.HWND]
_user32.IsWindow.restype = wintypes.BOOL
_user32.IsWindowVisible.argtypes = [wintypes.HWND]
_user32.IsWindowVisible.restype = wintypes.BOOL
_user32.IsHungAppWindow.argtypes = [wintypes.HWND]
_user32.IsHungAppWindow.restype = wintypes.BOOL
_user32.GetWindowTextLengthW.argtypes = [wintypes.HWND]
_user32.GetWindowTextLengthW.restype = ctypes.c_int
_user32.GetWindowTextW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
_user32.GetWindowTextW.restype = ctypes.c_int

_DESKTOP = None
_AVISOS_TRAVADA = set()


def _desktop():
    """Um único objeto Desktop durante toda a execução."""
    global _DESKTOP

    if _DESKTOP is None:
        _DESKTOP = Desktop(backend="win32")

    return _DESKTOP


# ======================================================================
# MONITORAMENTO DE DESEMPENHO
# ======================================================================

_TEMPOS = {}


def _registrar_tempo(nome, duracao):
    registro = _TEMPOS.setdefault(nome, [0, 0.0])
    registro[0] += 1
    registro[1] += duracao


@contextmanager
def medir(nome):
    """Mede o tempo de um bloco. Sem efeito se --perf estiver desligado."""
    if not PERF_ATIVO:
        yield
        return

    inicio = time.perf_counter()
    try:
        yield
    finally:
        _registrar_tempo(nome, time.perf_counter() - inicio)


def cronometrar(nome=None):
    """Decorator que mede o tempo total de uma função."""
    def decorador(func):
        rotulo = nome or func.__name__

        @wraps(func)
        def wrapper(*args, **kwargs):
            if not PERF_ATIVO:
                return func(*args, **kwargs)

            inicio = time.perf_counter()
            try:
                return func(*args, **kwargs)
            finally:
                _registrar_tempo(rotulo, time.perf_counter() - inicio)

        return wrapper

    return decorador


def imprimir_relatorio_tempos():
    if not PERF_ATIVO or not _TEMPOS:
        return

    print("\n" + "=" * 66)
    print(" RELATÓRIO DE DESEMPENHO (--perf)")
    print(" Obs.: tempos aninhados se sobrepõem; não some as linhas.")
    print("=" * 66)
    print(
        f"{'Etapa':<42}{'Chamadas':>9}{'Total (s)':>11}{'Média (s)':>11}"
    )

    for nome, (chamadas, total) in sorted(
        _TEMPOS.items(), key=lambda item: item[1][1], reverse=True
    ):
        media = total / chamadas if chamadas else 0.0
        print(f"{nome:<42}{chamadas:>9}{total:>11.2f}{media:>11.3f}")

    print("=" * 66)


def log_debug(*args):
    """Mensagens de diagnóstico; só aparecem com --debug."""
    if DEBUG:
        print(*args)


# ======================================================================
# INFRAESTRUTURA
# ======================================================================

def _janela_valida(handle, padrao=False):
    """Verifica (barato) se um handle ainda existe."""
    try:
        return bool(_user32.IsWindow(handle))
    except Exception:
        return padrao


def _janela_visivel(hwnd):
    return bool(_user32.IsWindow(hwnd)) and bool(_user32.IsWindowVisible(hwnd))


def _mesmo_titulo(a, b):
    return a.strip().casefold() == b.strip().casefold()


class Controles(list):
    """
    Lista de controles da janela principal, indexada por classe
    (construída uma única vez) e com cache de controles já localizados.

    A classe de um controle nunca muda; o texto (window_text) é lido
    na hora da busca, pois pode mudar.
    """

    def __init__(self, iteravel=()):
        super().__init__(iteravel)
        self._por_classe = {}
        self._cache = {}

        for controle in self:
            try:
                nome = controle.class_name()
            except Exception:
                continue

            self._por_classe.setdefault(nome, []).append(controle)

    def da_classe(self, nome):
        return self._por_classe.get(nome, [])

    def em_cache(self, chave, buscar):
        """Devolve o controle em cache se o handle for válido; senão busca."""
        controle = self._cache.get(chave)

        if controle is not None and _janela_valida(controle.handle):
            return controle

        controle = buscar()

        if controle is not None:
            self._cache[chave] = controle

        return controle


# ======================================================================
# LOCALIZAÇÃO DE JANELAS
# ======================================================================

def _listar_janelas_visiveis():
    """Enumera janelas de nível superior visíveis: [(hwnd, titulo), ...]."""
    resultado = []

    def callback(hwnd, _lparam):
        if _user32.IsWindowVisible(hwnd):
            tamanho = _user32.GetWindowTextLengthW(hwnd)
            if tamanho:
                buffer = ctypes.create_unicode_buffer(tamanho + 1)
                _user32.GetWindowTextW(hwnd, buffer, tamanho + 1)
                resultado.append((hwnd, buffer.value))
        return True

    proc = _WNDENUMPROC(callback)  # mantém referência viva durante a chamada
    _user32.EnumWindows(proc, 0)
    return resultado


def _buscar_janela(titulos):
    """
    UMA enumeração; retorna (hwnd, titulo_real) da primeira janela válida,
    respeitando a ordem dos títulos. Título idêntico (sem diferenciar
    maiúsculas/minúsculas). Janelas travadas são ignoradas.
    """
    candidatas = {}

    for hwnd, texto in _listar_janelas_visiveis():
        texto = texto.strip()
        candidatas.setdefault(texto.casefold(), []).append((hwnd, texto))

    for titulo in titulos:
        for hwnd, texto in candidatas.get(titulo.strip().casefold(), []):
            if _user32.IsHungAppWindow(hwnd):
                if hwnd not in _AVISOS_TRAVADA:
                    _AVISOS_TRAVADA.add(hwnd)
                    print(f"[AGUARDANDO] Janela sem resposta: {texto}")
                continue

            return hwnd, texto

    return None


def _criar_wrapper(hwnd):
    return _desktop().window(handle=hwnd).wrapper_object()


@cronometrar()
def localizar_janela(titulo_esperado):
    """Verificação única (sem espera). Retorna wrapper ou None."""
    achado = _buscar_janela([titulo_esperado])

    if achado is None:
        return None

    hwnd, titulo = achado
    log_debug(f"Janela identificada: {titulo}")
    return _criar_wrapper(hwnd)


@cronometrar()
def aguardar_janela(*titulos_esperados, time_limit=TEMPO_LIMITE):
    """
    Aguarda até que uma janela com um dos títulos apareça.
    Retorna o wrapper (seguindo a ordem dos títulos) ou None no timeout.
    """
    print(f"Aguardando uma das janelas: {', '.join(titulos_esperados)}")

    limite = time.monotonic() + time_limit

    while True:
        with medir("enumerar janelas"):
            achado = _buscar_janela(titulos_esperados)

        if achado is not None:
            hwnd, titulo = achado
            print(f"Janela identificada: {titulo}")
            return _criar_wrapper(hwnd)

        if time.monotonic() >= limite:
            break

        time.sleep(INTERVALO_VERIFICACAO)

    print(
        f"Nenhuma janela válida apareceu em {time_limit} segundos: "
        f"{', '.join(titulos_esperados)}"
    )
    return None


def exigir_janela(*titulos_esperados, time_limit=TEMPO_LIMITE):
    janela = aguardar_janela(*titulos_esperados, time_limit=time_limit)

    if janela is None:
        raise RuntimeError(
            "Janela não encontrada: " + ", ".join(titulos_esperados)
        )

    return janela


def aguardar_fechamento(hwnd, time_limit=10):
    """Espera até a janela deixar de existir/ficar visível."""
    limite = time.monotonic() + time_limit

    while _janela_visivel(hwnd) and time.monotonic() < limite:
        time.sleep(INTERVALO_VERIFICACAO)

    return not _janela_visivel(hwnd)


def _construir_arvore_janelas():
    """
    Enumera as janelas uma única vez (Desktop win32), aplica os filtros originais
    e monta a hierarquia (filhas via GA_PARENT, proprietárias via GW_OWNER).

    Retorna (nos, raizes, raiz_de):
      nos     : {hwnd: {"titulo": str, "filhos": [hwnd, ...]}}  (ordem de enumeração)
      raizes  : [hwnd, ...] janelas sem relação com outra janela exibida
      raiz_de : {hwnd: hwnd_da_raiz} árvore à qual cada janela pertence
    """

    ignorar = {
        "lidDialog",
        "DataSetValidDialog",
        "Chart editor",
        "Editor de Cross-tab",
        "Dictionary editor",
        "Rich Edit",
        "Task Host Window",
        "CDA Server",
        "RadeonSoftware",
        "WUIconWindow",
        "OneDrive",
        "ad_msg_wnd",
        "Window",
        "Program Manager",
        "Default IME",
        "M",
    }

    user32 = ctypes.WinDLL("user32", use_last_error=True)
    user32.GetWindow.argtypes = [wintypes.HWND, wintypes.UINT]
    user32.GetWindow.restype = wintypes.HWND
    user32.GetAncestor.argtypes = [wintypes.HWND, wintypes.UINT]
    user32.GetAncestor.restype = wintypes.HWND
    user32.GetDesktopWindow.argtypes = []
    user32.GetDesktopWindow.restype = wintypes.HWND

    GW_OWNER = 4
    GA_PARENT = 1
    desktop_hwnd = user32.GetDesktopWindow()

    # 1) Descoberta + filtros originais
    nos = {}
    ordem = []
    try:
        janelas = Desktop(backend="win32").windows()
    except Exception:
        janelas = []

    for janela in janelas:
        try:
            titulo = janela.window_text().strip()

            if not titulo:
                continue

            if titulo in ignorar:
                continue

            if "GDI+ Window" in titulo:
                continue

            if "cmd.exe" in titulo.lower():
                continue

            if "C:\\Windows" in titulo:
                continue

            if "AMD" in titulo:
                continue

            if "Microsoft" in titulo:
                continue

            if "Realtek" in titulo:
                continue

            if "Bluetooth" in titulo:
                continue

            if "HiddenFax" in titulo:
                continue

            if ".NET-BroadcastEventWindow" in titulo:
                continue

            hwnd = janela.handle
            if hwnd in nos:
                continue

            nos[hwnd] = {"titulo": titulo, "filhos": []}
            ordem.append(hwnd)

        except Exception:
            # janela deixou de existir durante a consulta
            pass

    # 2) Relação direta: filha real (GA_PARENT) > proprietária (GW_OWNER)
    def pai_direto(hwnd):
        pai = user32.GetAncestor(hwnd, GA_PARENT)
        if pai and pai != desktop_hwnd:
            return pai
        return user32.GetWindow(hwnd, GW_OWNER) or None

    # 3) Sobe a cadeia até um ancestral presente entre as janelas descobertas
    def resolver_pai(hwnd):
        visitados = {hwnd}
        candidato = pai_direto(hwnd)
        while candidato and candidato not in visitados:
            if candidato in nos:
                return candidato
            visitados.add(candidato)
            candidato = pai_direto(candidato)
        return None

    pais = {}
    raizes = []
    for hwnd in ordem:
        try:
            pai = resolver_pai(hwnd)
        except Exception:
            pai = None
        pais[hwnd] = pai
        if pai is None:
            raizes.append(hwnd)
        else:
            nos[pai]["filhos"].append(hwnd)

    # 4) Raiz de cada janela (com memoização e proteção contra ciclos)
    raiz_de = {}
    for hwnd in ordem:
        if hwnd in raiz_de:
            continue
        caminho = []
        atual = hwnd
        while atual is not None and atual not in raiz_de and atual not in caminho:
            caminho.append(atual)
            atual = pais[atual]
        raiz = raiz_de[atual] if atual in raiz_de else caminho[-1]
        for h in caminho:
            raiz_de[h] = raiz

    return nos, raizes, raiz_de


def deve_ser_resetado(*titulos):
    """
    True  -> alguma árvore encontrada possui janela não informada.
    False -> nenhuma árvore encontrada possui janela não informada.
    """

    alvo = {str(t).strip() for t in titulos}

    print("\n" + "=" * 70)
    print("[ARVORE] Verificando existência de janelas inesperadas")
    print("=" * 70)

    print(f"[ALVO] {alvo}")

    if not alvo:
        print("[AVISO] Nenhum título informado.")
        return False

    try:
        nos, raizes, raiz_de = _construir_arvore_janelas()

        print(f"[INFO] Janelas identificadas: {len(nos)}")
        print(f"[INFO] Árvores identificadas: {len(raizes)}")

        encontrados = {
            h: no
            for h, no in nos.items()
            if no["titulo"].strip() in alvo
        }

        # Regra obrigatória: nenhum título encontrado -> False imediato.
        # Outras janelas independentes nunca são motivo para retornar True.
        if not encontrados:
            print("\n[RESULTADO] True")
            print("[MOTIVO] Nenhum dos títulos informados foi encontrado.")
            return True

        # A partir daqui pelo menos um título foi confirmado.
        arvores = {raiz_de[h] for h in encontrados}

        print(f"\n[ENCONTRADOS] {len(encontrados)}")

        for hwnd, no in encontrados.items():
            raiz = raiz_de[hwnd]
            print(
                f"  [OK] {no['titulo']} "
                f"| HWND={hwnd} "
                f"| Raiz={nos[raiz]['titulo']}"
            )

        print(f"\n[INFO] Árvores relevantes: {len(arvores)}")

        inesperadas = []

        for hwnd, no in nos.items():
            raiz = raiz_de[hwnd]

            if raiz not in arvores:
                continue

            titulo = no["titulo"].strip()

            if titulo not in alvo:
                inesperadas.append((hwnd, titulo, raiz))

        if inesperadas:
            print(f"\n[ALERTA] {len(inesperadas)} janela(s) inesperada(s):")

            for hwnd, titulo, raiz in inesperadas:
                print(f"  [!] {titulo} | HWND={hwnd}")
                print(f"      Árvore: {nos[raiz]['titulo']}")

            print("\n[RESULTADO] True")
            print("[MOTIVO] Existem janelas fora dos títulos informados.")
            input("Verificar...")
            return True

        print("\n[RESULTADO] False")
        print("[MOTIVO] Todas as janelas das árvores correspondentes foram autorizadas.")

        return False

    except Exception as erro:
        print(f"\n[ERRO] Falha ao verificar árvore: {erro}")
        raise

    finally:
        print("=" * 70 + "\n")


# ======================================================================
# CONTROLES E AÇÕES
# ======================================================================

@cronometrar()
def clicar_controle(janela, texto):
    for controle in janela.descendants():
        try:
            if controle.window_text() == texto:
                controle.click()
                return True
        except Exception:
            pass

    return False


def tratar_erro(janela_erro):
    """Clica em 'Não' na janela 'Erro Não Previsto' já localizada."""

    # seta foco, dá tab e dá enter
    janela_erro.set_focus()

    keyboard.send_keys("{TAB}")
    keyboard.send_keys("{ENTER}")

    print("Fechada a janela de erro")

    # identifica a Preparando relatório - Ficha_Financeira_Resumo_Geral e fecha
    janela = aguardar_janela(TITULO_PREPARANDO_FICHA)
    janela.close()

    janela = exigir_janela(TITULO_GERADOR)
    janela.set_focus()

    return True


@cronometrar()
def alterar_ano(ano, controles):
    """Preenche o campo do ano. Retorna True se o valor ficou correto."""

    def buscar():
        # Só percorre os TcxCustomInnerTextEdit (índice por classe).
        for controle in controles.da_classe("TcxCustomInnerTextEdit"):
            try:
                texto = controle.window_text().strip()

                if texto.isdigit() and 1900 <= int(texto) <= 2100:
                    return controle
            except Exception:
                pass

        return None

    # O campo é achado uma vez e reaproveitado: depois da primeira
    # alteração, outro campo numérico poderia casar com o filtro.
    campo_ano = controles.em_cache("campo_ano", buscar)

    if campo_ano is None:
        print("Campo do ano não encontrado.")
        return False

    print("Alterando ano:", campo_ano.window_text().strip(), "->", ano)

    campo_ano.set_focus()
    campo_ano.type_keys("^a")
    campo_ano.type_keys(str(ano))

    valor = campo_ano.window_text().strip()

    if valor != str(ano):
        print(f"ATENÇÃO: campo do ano ficou com {valor!r}, esperado {ano}.")
        return False

    return True


@cronometrar()
def clicar_ok(controles):
    def buscar():
        for controle in controles.da_classe("TBitBtn"):
            try:
                if controle.window_text() == "&OK":
                    return controle
            except Exception:
                pass

        return None

    botao_ok = controles.em_cache("botao_ok", buscar)

    if botao_ok is None:
        print("Botão OK não encontrado.")
        return False

    print("Clicando em OK...")
    botao_ok.click()
    return True


def clicar_botao_preview():
    x, y = BOTAO_PREVIEW_XY
    print(f"Clicando no botão do preview em ({x}, {y})...")
    mouse.click(coords=(x, y))


# ======================================================================
# RESULTADO / PREVIEW
# ======================================================================

@cronometrar()
def fechar_preview(aguardar=True):
    """
    aguardar=True : espera a janela aparecer (até TEMPO_LIMITE).
    aguardar=False: fecha só se ela já estiver aberta, sem esperar.
    """
    try:
        if aguardar:
            janela = aguardar_janela(TITULO_FICHA)
        else:
            janela = localizar_janela(TITULO_FICHA)

        if janela is None:
            print("Preview já estava fechado.")
            return True

        janela.set_focus()
        print("Fechando preview...")
        janela.close()
        print("Preview fechado.")
        return True

    except Exception as e:
        print("Erro ao fechar o preview:", e)
        return False


@cronometrar()
def processar_resultado(nome_funcionario, ano):
    """
    Após clicar em OK pode aparecer: erro, arquivo não encontrado ou preview.

    Retorna: "preview" | "erro" | "nao_encontrado" | "falhou" | "sem_janela"
    """
    print("Aguardando resultado...")

    janela = aguardar_janela(
        TITULO_ERRO,
        TITULO_NAO_ENCONTRADO,
        TITULO_FICHA,
        time_limit=TEMPO_RESULTADO,
    )

    if janela is None:
        return "sem_janela"

    janela.set_focus()
    titulo = janela.window_text()

    if _mesmo_titulo(titulo, TITULO_NAO_ENCONTRADO):
        input("Sistema possivelmente caiu, aguarde estabilidade e tecle ENTER. ")

        try:
            janela.close()
        except Exception:
            pass

        return "nao_encontrado"

    if _mesmo_titulo(titulo, TITULO_ERRO):
        tratar_erro(janela)
        return "erro"

    # Preview da ficha
    print("Relatório aberto no preview.")

    try:
        clicar_botao_preview()
        salvo = imprimir_como_pdf(nome_funcionario, ano)
    finally:
        # Fecha o preview em qualquer caso, sem esperar por ele.
        fechar_preview(aguardar=False)

    return "ok" if salvo else "falhou"


@cronometrar()
def executar_ficha(nome_funcionario, ano, controles):
    """
    Clica em OK e trata o resultado. Se nenhuma janela aparecer, fecha o
    aviso de preparação e tenta de novo, no máximo MAX_TENTATIVAS_FICHA
    vezes (antes repetia sem limite). Devolve "ok" (PDF salvo) ou o
    último resultado de falha.
    """
    resultado = "falhou"

    for tentativa in range(1, MAX_TENTATIVAS_FICHA + 1):
        if not clicar_ok(controles):
            return "falhou"

        resultado = processar_resultado(nome_funcionario, ano)

        if resultado == "ok":
            print("[OK] Processamento concluído.")
            return resultado

        if resultado == "sem_janela":
            print(f"[ERRO] Nenhuma janela apareceu")
            janela = aguardar_janela(TITULO_PREPARANDO_IMPRESSAO)
            if janela is not None:
                janela.set_focus()
                janela.close()

        print(f"[AVISO] Ano {ano}: tentativa {tentativa}/{MAX_TENTATIVAS_FICHA} "
              f"sem PDF salvo ({resultado}).")

    return resultado


# ======================================================================
# IMPRESSÃO / PDF
# ======================================================================

def listar_combos_impressao(janela):
    """Diagnóstico (--debug): lista as ComboBoxes da janela de impressão."""
    print("\nCOMBOBOXES ENCONTRADAS")
    print("=" * 70)

    combos = janela.descendants(class_name="TComboBox")
    print(f"Quantidade: {len(combos)}\n")

    for i, combo in enumerate(combos):
        try:
            print("-" * 70)
            print(f"COMBO [{i}] handle={combo.handle} "
                  f"texto={combo.window_text()!r}")

            for j, item in enumerate(combo.texts()):
                print(f"  [{j}] {item!r}")

        except Exception as e:
            print(f"Erro na ComboBox [{i}]: {e}")


@cronometrar()
def imprimir_como_pdf(nome_funcionario, ano):
    print("Aguardando janela de impressão...")

    janela = aguardar_janela(TITULO_IMPRIMIR)

    if janela is None:
        print("Janela de impressão não apareceu.")
        return False

    janela.set_focus()
    log_debug("Handle:", janela.handle)

    if DEBUG:
        listar_combos_impressao(janela)

    # Localiza a ComboBox da impressora (só TComboBox são envolvidos)
    combo_impressora = None

    for controle in janela.descendants(class_name="TComboBox"):
        try:
            if IMPRESSORA_PDF in controle.texts():
                combo_impressora = controle
                break
        except Exception:
            pass

    if combo_impressora is None:
        print("ComboBox da impressora não encontrada.")
        return False

    print(f"Selecionando {IMPRESSORA_PDF}...")

    try:
        combo_impressora.select(IMPRESSORA_PDF)
    except Exception as e:
        print("Erro ao selecionar impressora:", e)
        return False

    time.sleep(0.05)

    # Botão OK
    botao_ok = None

    for controle in janela.descendants(class_name="TButton"):
        try:
            if controle.window_text() == "OK":
                botao_ok = controle
                break
        except Exception:
            pass

    if botao_ok is None:
        print("Botão OK da impressão não encontrado.")
        return False

    print("Clicando em OK da impressão...")
    botao_ok.click()

    janela_salvar = aguardar_janela(TITULO_SAIDA_IMPRESSAO)

    if janela_salvar is None:
        print("Janela de salvamento não apareceu.")
        return False

    janela_salvar.set_focus()

    return salvar_pdf(nome_funcionario, ano, janela_salvar)


def caminho_pdf(pasta_servidor, ano):
    """Caminho do PDF de um ano: <pasta do servidor>/FICHA FINANCEIRA <ano>.pdf."""
    return Path(pasta_servidor) / f"FICHA FINANCEIRA {ano}.pdf"


@cronometrar()
def salvar_pdf(nome_funcionario, ano, janela):
    pasta_servidor = DIRETORIO_SERVIDORES / nome_funcionario
    pasta_servidor.mkdir(parents=True, exist_ok=True)

    caminho_arquivo = caminho_pdf(pasta_servidor, ano)

    print("Arquivo:", caminho_arquivo)

    # Campo grande de nome do arquivo
    campo_nome = None

    for controle in janela.descendants(class_name="Edit"):
        try:
            if controle.rectangle().width() > 500:
                campo_nome = controle
                break
        except Exception:
            pass

    if campo_nome is None:
        print("Campo do nome do arquivo não encontrado.")
        return False

    campo_nome.set_focus()
    campo_nome.set_edit_text(str(caminho_arquivo))

    # Botão Salvar
    botao_salvar = None

    for controle in janela.descendants(class_name="Button"):
        try:
            if controle.window_text() == "Sa&lvar":
                botao_salvar = controle
                break
        except Exception:
            pass

    if botao_salvar is None:
        print("Botão Salvar não encontrado.")
        return False

    hwnd_salvar = janela.handle

    # Margem de 2 s para a granularidade do relógio do sistema de arquivos.
    inicio_salvamento = time.time() - 2

    print("Clicando em Salvar...")
    botao_salvar.click()

    confirmar_sobrescrita_pdf(hwnd_salvar)

    # Espera o diálogo de salvamento sumir antes de seguir.
    if not aguardar_fechamento(hwnd_salvar):
        print("ATENÇÃO: janela de salvamento continua aberta.")
        return False

    # O fechamento do diálogo não prova que o PDF existe: confirma em disco.
    if not confirmar_pdf_salvo(caminho_arquivo, inicio_salvamento):
        print(f"ATENÇÃO: o PDF não foi encontrado após salvar: {caminho_arquivo}")
        return False

    # Só entra no retorno se o arquivo existir e tiver tamanho > 0.
    if not _REGISTRO.registrar_ficha(caminho_arquivo):
        print(f"ATENÇÃO: PDF ausente ou vazio, não contabilizado: {caminho_arquivo}")
        return False

    print("PDF salvo.")
    return True


@cronometrar()
def confirmar_sobrescrita_pdf(hwnd_salvar=None, time_limit=5):
    """
    Clica em "&Sim" se aparecer "Confirmar Salvar como".

    Se a janela de salvamento fechar sem a confirmação ter aparecido,
    o arquivo era novo: encerra na hora em vez de esperar o limite todo.
    """
    print("Verificando confirmação de sobrescrita...")

    limite = time.monotonic() + time_limit

    while time.monotonic() < limite:
        achado = _buscar_janela([TITULO_CONFIRMAR_SOBRESCRITA])

        if achado is not None:
            janela = _criar_wrapper(achado[0])

            for botao in janela.descendants(class_name="Button"):
                try:
                    if botao.window_text().strip() == "&Sim":
                        botao.click()
                        print("Sobrescrita confirmada.")
                        return True
                except Exception:
                    pass

            print('Janela de confirmação sem botão "&Sim".')

        if hwnd_salvar is not None and not _janela_valida(hwnd_salvar, True):
            print("Janela de salvamento fechada sem pedir confirmação.")
            return False

        time.sleep(0.1)

    print("Confirmação de sobrescrita não apareceu.")
    return False


# ======================================================================
# FUNCIONÁRIO / MATRÍCULA
# ======================================================================

_CACHE_LISTBOX = {}


def _obter_listboxes(janela):
    """TListBox da janela principal, com cache revalidado por handle."""
    cache = _CACHE_LISTBOX.get(janela.handle)

    if cache and all(_janela_valida(lb.handle) for lb in cache):
        return cache

    listboxes = janela.descendants(class_name="TListBox")
    _CACHE_LISTBOX[janela.handle] = listboxes
    return listboxes


def perguntar(mensagem):
    """input() só quando há terminal; pelo painel, falha com mensagem clara."""
    if not sys.stdin or not sys.stdin.isatty():
        raise RuntimeError(
            f"{mensagem.strip()} (sem terminal interativo: resolva e execute de novo)"
        )
    return input(mensagem)


@cronometrar()
def obter_nome_funcionario(janela):
    for listbox in _obter_listboxes(janela):
        try:
            for item in listbox.texts():
                item = item.strip()

                if " - " not in item:
                    continue

                codigo, nome = item.split(" - ", 1)

                if codigo.strip().isdigit() and nome.strip():
                    return nome.strip()

        except Exception:
            pass

    print("Nome do funcionário não encontrado.")
    return input("Digite o nome a ser considerado: ").strip()


def _obter_campo_matricula(controles):
    """Localiza (uma vez) o TelLookupCombo da aba 'Funcionário'."""

    def buscar():
        aba = None

        for controle in controles.da_classe("TcxTabSheet"):
            try:
                if controle.window_text().strip() == "Funcionário":
                    aba = controle
                    break
            except Exception:
                pass

        if aba is None:
            print("Aba 'Funcionário' não encontrada.")
            return None

        combos = aba.descendants(class_name="TelLookupCombo")
        print(f"TelLookupCombo encontrados na aba: {len(combos)}")

        if not combos:
            print("Nenhum TelLookupCombo na aba 'Funcionário'.")
            return None

        if len(combos) > 1:
            print(
                "ATENÇÃO: vários TelLookupCombo na aba 'Funcionário'; "
                "usando o primeiro (matrícula)."
            )

        if DEBUG:
            for combo in combos:
                try:
                    rect = combo.rectangle()
                    print(
                        f"TelLookupCombo | texto={combo.window_text()!r} | "
                        f"pos=({rect.left},{rect.top}) | "
                        f"tam=({rect.width()}x{rect.height()})"
                    )
                except Exception:
                    pass

        return combos[0]

    return controles.em_cache("campo_matricula", buscar)


def normalizar_matricula(valor):
    """
    Normaliza a matrícula para seis dígitos, completando com zeros à esquerda.

    Exemplos:
        2062    -> 002062
        31205   -> 031205
        002062  -> 002062
        2062.0  -> 002062
    """
    if valor is None:
        return None

    texto = str(valor).strip()

    if not texto:
        return None

    # Remove o .0 de valores numéricos lidos como float.
    if texto.endswith(".0") and texto[:-2].isdigit():
        texto = texto[:-2]

    # Mantém somente os números.
    numeros = re.sub(r"\D", "", texto)

    if not numeros:
        return None

    return numeros.zfill(6)


@cronometrar()
def preencher_matricula(matricula, controles):
    janela = aguardar_janela(TITULO_GERADOR)

    if janela is None:
        return False

    janela.set_focus()

    campo = _obter_campo_matricula(controles)

    if campo is None:
        return False

    campo.set_focus()
    campo.type_keys("^a")
    campo.type_keys(normalizar_matricula(matricula))
    time.sleep(.5)
    campo.type_keys("{ENTER}")

    print("Matrícula preenchida e confirmada:", matricula)
    return True


# =========================================================================
# SISTEMA DE ABERTURA DA JANELA DE FICHA FINANCEIRA - GERADOR DE RELATORIOS
# =========================================================================
def folhaInicio():

    print()
    print("=" * 80)
    print("EXECUTANDO FOLHA INÍCIO")
    print("=" * 80)

    print(f"Script: {SCRIPT}")
    print(f"Existe: {SCRIPT.exists()}")
    print(f"Diretório: {SCRIPT.parent}")
    print(f"Diretório existe: {SCRIPT.parent.exists()}")

    if not SCRIPT.exists():

        print(
            "ERRO: main.py do FolhaInicio não encontrado."
        )

        return None

    if not SCRIPT.parent.is_dir():

        print(
            "ERRO: diretório do FolhaInicio inválido."
        )

        return None

    processo = subprocess.Popen(
        ["python", str(SCRIPT)],
        cwd=str(SCRIPT.parent)
    )

    return processo


@cronometrar()
def ligar_janela_ficha():
    """Abre o sistema (FolhaInicio) e chega ao Gerador pelos atalhos de menu."""

    # verificação rápida se está ligada a outra janela
    if deve_ser_resetado(
        TITULO_INICIAL,
        TITULO_TESTE,
        TITULO_PRINCIPAL,
        TITULO_PREPARANDO_FICHA,
        TITULO_PREPARANDO_LANCAMENTOS,
        TITULO_PREVIEW
    ):
        folha_iniciada = False
        while not folha_iniciada:
            try:
                processo = folhaInicio()

                if processo is None:
                    raise RuntimeError("Não foi possível iniciar o FolhaInicio.")

                print(f"Aguardando o FolhaInicio terminar (até {TEMPO_FOLHA_INICIO} s)...")

                try:
                    codigo = processo.wait(timeout=TEMPO_FOLHA_INICIO)
                except subprocess.TimeoutExpired:
                    processo.terminate()
                    raise TimeoutError(
                        f"O FolhaInicio não terminou em {TEMPO_FOLHA_INICIO} segundos."
                    )

                if codigo != 0:
                    raise RuntimeError(
                        f"O FolhaInicio terminou com erro (código {codigo})."
                    )
                folha_iniciada = True
            except:
                pass

            print("FolhaInicio concluído.")

    janela = exigir_janela(TITULO_INICIAL)
    janela.set_focus()

    for tecla in ATALHO_FICHA:
        keyboard.send_keys(tecla, vk_packet=False)
        time.sleep(INTERVALO_TECLAS)

    return exigir_janela(TITULO_GERADOR)


# ======================================================================
# EXECUÇÃO
# ======================================================================

@cronometrar("main")
def executar(plano):
    """Processa o plano (já validado). Devolve True só se não houve nenhuma falha."""
    matriculas, anos = plano.matriculas, plano.anos

    print(f"Matrículas: {matriculas}")
    print(f"Anos: {anos}\n")

    print(f"Esperando janela: {TITULO_GERADOR}\n")
    janela = exigir_janela(TITULO_GERADOR)
    janela.set_focus()

    # Controles coletados uma única vez e indexados por classe.
    controles = Controles(janela.descendants())

    print("=" * 70)
    print("ETAPA 1: PREENCHER AS MATRÍCULAS")
    print("=" * 70)

    preenchidas = []

    for indice, matricula in enumerate(matriculas, start=1):
        print(f"[{indice}/{len(matriculas)}] Matrícula: {matricula}")

        try:
            preenchida = preencher_matricula(matricula, controles)
        except Exception as exc:
            print(f"ERRO ao preencher a matrícula {matricula}: {type(exc).__name__}: {exc}")
            preenchida = False

        # Uma matrícula com problema não impede as demais.
        if not preenchida:
            print(f"ERRO ao preencher a matrícula {matricula}. Seguindo com as demais.")
            _REGISTRO.registrar_falha(f"matrícula {matricula} não preenchida")
            continue

        preenchidas.append(matricula)

    if not preenchidas:
        print("Nenhuma matrícula foi preenchida. Processamento interrompido.")
        return False

    # O nome não muda entre os anos: lido uma vez.
    nome_funcionario = obter_nome_funcionario(janela)
    print("Funcionário:", nome_funcionario)
    pasta_servidor = DIRETORIO_SERVIDORES / nome_funcionario

    print()
    print("=" * 70)
    print("ETAPA 2: PROCESSAR OS ANOS")
    print("=" * 70)

    tempos_ano = {}

    for indice, ano in enumerate(anos, start=1):
        print()
        print("#" * 70)
        print(f"ANO {ano} ({indice}/{len(anos)})")
        print("#" * 70)

        inicio_ano = time.perf_counter()

        # Falha em um ano é registrada e o próximo ano segue.
        try:
            if not alterar_ano(ano, controles):
                resultado = "ano não alterado"
            else:
                resultado = executar_ficha(nome_funcionario, ano, controles)
        except Exception as exc:
            resultado = f"erro: {type(exc).__name__}: {exc}"

        # "ok" só vale com o PDF do ano realmente em disco (existe e tamanho > 0).
        if resultado == "ok" and not pdf_valido(caminho_pdf(pasta_servidor, ano)):
            resultado = "PDF ausente ou vazio após salvar"

        tempos_ano[ano] = time.perf_counter() - inicio_ano
        print(f"Tempo do ano {ano}: {tempos_ano[ano]:.2f} s")

        if resultado != "ok":
            _REGISTRO.registrar_falha(str(resultado), ano, pasta_servidor)

    print()
    print("=" * 70)
    print("PROCESSAMENTO FINALIZADO.")

    if tempos_ano:
        media = sum(tempos_ano.values()) / len(tempos_ano)
        print(f"Tempo médio por ano: {media:.2f} s")

    print(f"Fichas salvas: {_REGISTRO.total_fichas} "
          f"em {len(_REGISTRO.pastas)} pasta(s)")

    falhas = _REGISTRO.falhas

    if falhas:
        print("Falhas registradas:")
        for falha in falhas:
            alvo = f"ano {falha['ano']}" if falha["ano"] is not None else "geral"
            print(f"  - {alvo}: {falha['motivo']}")
    else:
        print("Todos os anos foram processados com sucesso.")

    print("=" * 70)

    return not falhas


def main(argv=None):
    global PERF_ATIVO, DEBUG, DIRETORIO_SERVIDORES, _REGISTRO

    parser = criar_parser()
    args = parser.parse_args(argv)

    PERF_ATIVO = args.perf
    DEBUG = args.debug
    _REGISTRO = RegistroFichas()

    # Toda a validação acontece ANTES de abrir ou controlar o sistema.
    try:
        plano = validar_argumentos(args)
        preparar_pasta_base(plano)
    except ErroEntrada as exc:
        # O painel recebe o motivo no JSON (status "falha"), além do código 2.
        gravar_retorno(args.retorno, _REGISTRO, False, f"Entrada inválida: {exc}")
        parser.error(str(exc))

    DIRETORIO_SERVIDORES = plano.pasta_base or DIRETORIO_PADRAO

    if plano.modo == "padrao":
        print("MODO PADRÃO")

    print(f"Pasta-base dos PDFs: {DIRETORIO_SERVIDORES}")

    inicio_execucao = time.perf_counter()

    ok = False
    erro_geral = ""
    retorno_gravado = True
    try:
        ligar_janela_ficha()
        ok = executar(plano)
    except BaseException as exc:  # inclui Ctrl+C
        erro_geral = f"{type(exc).__name__}: {exc}" if str(exc) else type(exc).__name__
        raise
    finally:
        tempo_total = time.perf_counter() - inicio_execucao

        print("\n" + "=" * 60)
        print(f" TEMPO TOTAL DE EXECUÇÃO: {tempo_total:.2f} segundos")
        print("=" * 60)

        # Detalhamento por etapa (só com --perf)
        imprimir_relatorio_tempos()

        # Sempre grava (mesmo sem fichas ou com erro), para o painel distinguir
        # "terminou sem resultados" de "não retornou nada".
        if not ok and not erro_geral and not _REGISTRO.falhas:
            erro_geral = "Processamento interrompido antes de concluir."
        retorno_gravado = gravar_retorno(args.retorno, _REGISTRO, bool(ok), erro_geral)

    if not ok or not retorno_gravado:
        sys.exit(1)

if __name__ == "__main__":
    main()
