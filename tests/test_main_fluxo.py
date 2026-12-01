"""Fluxo completo de main.main() com a interface do sistema simulada."""
import datetime as dt
import json
import pytest
from openpyxl import Workbook

import main
import retorno_fichas

NOME = "SERVIDOR TESTE"


class FakeControle:
    def __init__(self, ui, tipo):
        self.ui, self.tipo, self.texto = ui, tipo, ""
        self.handle = 1

    def rectangle(self):
        class R:  # largura > 500 => campo do nome do arquivo
            def width(self): return 600
        return R()

    def set_focus(self): pass
    def set_edit_text(self, t): self.ui.destino = t
    def window_text(self): return "Sa&lvar"

    def click(self):
        ano = self.ui.ano_atual
        if ano in self.ui.sem_pdf:
            return
        conteudo = b"" if ano in self.ui.pdf_vazio else b"%PDF-1.4 fake"
        from pathlib import Path
        Path(self.ui.destino).write_bytes(conteudo)


class FakeJanela:
    handle = 99
    def __init__(self, ui): self.ui = ui
    def set_focus(self): pass
    def descendants(self, class_name=None, **kw):
        if class_name == "Edit": return [FakeControle(self.ui, "edit")]
        if class_name == "Button": return [FakeControle(self.ui, "btn")]
        return []


class UI:
    def __init__(self):
        self.aberturas = 0
        self.matriculas, self.anos = [], []
        self.sem_pdf, self.pdf_vazio, self.excecao = set(), set(), set()
        self.matriculas_ruins = set()
        self.ano_atual = None
        self.destino = None
        self.janela = FakeJanela(self)


@pytest.fixture
def ui(monkeypatch, tmp_path):
    u = UI()
    monkeypatch.setattr(main, "DIRETORIO_PADRAO", tmp_path / "padrao")
    monkeypatch.setattr(main, "ligar_janela_ficha", lambda: setattr(u, "aberturas", u.aberturas + 1))
    monkeypatch.setattr(main, "exigir_janela", lambda *a, **k: u.janela)
    monkeypatch.setattr(main, "Controles", lambda it: [])
    monkeypatch.setattr(main, "obter_nome_funcionario", lambda j: NOME)

    def preencher(mat, c):
        u.matriculas.append(mat)
        return mat not in u.matriculas_ruins
    monkeypatch.setattr(main, "preencher_matricula", preencher)
    monkeypatch.setattr(main, "alterar_ano", lambda ano, c: u.anos.append(ano) or True)

    def ficha(nome, ano, c):
        u.ano_atual = ano
        if ano in u.excecao:
            raise RuntimeError("janela sumiu")
        return "ok" if main.salvar_pdf(nome, ano, u.janela) else "falhou"
    monkeypatch.setattr(main, "executar_ficha", ficha)

    monkeypatch.setattr(main, "confirmar_sobrescrita_pdf", lambda *a, **k: False)
    monkeypatch.setattr(main, "aguardar_fechamento", lambda *a, **k: True)
    real = retorno_fichas.confirmar_pdf_salvo
    monkeypatch.setattr(main, "confirmar_pdf_salvo",
                        lambda c, t: real(c, t, limite=0.3, intervalo=0.01))
    return u


def rodar(tmp_path, *argv):
    ret = tmp_path / "ret.json"
    try:
        main.main(list(argv) + ["--retorno", str(ret)])
        codigo = 0
    except SystemExit as e:
        codigo = e.code
    dados = json.loads(ret.read_text("utf-8")) if ret.exists() else None
    return codigo, dados


def pdfs(base):
    return sorted(p.relative_to(base).as_posix() for p in base.rglob("*.pdf"))


def planilha(tmp_path):
    wb = Workbook(); ws = wb.active
    ws.append(["Fim", "Matrícula", "Início"])
    ws.append([dt.datetime(2018, 12, 31), 1, dt.datetime(2017, 1, 1)])
    ws.append([dt.datetime(2019, 12, 31), 2, dt.datetime(2019, 1, 1)])
    p = tmp_path / "v.xlsx"; wb.save(p)
    return str(p)


# ---------- modos de entrada, com e sem --pasta ----------
def test_planilha_sem_pasta_usa_diretorio_padrao(ui, tmp_path):
    codigo, d = rodar(tmp_path, planilha(tmp_path))
    base = tmp_path / "padrao"
    assert codigo == 0 and d["status"] == "sucesso"
    assert ui.matriculas == [1, 2] and ui.anos == [2017, 2018, 2019]
    assert pdfs(base) == [f"{NOME}/FICHA FINANCEIRA {a}.pdf" for a in (2017, 2018, 2019)]
    assert d["pastas_processadas"] == [(base / NOME).as_posix()]
    assert d["total_fichas_salvas"] == 3


def test_manual_com_pasta(ui, tmp_path):
    base = tmp_path / "minha" / "base"        # não existe: é criada antes da interface
    codigo, d = rodar(tmp_path, "2018-2019", "--mat", "22057", "--pasta", str(base))
    assert codigo == 0 and ui.matriculas == [22057] and ui.anos == [2018, 2019]
    assert pdfs(base) == [f"{NOME}/FICHA FINANCEIRA {a}.pdf" for a in (2018, 2019)]
    assert not (tmp_path / "padrao").exists()  # nada no diretório padrão
    assert d["pastas_processadas"] == [(base / NOME).as_posix()]


def test_ano_unico(ui, tmp_path):
    codigo, d = rodar(tmp_path, "2019", "--mat", "5")
    assert codigo == 0 and ui.anos == [2019] and d["total_fichas_salvas"] == 1


def test_registros_com_e_sem_pasta(ui, tmp_path):
    reg = '[{"matricula":"1234","inicio":2017,"fim":2019}]'
    codigo, d = rodar(tmp_path, "--registros", reg)
    assert codigo == 0 and d["pastas_processadas"] == [(tmp_path / "padrao" / NOME).as_posix()]
    base = tmp_path / "outra"
    codigo, d = rodar(tmp_path, "--registros", reg, "--pasta", str(base))
    assert codigo == 0 and len(pdfs(base)) == 3
    assert d["pastas_processadas"] == [(base / NOME).as_posix()]


# ---------- --padrao ----------
def test_padrao_inalterado(ui, tmp_path):
    codigo, d = rodar(tmp_path, "--padrao")
    assert codigo == 0 and ui.aberturas == 1
    assert ui.matriculas == [3198] and ui.anos == [2026]
    assert pdfs(tmp_path / "padrao") == [f"{NOME}/FICHA FINANCEIRA 2026.pdf"]


def test_padrao_com_pasta(ui, tmp_path):
    codigo, _ = rodar(tmp_path, "--padrao", "--pasta", str(tmp_path / "x"))
    assert codigo == 0 and pdfs(tmp_path / "x") == [f"{NOME}/FICHA FINANCEIRA 2026.pdf"]


# ---------- retorno: nada gerado / parcial ----------
def test_nenhuma_ficha_gerada(ui, tmp_path):
    ui.sem_pdf = {2017, 2018}
    codigo, d = rodar(tmp_path, "2017-2018", "--mat", "1")
    assert codigo == 1 and d["status"] == "falha" and d["sucesso"] is False
    assert d["pastas_processadas"] == [] and d["total_pastas"] == 0
    assert {f["ano"] for f in d["falhas"]} == {2017, 2018}
    assert all(f["pasta"] == (tmp_path / "padrao" / NOME).as_posix() for f in d["falhas"])


def test_pdf_vazio_nao_conta(ui, tmp_path):
    ui.pdf_vazio = {2017}
    codigo, d = rodar(tmp_path, "2017", "--mat", "1")
    assert codigo == 1 and d["status"] == "falha" and d["pastas_processadas"] == []


def test_falha_parcial_nao_interrompe_demais_anos(ui, tmp_path):
    ui.sem_pdf = {2018}
    ui.excecao = {2019}
    codigo, d = rodar(tmp_path, "2017-2020", "--mat", "1")
    assert codigo == 1 and d["status"] == "parcial" and d["sucesso"] is False
    assert ui.anos == [2017, 2018, 2019, 2020]          # todos foram tentados
    assert d["total_fichas_salvas"] == 2
    assert d["pastas_processadas"] == [(tmp_path / "padrao" / NOME).as_posix()]
    assert {f["ano"] for f in d["falhas"]} == {2018, 2019}
    assert any("janela sumiu" in f["motivo"] for f in d["falhas"])


def test_matricula_ruim_nao_interrompe_demais(ui, tmp_path):
    ui.matriculas_ruins = {1}
    codigo, d = rodar(tmp_path, planilha(tmp_path))
    assert ui.matriculas == [1, 2] and ui.anos == [2017, 2018, 2019]
    assert codigo == 1 and d["status"] == "parcial"
    assert any("matrícula 1" in f["motivo"] for f in d["falhas"])


def test_todas_matriculas_ruins(ui, tmp_path):
    ui.matriculas_ruins = {1}
    codigo, d = rodar(tmp_path, "2017", "--mat", "1")
    assert codigo == 1 and d["status"] == "falha" and ui.anos == []


# ---------- combinações inválidas: interface NUNCA aberta ----------
JSON = '[{"matricula":"1","inicio":2017,"fim":2018}]'


@pytest.mark.parametrize("argv", [
    [], ["2017-2018"], ["--mat", "5"], ["2019-2017", "--mat", "5"],
    ["--registros", JSON, "--mat", "5"], ["--registros", "lixo"],
    ["--padrao", "--mat", "5"], ["--padrao", "--registros", JSON],
    ["inexistente.xlsx"], ["--servidores", "x", "--padrao"],
    ["--padrao", "--pasta", ""],
])
def test_invalidas_nao_abrem_interface(ui, tmp_path, argv):
    codigo, d = rodar(tmp_path, *argv)
    assert codigo == 2
    assert ui.aberturas == 0 and ui.matriculas == [] and ui.anos == []
    assert not (tmp_path / "padrao").exists()
    if d is not None:                       # erros de validação própria chegam ao painel
        assert d["status"] == "falha" and d["pastas_processadas"] == [] and d["erro"]


def test_pasta_invalida_nao_cria_nada_nem_abre(ui, tmp_path):
    f = tmp_path / "arquivo"; f.write_text("x")
    codigo, d = rodar(tmp_path, "--padrao", "--pasta", str(f))
    assert codigo == 2 and ui.aberturas == 0 and d["status"] == "falha"


# ---------- tentativas limitadas ----------
def test_executar_ficha_tentativas_limitadas(monkeypatch):
    chamadas = []
    monkeypatch.setattr(main, "clicar_ok", lambda c: True)
    monkeypatch.setattr(main, "processar_resultado", lambda n, a: chamadas.append(1) or "falhou")
    assert main.executar_ficha("X", 2019, None) == "falhou"
    assert len(chamadas) == main.MAX_TENTATIVAS_FICHA


def test_executar_ficha_ok_na_segunda(monkeypatch):
    res = iter(["erro", "ok"])
    monkeypatch.setattr(main, "clicar_ok", lambda c: True)
    monkeypatch.setattr(main, "processar_resultado", lambda n, a: next(res))
    assert main.executar_ficha("X", 2019, None) == "ok"
