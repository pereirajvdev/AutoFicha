import datetime as dt
import pytest
from openpyxl import Workbook

from entrada_fichas import (ErroEntrada, criar_parser, ler_vinculos, parse_anos,
                            validar_argumentos, vinculos_de_registros)


def validar(*argv):
    return validar_argumentos(criar_parser().parse_args(list(argv)))


def planilha(tmp_path, linhas, nome="v.xlsx"):
    wb = Workbook()
    ws = wb.active
    for linha in linhas:
        ws.append(linha)
    caminho = tmp_path / nome
    wb.save(caminho)
    return caminho


D = dt.datetime


# ---------------- planilha ----------------
def test_planilha_colunas_fora_de_ordem_e_extras(tmp_path):
    p = planilha(tmp_path, [
        ["Nome", "Fim do vínculo", "Observação", "Matrícula", "Início do vínculo"],
        ["Ana", D(2019, 12, 31), "x", 2062, D(2017, 3, 1)],
        [None, None, None, None, None],                      # linha totalmente vazia
        ["Bia", "31/12/2021", None, "31205", "01/01/2021"],  # texto dd/mm/aaaa
    ])
    v = ler_vinculos(p)
    assert v == [
        {"matricula": 2062, "inicio": dt.date(2017, 3, 1), "fim": dt.date(2019, 12, 31)},
        {"matricula": 31205, "inicio": dt.date(2021, 1, 1), "fim": dt.date(2021, 12, 31)},
    ]


def test_planilha_via_argumentos(tmp_path):
    p = planilha(tmp_path, [["Matricula", "Inicio", "Fim"],
                            [1, D(2017, 1, 1), D(2018, 6, 1)],
                            [2, D(2018, 1, 1), D(2019, 1, 1)]])
    plano = validar(str(p))
    assert plano.modo == "planilha"
    assert plano.matriculas == [1, 2]
    assert plano.anos == [2017, 2018, 2019]


def test_planilha_sem_cabecalho(tmp_path):
    p = planilha(tmp_path, [[1, D(2017, 1, 1), D(2018, 1, 1)]])
    with pytest.raises(ErroEntrada, match="Cabeçalho não encontrado"):
        ler_vinculos(p)


def test_planilha_invalidos_reportam_todos_os_motivos(tmp_path):
    p = planilha(tmp_path, [
        ["Matrícula", "Início", "Fim"],
        ["abc", D(2017, 1, 1), D(2018, 1, 1)],
        [5, D(2020, 1, 1), D(2019, 1, 1)],
        [6, None, D(2019, 1, 1)],
        [7, "xx", D(2019, 1, 1)],
        [-3, D(2017, 1, 1), D(2018, 1, 1)],
        [8, D(2017, 1, 1), D(2018, 1, 1)],
    ])
    with pytest.raises(ErroEntrada) as e:
        ler_vinculos(p)
    msg = str(e.value)
    assert "linha 2" in msg and "matrícula inválida" in msg
    assert "linha 3" in msg and "posterior ao fim" in msg
    assert "linha 4" in msg and "início ausente" in msg
    assert "linha 5" in msg and "início inválido" in msg
    assert "linha 6" in msg
    assert "linha 7" not in msg


def test_planilha_so_cabecalho(tmp_path):
    p = planilha(tmp_path, [["Matrícula", "Início", "Fim"], [None, None, None]])
    with pytest.raises(ErroEntrada, match="Nenhum vínculo"):
        ler_vinculos(p)


def test_planilha_inexistente_e_corrompida(tmp_path):
    with pytest.raises(ErroEntrada, match="não encontrada"):
        validar(str(tmp_path / "nao.xlsx"))
    ruim = tmp_path / "ruim.xlsx"
    ruim.write_text("não é xlsx")
    with pytest.raises(ErroEntrada, match="Não foi possível abrir"):
        validar(str(ruim))


# ---------------- anos / --mat ----------------
def test_intervalo_e_ano_unico():
    p = validar("2017-2019", "--mat", "22057")
    assert (p.modo, p.matriculas, p.anos) == ("manual", [22057], [2017, 2018, 2019])
    p = validar("2019", "--mat", "22057")
    assert p.anos == [2019]


@pytest.mark.parametrize("texto", ["2019-2017", "17-18", "2017-", "abc", "2017/2018", "1800-1801", "2017-2200"])
def test_intervalos_invalidos(texto):
    with pytest.raises(ErroEntrada):
        parse_anos(texto)


# ---------------- registros ----------------
def test_registros_ok():
    v = vinculos_de_registros('[{"matricula":"1234","inicio":2017,"fim":2019}]')
    assert v == [{"matricula": 1234, "inicio": dt.date(2017, 1, 1), "fim": dt.date(2019, 12, 31)}]


def test_registros_plano_une_anos_e_deduplica():
    p = validar("--registros",
                '[{"matricula":"1","inicio":2017,"fim":2018},'
                '{"matricula":"1","inicio":2020,"fim":2020},'
                '{"matricula":2,"inicio":2018,"fim":2019}]')
    assert p.matriculas == [1, 2]
    assert p.anos == [2017, 2018, 2019, 2020]


@pytest.mark.parametrize("texto", ["não json", "[]", "{}", '[1]', '[{"matricula":"x","inicio":2017,"fim":2018}]',
                                   '[{"matricula":"1","inicio":2019,"fim":2018}]',
                                   '[{"matricula":"1","inicio":2017}]'])
def test_registros_invalidos(texto):
    with pytest.raises(ErroEntrada):
        vinculos_de_registros(texto)


# ---------------- combinações ----------------
JSON = '[{"matricula":"1","inicio":2017,"fim":2018}]'


@pytest.mark.parametrize("argv", [
    [],
    ["2017-2018"],                          # sem --mat
    ["--mat", "5"],                         # sem anos
    ["--mat", "0", "2017"],
    ["--registros", JSON, "--mat", "5"],
    ["--registros", JSON, "2017-2018"],
    ["--padrao", "--mat", "5"],
    ["--padrao", "2017"],
    ["--padrao", "--registros", JSON],
    ["relatorio.csv"],
    ["--pasta", "", "--padrao"],
])
def test_combinacoes_invalidas(argv):
    with pytest.raises(ErroEntrada):
        validar(*argv)


def test_mat_com_planilha(tmp_path):
    p = planilha(tmp_path, [["Matrícula", "Início", "Fim"], [1, D(2017, 1, 1), D(2017, 2, 1)]])
    with pytest.raises(ErroEntrada, match="--mat"):
        validar(str(p), "--mat", "5")


def test_pasta_arquivo_nao_e_pasta(tmp_path):
    f = tmp_path / "arq.txt"
    f.write_text("x")
    with pytest.raises(ErroEntrada, match="arquivo"):
        validar("--padrao", "--pasta", str(f))


def test_padrao_inalterado(tmp_path):
    p = validar("--padrao")
    assert (p.modo, p.matriculas, p.anos, p.pasta_base) == ("padrao", [3198], [2026], None)
    assert validar("--padrao", "--pasta", str(tmp_path)).pasta_base == tmp_path


def test_argumentos_antigos_removidos():
    with pytest.raises(SystemExit):
        criar_parser().parse_args(["--padrao", "--servidores", "x"])
