import json
from retorno_fichas import RegistroFichas, gravar_retorno


def pdf(pasta, nome="FICHA FINANCEIRA 2019.pdf", conteudo=b"%PDF-1"):
    pasta.mkdir(parents=True, exist_ok=True)
    arq = pasta / nome
    arq.write_bytes(conteudo)
    return arq


def test_sucesso(tmp_path):
    r = RegistroFichas()
    assert r.registrar_ficha(pdf(tmp_path / "A"))
    d = r.para_dict(True)
    assert d["status"] == "sucesso" and d["sucesso"] is True
    assert d["pastas_processadas"] == [(tmp_path / "A").as_posix()]
    assert d["total_fichas_salvas"] == 1 and d["erro"] == ""


def test_pdf_inexistente_ou_vazio_nao_conta(tmp_path):
    r = RegistroFichas()
    assert not r.registrar_ficha(tmp_path / "B" / "x.pdf")
    assert not r.registrar_ficha(pdf(tmp_path / "C", conteudo=b""))
    d = r.para_dict(True)
    assert d["status"] == "falha" and d["pastas_processadas"] == [] and d["total_pastas"] == 0
    assert d["erro"]  # mensagem padrão


def test_parcial_mantem_detalhes_de_falha(tmp_path):
    r = RegistroFichas()
    r.registrar_ficha(pdf(tmp_path / "A", "FICHA FINANCEIRA 2018.pdf"))
    r.registrar_falha("falhou", 2019, tmp_path / "A")
    d = r.para_dict(False)
    assert d["status"] == "parcial" and d["sucesso"] is False
    assert d["pastas_processadas"] == [(tmp_path / "A").as_posix()]
    assert d["falhas"] == [{"pasta": (tmp_path / "A").as_posix(), "ano": 2019, "motivo": "falhou"}]


def test_pasta_com_pdf_apagado_depois_sai_do_retorno(tmp_path):
    r = RegistroFichas()
    arq = pdf(tmp_path / "A")
    r.registrar_ficha(arq)
    arq.unlink()
    assert r.para_dict(True)["pastas_processadas"] == []


def test_mesmo_pdf_regravado_conta_uma_vez(tmp_path):
    r = RegistroFichas()
    arq = pdf(tmp_path / "A")
    r.registrar_ficha(arq); r.registrar_ficha(arq)
    assert r.total_fichas == 1


def test_erro_geral_com_fichas_e_parcial(tmp_path):
    r = RegistroFichas()
    r.registrar_ficha(pdf(tmp_path / "A"))
    assert r.para_dict(False, "KeyboardInterrupt")["status"] == "parcial"


def test_gravar_retorno_json(tmp_path):
    r = RegistroFichas()
    r.registrar_ficha(pdf(tmp_path / "A"))
    destino = tmp_path / "out" / "ret.json"
    assert gravar_retorno(str(destino), r, True)
    assert json.loads(destino.read_text("utf-8"))["status"] == "sucesso"
    assert gravar_retorno(None, r, True)
