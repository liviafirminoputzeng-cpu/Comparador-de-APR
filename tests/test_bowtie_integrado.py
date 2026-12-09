from io import BytesIO

from openpyxl import Workbook

from bowtie_integrado import _montar_codigos, _remapear_elemento, normalizar_cenario, parse_catalogo, parse_elements


def _xlsx(abas):
    wb = Workbook()
    wb.remove(wb.active)
    for nome, linhas in abas.items():
        ws = wb.create_sheet(nome)
        for linha in linhas:
            ws.append(linha)
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_normalizar_cenario():
    assert normalizar_cenario("1.2") == "N1.2"
    assert normalizar_cenario("N1.2") == "N1.2"
    assert normalizar_cenario("APR 7.4") == "N7.4"
    assert normalizar_cenario("") == ""


def test_lista_sem_campos_sap_nao_descarta_elemento():
    dados = _xlsx({"ELEMENTOS": [
        ("CENARIO_APR", "CENARIO_HAZOP", "BARREIRA", "SITE CODE", "ID", "TAG", "DESCRIPTION", "FLOC", "TC_LIST"),
        ("1.2", None, "B1", None, None, "PSV-01", "Válvula de alívio", None, "A1"),
        ("1.2", None, "B11", None, None, "XV-01", "Válvula", None, "A1"),
    ]})
    elementos, avisos = parse_elements(dados)
    assert len(elementos) == 1 and elementos[0]["CENARIO_APR"] == "N1.2"
    assert any("B1 a B10" in a for a in avisos)


def test_codigos_do_hazop_seguem_a_numeracao_da_apr():
    dados = _xlsx({"TC_CENARIOS": [
        ("FONTE", "CENARIO", "PERIGO / DESVIO", "CODIGO", "TIPO", "DESCRICAO"),
        ("APR", "7.4", "", "A1", "Ameaça", "Apagamento de chama"),
        ("APR", "7.4", "", "C1", "Consequência", "Explosão na fornalha"),
        ("HAZOP", "7.4", "", "A1", "Ameaça", "Passagem pelas válvulas"),
        ("HAZOP", "7.4", "", "C1", "Consequência", "Explosão na fornalha"),
    ]})
    catalogo = parse_catalogo(dados)
    ameacas, consequencias, mapa = _montar_codigos({"ID": "N7.4"}, [{"ID": "N7.4"}], catalogo)
    assert [c for c, _ in ameacas] == ["A1", "A2"]
    assert [c for c, _ in consequencias] == ["C1"]
    elemento = {"CENARIO_APR": "", "CENARIO_HAZOP": "N7.4", "TC_LIST": "A1, C1", "AMEACA_OU_CONSEQUENCIA": "A1 Passagem; C1 Explosão"}
    novo = _remapear_elemento(elemento, mapa)
    assert novo["TC_LIST"] == "A2, C1"
    assert novo["AMEACA_OU_CONSEQUENCIA"] == "A2 Passagem; C1 Explosão"
