from io import BytesIO

from openpyxl import Workbook

from bowtie_integrado import (_montar_codigos, _remapear_elemento, agrupar_eventos_topo, excel_matriz_bt, ler_correlacoes,
    nome_evento_topo, normalizar_cenario, parse_catalogo, parse_elements)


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
    ameacas, consequencias, mapa, _, _ = _montar_codigos([{"ID": "N7.4"}], [{"ID": "N7.4"}], catalogo)
    assert [c for c, _ in ameacas] == ["A1", "A2"]
    assert [c for c, _ in consequencias] == ["C1"]
    elemento = {"CENARIO_APR": "", "CENARIO_HAZOP": "N7.4", "TC_LIST": "A1, C1", "AMEACA_OU_CONSEQUENCIA": "A1 Passagem; C1 Explosão"}
    novo = _remapear_elemento(elemento, mapa)
    assert novo["TC_LIST"] == "A2, C1"


def test_agrupamento_e_nome_do_evento_topo():
    aprs = [{"ID": "N1.2", "Nó": 1, "Perigo": "Grande vazamento de GN [linha A]"},
            {"ID": "N1.4", "Nó": 1, "Perigo": "Grande vazamento de GN [linha B]"},
            {"ID": "N2.2", "Nó": 2, "Perigo": "Grande vazamento de GR"}]
    assert agrupar_eventos_topo(aprs) == {"N1.2": 1, "N1.4": 1, "N2.2": 2}
    assert nome_evento_topo(2, "UTE-CBT") == "Evento Topo #02_BT-UTE-CBT-002"


def test_matriz_no_formato_da_equipe_e_leitura_de_volta():
    aprs = [{"ID": "N1.2", "Nó": 1, "Sistema": "Gás natural", "Cenário": 2, "Perigo": "Grande vazamento"},
            {"ID": "N2.2", "Nó": 2, "Sistema": "Gás de refinaria", "Cenário": 2, "Perigo": "Grande vazamento"}]
    hazops = [{"ID": "N1.1", "Nó": 1, "Sistema": "Gás natural", "Cenário": 1, "Desvio": "PRESSÃO MAIOR"},
              {"ID": "N2.3", "Nó": 2, "Sistema": "Gás de refinaria", "Cenário": 3, "Desvio": "NÍVEL MENOR"}]
    links = {"N1.1": ["N1.2"], "N2.3": []}
    dados = excel_matriz_bt(aprs, hazops, links, {"N1.2": 1, "N2.2": 1}, "UTE-CBT")
    lidos, avisos = ler_correlacoes(dados, ["N1.2", "N2.2"], ["N1.1", "N2.3"])
    assert lidos == {"N1.1": ["N1.2"]} and not avisos


def test_planilha_de_relacoes_ida_e_volta():
    from bowtie_integrado import ler_planilha_relacoes, planilha_relacoes
    aprs = [{"ID": "N1.2", "Nó": 1, "Perigo": "Grande vazamento"}, {"ID": "N1.3", "Nó": 1, "Perigo": "Grande vazamento"}]
    hazops = [{"ID": "N1.1", "Nó": 1, "Desvio": "PRESSÃO MAIOR"}, {"ID": "N1.5", "Nó": 1, "Desvio": "NÍVEL MENOR"}]
    dados = planilha_relacoes(aprs, hazops, {"N1.1": ["N1.2", "N1.3"]}, None, "UTE-CBT")
    links, grupos, avisos = ler_planilha_relacoes(dados, ["N1.2", "N1.3"], ["N1.1", "N1.5"])
    assert links == {"N1.1": ["N1.2", "N1.3"], "N1.5": []}
    assert grupos == {"N1.2": 1, "N1.3": 1, "N1.5": 2} and not avisos


def test_lista_sap_sem_cabecalho_segue_o_procv_da_equipe():
    from bowtie_integrado import ler_sap
    dados = _xlsx({"UTE-CBT": [("PSV-G015A", "EREGAL.SIRE.FGNT01.VALV01.0013", "PSV DO FILTRO FT-100")]})
    assert ler_sap(dados, "UTE-CBT") == {"PSV-G015A": ("PSV DO FILTRO FT-100", "EREGAL.SIRE.FGNT01.VALV01.0013")}


def test_consequencia_do_hazop_vinculado_nao_entra_no_bowtie():
    catalogo = {("APR", "N1.2"): [("A1", "Corrosão"), ("C1", "Jato de fogo")],
                ("HAZOP", "N1.1"): [("A1", "Fogo externo nos filtros"), ("A2", "Grande liberação de gás natural"),
                                    ("C1", "Ruptura com grande liberação de gás")]}
    ameacas, consequencias, mapa, _, descartados = _montar_codigos([{"ID": "N1.2"}], [{"ID": "N1.1"}], catalogo, "Grande liberação de gás natural")
    assert [d for _, d in ameacas] == ["Corrosão", "Fogo externo nos filtros"]
    assert [d for _, d in consequencias] == ["Jato de fogo"]
    assert mapa[("HAZOP", "N1.1", "C1")] is None and mapa[("HAZOP", "N1.1", "A2")] is None
    assert len(descartados) == 2
    elemento = _remapear_elemento({"CENARIO_APR": "", "CENARIO_HAZOP": "N1.1", "TC_LIST": "A1, C1"}, mapa)
    assert elemento["TC_LIST"] == "A2" and elemento["_FORA"] == ["C1"]


def test_modelo_do_bowtie_sem_parte_interna_ausente():
    from pathlib import Path
    from bowtie_integrado import TEMPLATE, verificar_pacote
    assert verificar_pacote(Path(TEMPLATE).read_bytes()) == []


def test_matriz_sem_celulas_mescladas_na_linha_do_evento_topo():
    from io import BytesIO
    from openpyxl import load_workbook
    aprs = [{"ID": "N1.2", "Nó": 1, "Cenário": 2, "Perigo": "A"}, {"ID": "N1.4", "Nó": 1, "Cenário": 4, "Perigo": "B"}]
    dados = excel_matriz_bt(aprs, [], {}, {"N1.2": 1, "N1.4": 1}, "UTE-VLA")
    ws = load_workbook(BytesIO(dados)).worksheets[2]
    assert not [r for r in ws.merged_cells.ranges if r.min_row == 9 and r.min_col >= 9]
    assert ws["I9"].value == ws["J9"].value == "Evento Topo #01_BT-UTE-VLA-001"


def test_planilha_de_relacoes_de_outro_estudo_e_bloqueada():
    import pytest
    from bowtie_integrado import PlanilhaDeOutroEstudo, ler_planilha_relacoes, planilha_relacoes
    aprs = [{"ID": "N1.2", "Nó": 1, "Perigo": "Grande vazamento de gás natural"}]
    hazops = [{"ID": "N1.1.2", "Nó": "1.1", "Desvio": "PRESSÃO MAIOR"}]
    dados = planilha_relacoes(aprs, hazops, {"N1.1.2": ["N1.2"]}, None, "UTE-VLA")
    with pytest.raises(PlanilhaDeOutroEstudo):
        ler_planilha_relacoes(dados, ["N1.2"], ["N1.1"], [{"ID": "N1.2", "Perigo": "Grande vazamento de gás natural"}])
    with pytest.raises(PlanilhaDeOutroEstudo):
        ler_planilha_relacoes(dados, ["N1.2"], ["N1.1.2"], [{"ID": "N1.2", "Perigo": "Liberação de ácido sulfúrico"}])
    links, _, _ = ler_planilha_relacoes(dados, ["N1.2"], ["N1.1.2"], aprs)
    assert links == {"N1.1.2": ["N1.2"]}


def test_linha_de_salvaguarda_nao_vira_no():
    """'no 1-SB-PT-149, seguido de' (texto quebrado do HAZOP da UTE-IBT) não é cabeçalho de nó."""
    from extracao import _cabecalho_apr
    from hazop import _metadados_linha
    assert _cabecalho_apr("no 1-SB-PT-149, seguido de\nabertura automática") == (None, "")
    assert _cabecalho_apr("Nó 19 - Sistema de Média Pressão HRSG Situação do Estudo: Aprovado")[0] == 19
    meta = {"Nó": 19, "Sistema": "Sistema de Média Pressão HRSG"}
    _metadados_linha(["no 1-SB-PT-149, seguido de"], meta)
    assert meta["Nó"] == 19 and not meta.get("novo_no")
    _metadados_linha(["Nó 20 - Sistema RH"], meta)
    assert meta["Nó"] == 20


def test_lista_de_outro_estudo_e_bloqueada():
    from bowtie_integrado import conferir_cenarios_lista
    elementos = [{"CENARIO_APR": "N2.6", "CENARIO_HAZOP": ""}, {"CENARIO_APR": "N2.7", "CENARIO_HAZOP": ""}]
    erro, aviso = conferir_cenarios_lista(elementos, ["SEM-NÓ-4.6.26"], ["N1.1"])
    assert erro and "N2.6" in erro and "SEM-NÓ-4.6.26" in erro
    erro, aviso = conferir_cenarios_lista(elementos + [{"CENARIO_APR": "SEM-NÓ-4.6.26", "CENARIO_HAZOP": ""}], ["SEM-NÓ-4.6.26"], ["N1.1"])
    assert not erro and "N2.6" in aviso


def test_causas_sem_trecho_entre_colchetes():
    from bowtie_integrado import _causas
    texto = "[Linha de 250mm da válvula\n0-VG-VB-151 até as\nválvulas 0-VG-VB-227/207 ]\n- Rompimento da tubulação.\n- Falha em Válvulas"
    assert _causas(texto) == ["Rompimento da tubulação.", "Falha em Válvulas"]


def test_hazop_ligado_sem_catalogo_entra_como_ameaca():
    from bowtie_integrado import _montar_codigos
    apr = [{"ID": "SEM-NÓ-4.6.26"}]
    hz = [{"ID": "N1.5", "Causa": "Atuação espúria da chave LSH 005"}]
    cat = {("APR", "SEM-NÓ-4.6.26"): [("A1", "Rompimento da tubulação"), ("C1", "Explosão")]}
    ameacas, consequencias, *_ = _montar_codigos(apr, hz, cat, "Grande liberação de gás")
    assert [d for _, d in ameacas] == ["Rompimento da tubulação", "Atuação espúria da chave LSH 005"]
    assert [d for _, d in consequencias] == ["Explosão"]


def test_elemento_sem_tag_entra_no_bowtie():
    from io import BytesIO
    from openpyxl import Workbook
    from bowtie_integrado import parse_elements
    wb = Workbook(); ws = wb.active; ws.title = "ELEMENTOS"
    ws.append(["CENARIO_APR", "CENARIO_HAZOP", "BARREIRA", "TAG", "DESCRIPTION", "FLOC", "TC_LIST"])
    ws.append(["1.2", "", "B6", "", "BANCO DE BATERIAS 125 V DC", "FGAUE1.SATA.BABA01", "C1"])
    ws.append(["1.2", "", "B6", "", "", "", "C1"])
    buf = BytesIO(); wb.save(buf)
    rows, issues = parse_elements(buf.getvalue())
    assert len(rows) == 1 and rows[0]["TAG"] == "" and rows[0]["FLOC"] == "FGAUE1.SATA.BABA01"
    assert any("TAG em branco" in i for i in issues) and any("descartada" in i for i in issues)


def test_causas_sem_aspas_e_ponto_e_virgula():
    from bowtie_integrado import _causas
    assert _causas('"-Falha no processo de regeneração ;\n-Falha das BB-20209 A/B/C"') == [
        "Falha no processo de regeneração", "Falha das BB-20209 A/B/C"]
    assert _causas("-Falha nas XV-20244 - fechada;") == ["Falha nas XV-20244 - fechada"]


def test_apr_fora_do_catalogo_usa_o_pdf():
    from bowtie_integrado import _montar_codigos
    catalogo = {("HAZOP", "N2.6.7"): [("A1", "Atuação espúria solenóide 45CR-1A/2A"), ("C1", "Asfixia")]}
    apr = {"ID": "N2.5", "Causas": "- Atuação espúria\n- Colisão", "Possíveis efeitos": "- Presença de atmosfera asfixiante"}
    hz = {"ID": "N2.6.7", "Causa": "-Atuação espúrias solenóides 45CR-1A/2A"}
    ameacas, consequencias, _, _, notas = _montar_codigos([apr], [hz], catalogo)
    assert [d for _, d in consequencias] == ["Presença de atmosfera asfixiante"]
    assert "Atuação espúria" in [d for _, d in ameacas] and "Atuação espúria solenóide 45CR-1A/2A" in [d for _, d in ameacas]
    assert any("copiadas do PDF" in n for n in notas)


def test_planilha_de_carga_igual_ao_bowtie():
    import zipfile
    from io import BytesIO
    from openpyxl import load_workbook
    from bowtie_integrado import assemble
    apr = [{"ID": "N1.2", "Nó": 1, "Sistema": "Sistema de Gás Natural", "Perigo": "Grande vazamento de gás",
            "Causas": "- Ruptura da tubulação", "Possíveis efeitos": "- Jato de fogo", "Cenário": 2}]
    elementos = [{"LINHA": 2, "CENARIO_APR": "N1.2", "CENARIO_HAZOP": "", "BARREIRA": "B1", "SITE CODE": "", "ID": "",
                  "TAG": "FT-100", "DESCRIPTION": "FILTRO", "FLOC": "AAA.BBB", "TC_LIST": "A1", "SYSTEM": "",
                  "INSTRUMENT": "", "ALARM": "", "OBSERVACOES": "", "REFERENCIAS": ""},
                 {"LINHA": 3, "CENARIO_APR": "N1.2", "CENARIO_HAZOP": "", "BARREIRA": "B9", "SITE CODE": "", "ID": "",
                  "TAG": "", "DESCRIPTION": "SIRENE AUDIO VISUAL", "FLOC": "CCC.DDD", "TC_LIST": "C1", "SYSTEM": "",
                  "INSTRUMENT": "", "ALARM": "", "OBSERVACOES": "", "REFERENCIAS": ""}]
    pack, issues, _ = assemble(apr, [], {}, elementos, "UTE-XXX", None, {"N1.2": 1})
    z = zipfile.ZipFile(BytesIO(pack))
    nomes = z.namelist()
    assert not [n for n in nomes if n.endswith(".pdf")]
    carga = [n for n in nomes if n.startswith("Planilhas de carga/")]
    assert carga == ["Planilhas de carga/Planilha de carga - Evento topo #01_BT-UTE-XXX-001.xlsx"]
    wb = load_workbook(BytesIO(z.read(carga[0])))
    assert wb.sheetnames == ["DEF", "DATA"]
    d = [list(r) for r in wb["DEF"].iter_rows(values_only=True)]
    assert d[0] == ["SITE_CODE", "AREA CODE", "ID", "TYPE", "CODE", "DESCR"]
    assert [r[3] for r in d[1:]] == ["HAZARD:", "TOP EVENT:", "THREAT:", "CONSEQUENCE:"]
    data = [list(r) for r in wb["DATA"].iter_rows(values_only=True)]
    assert data[1] == ["UTE-XXX", "NO AREA", 1, "B1", "FT-100", "FILTRO", "AAA.BBB", "A1"]
    assert data[2][3:] == ["B9", None, "SIRENE AUDIO VISUAL", "CCC.DDD", "C1"]
    assert all(ws.freeze_panes is None and not ws.merged_cells.ranges for ws in wb)


def test_hazop_sem_mitigadora_recebe_sm1():
    import io, zipfile
    from bowtie_integrado import assemble
    from openpyxl import load_workbook
    h = {"ID": "N5.2", "Nó": 5, "Sistema": "ARREFECIMENTO", "Desvio": "Sem fluxo", "Causa": "Falha nos exaustores",
         "Consequência": "- Perda de geração\n- Formação de atmosfera explosiva", "Detecção e salvaguardas": "", "Sev S": "IV"}
    elementos = [{"CENARIO_APR": "", "CENARIO_HAZOP": "N5.2", "BARREIRA": "B3", "SITE CODE": "UTE-X", "ID": "12", "TAG": "PDT1426",
                  "DESCRIPTION": "TRANSMISSOR", "FLOC": "X.1", "TC_LIST": "A1", "AMEACA_OU_CONSEQUENCIA": "", "LINHA": 2}]
    pack, issues, _ = assemble([], [h], {"N5.2": []}, elementos, "UTE-X", None, {"N5.2": 12})
    z = zipfile.ZipFile(io.BytesIO(pack))
    wb = load_workbook(io.BytesIO(z.read([n for n in z.namelist() if n.endswith(".xlsm")][0])), keep_vba=True)
    b9 = wb["B9"]
    assert b9.sheet_state == "visible"
    assert (b9["E2"].value, b9["F2"].value, b9["J2"].value) == ("SM1", "PLANO DE RESPOSTA À EMERGÊNCIA", "C1, C2")
    assert any("SM1" in i for i in issues)


def test_hazop_com_mitigadora_nao_recebe_sm1():
    import io, zipfile
    from bowtie_integrado import assemble
    from openpyxl import load_workbook
    h = {"ID": "N5.2", "Nó": 5, "Sistema": "ARREFECIMENTO", "Desvio": "Sem fluxo", "Causa": "Falha nos exaustores",
         "Consequência": "- Formação de atmosfera explosiva", "Detecção e salvaguardas": "", "Sev S": "IV"}
    elementos = [{"CENARIO_APR": "", "CENARIO_HAZOP": "N5.2", "BARREIRA": "B8", "SITE CODE": "UTE-X", "ID": "12", "TAG": "AD5020",
                  "DESCRIPTION": "DETECTOR DE GAS", "FLOC": "X.2", "TC_LIST": "C1", "AMEACA_OU_CONSEQUENCIA": "", "LINHA": 2}]
    pack, issues, _ = assemble([], [h], {"N5.2": []}, elementos, "UTE-X", None, {"N5.2": 12})
    z = zipfile.ZipFile(io.BytesIO(pack))
    wb = load_workbook(io.BytesIO(z.read([n for n in z.namelist() if n.endswith(".xlsm")][0])), keep_vba=True)
    assert wb["B9"].sheet_state == "hidden"
    assert not any("SM1" in i for i in issues)


def test_planilha_de_cenarios_iv_v_e_cenarios_mantidos():
    from openpyxl import load_workbook
    from bowtie_integrado import planilha_relacoes, ler_planilha_relacoes, cenarios_da_planilha
    aprs = [{"ID": "N1.2", "Nó": 1, "Sistema": "GÁS", "Perigo": "Grande vazamento", "Sev S": "IV"},
            {"ID": "N2.2", "Nó": 2, "Sistema": "TURBINA", "Perigo": "Grande vazamento", "Sev S": "IV"}]
    hz = [{"ID": "N5.2", "Nó": 5, "Sistema": "VENT", "Desvio": "Sem fluxo", "Causa": "Falha", "Sev S": "IV"},
          {"ID": "N9.1", "Nó": 9, "Sistema": "X", "Desvio": "Pressão maior", "Causa": "Falha", "Sev S": "IV"}]
    dados = planilha_relacoes(aprs, hz, None, None, "UTE-X", hz)
    wb = load_workbook(BytesIO(dados))
    assert [s for s in wb.sheetnames if wb[s].sheet_state == "visible"] == ["RELACOES", "EVENTOS_TOPO", "AMEACAS_CONSEQUENCIAS"]
    rel = wb["RELACOES"]
    assert [c.value for c in rel[1]] == ["CENARIO_APR", "PERIGO_APR", "CENARIO_HAZOP", "DESVIO_HAZOP", "CAUSA_HAZOP", "OBSERVACAO"]
    linhas = [(rel.cell(r, 1).value, rel.cell(r, 3).value) for r in range(2, 6)]
    assert linhas == [("N1.2", None), ("N2.2", None), (None, "N5.2"), (None, "N9.1")]
    assert {wb["EVENTOS_TOPO"].cell(r, 1).value for r in range(2, 6)} == {"N1.2", "N2.2", "N5.2", "N9.1"}
    # a equipe liga N9.1 à N1.2, apaga N2.2 e N5.2
    rel["C2"] = "N9.1"
    for r in (3, 4, 5):
        rel.cell(r, 1).value = None; rel.cell(r, 3).value = None
    ev = wb["EVENTOS_TOPO"]
    for r in range(2, 6):
        if ev.cell(r, 1).value in ("N2.2", "N5.2", "N9.1"):
            ev.cell(r, 1).value = None
    buf = BytesIO(); wb.save(buf)
    links, grupos, avisos = ler_planilha_relacoes(buf.getvalue(), ["N1.2", "N2.2"], ["N5.2", "N9.1"], aprs)
    assert links["N9.1"] == ["N1.2"] and not avisos
    assert cenarios_da_planilha(buf.getvalue(), ["N1.2", "N2.2"], ["N5.2", "N9.1"]) == ({"N1.2"}, {"N9.1"})


def test_ameacas_e_consequencias_marcadas_com_nao_saem_do_bowtie():
    import io, zipfile
    from openpyxl import load_workbook
    from bowtie_integrado import planilha_relacoes, ler_ameacas_consequencias, assemble
    apr = {"ID": "N4.2", "Nó": 4, "Sistema": "CHILLER", "Perigo": "Grande liberação de gás refrigerante", "Sev S": "IV",
           "Causas": "- Corrosão da tubulação.\n- Falha em componentes\n- Falha de manutenção e montagem",
           "Possíveis efeitos": "- Dispersão\n- Danos a pessoas\n- Asfixiantes"}
    wb = load_workbook(BytesIO(planilha_relacoes([apr], [], None, None, "UTE-X", [])))
    ac = wb["AMEACAS_CONSEQUENCIAS"]
    assert [c.value for c in ac[1]] == ["CENARIO", "AMEAÇA", "ENTRA NO BOWTIE?", "CONSEQUÊNCIA", "ENTRA NO BOWTIE?"]
    assert [[c.value for c in ac[r]] for r in (2, 3, 4)] == [
        ["N4.2", "Corrosão da tubulação.", "sim", "Dispersão", "sim"],
        ["N4.2", "Falha em componentes", "sim", "Danos a pessoas", "sim"],
        ["N4.2", "Falha de manutenção e montagem", "sim", "Asfixiantes", "sim"]]
    ac["C2"] = "não"; ac["C4"] = "não"; ac["E2"] = "não"; ac["E3"] = "Não"
    buf = BytesIO(); wb.save(buf)
    excluir, avisos = ler_ameacas_consequencias(buf.getvalue(), ["N4.2"], [])
    assert excluir == {"N4.2": {"A": ["Corrosão da tubulação.", "Falha de manutenção e montagem"], "C": ["Dispersão", "Danos a pessoas"],
                                "+A": ["Falha em componentes"], "+C": ["Asfixiantes"]}}
    assert not avisos
    elementos = [{"CENARIO_APR": "N4.2", "CENARIO_HAZOP": "", "BARREIRA": "B2", "SITE CODE": "UTE-X", "ID": "1", "TAG": "PT-1",
                  "DESCRIPTION": "TRANSMISSOR", "FLOC": "X.1", "TC_LIST": "", "AMEACA_OU_CONSEQUENCIA": "", "LINHA": 2}]
    pack, issues, _ = assemble([apr], [], {}, elementos, "UTE-X", None, {"N4.2": 1}, excluir=excluir)
    z = zipfile.ZipFile(io.BytesIO(pack))
    bt = load_workbook(io.BytesIO(z.read([n for n in z.namelist() if n.endswith(".xlsm")][0])), keep_vba=True)["BT"]
    assert [bt.cell(r, 3).value for r in (6, 7)] == ["FALHA EM COMPONENTES", None]
    assert [bt.cell(r, 15).value for r in (6, 7)] == ["ASFIXIANTES", None]


def test_exclusao_com_catalogo_tira_codigo_e_elemento():
    from bowtie_integrado import _montar_codigos
    catalogo = {("APR", "N4.2"): [("A1", "CORROSÃO DA TUBULAÇÃO"), ("A2", "FALHA EM COMPONENTES"), ("C1", "DISPERSÃO"), ("C2", "ASFIXIA")]}
    excluir = {"N4.2": {"A": ["Corrosão da tubulação."], "C": ["Dispersão"]}}
    ameacas, consequencias, mapa, _, notas = _montar_codigos([{"ID": "N4.2"}], [], catalogo, "", excluir)
    assert ameacas == [("A1", "FALHA EM COMPONENTES")] and consequencias == [("C1", "ASFIXIA")]
    assert mapa[("APR", "N4.2", "A1")] is None and mapa[("APR", "N4.2", "A2")] == "A1"
    assert any("AMEACAS_CONSEQUENCIAS" in n for n in notas)


def test_cenario_sem_ameacas_ou_sem_consequencias_nao_gera_bowtie():
    import io, zipfile
    from bowtie_integrado import assemble
    a1 = {"ID": "N1.2", "Nó": 1, "Sistema": "GÁS", "Perigo": "Grande vazamento", "Sev S": "IV",
          "Causas": "- Ruptura", "Possíveis efeitos": "- Jato de fogo"}
    a2 = {"ID": "N2.2", "Nó": 2, "Sistema": "ÁCIDO", "Perigo": "Grande vazamento", "Sev S": "IV",
          "Causas": "- Ruptura", "Possíveis efeitos": "- Contaminação"}
    excluir = {"N2.2": {"A": ["Ruptura"], "C": []}}
    pack, issues, _ = assemble([a1, a2], [], {}, [], "UTE-X", None, {"N1.2": 1, "N2.2": 2}, excluir=excluir)
    nomes = zipfile.ZipFile(io.BytesIO(pack)).namelist()
    assert any("#01" in n for n in nomes) and not any("#02" in n for n in nomes)
    assert any("#02" in i and "não gerado" in i and "ameaças" in i for i in issues)
    from openpyxl import load_workbook
    m = load_workbook(io.BytesIO(zipfile.ZipFile(io.BytesIO(pack)).read([n for n in nomes if n.startswith("MATRIZ")][0])))
    assert [c.value for c in m.worksheets[-1][9]][8:] == ["Evento Topo #01_BT-UTE-X-001"]


def test_aba_traz_itens_da_lista_e_sim_adiciona_item_que_a_lista_nao_tem():
    import io, zipfile
    from openpyxl import load_workbook
    from bowtie_integrado import planilha_relacoes, ler_ameacas_consequencias, assemble
    apr = {"ID": "N1.6", "Nó": 1, "Sistema": "GÁS", "Perigo": "Grande liberação de gás", "Sev S": "IV",
           "Causas": "- Ruptura da tubulação\n- Colisão veicular", "Possíveis efeitos": "- Jato fogo\n- Danos a pessoas"}
    catalogo = {("APR", "N1.6"): [("A1", "RUPTURA DE TUBULAÇÃO"), ("A2", "FADIGA EM FLANGE"), ("C1", "JATO EM FOGO")]}
    wb = load_workbook(BytesIO(planilha_relacoes([apr], [], None, None, "UTE-X", [], catalogo)))
    ac = wb["AMEACAS_CONSEQUENCIAS"]
    linhas = [[c.value for c in ac[r]] for r in range(2, 5)]
    assert linhas == [["N1.6", "Ruptura da tubulação", "sim", "Jato fogo", "sim"],
                      ["N1.6", "Colisão veicular", "não", "Danos a pessoas", "não"],
                      ["N1.6", "FADIGA EM FLANGE", "sim", None, None]]
    ac["C3"] = "sim"; ac["C4"] = "não"
    buf = BytesIO(); wb.save(buf)
    marcas, _ = ler_ameacas_consequencias(buf.getvalue(), ["N1.6"], [])
    elementos = [{"CENARIO_APR": "N1.6", "CENARIO_HAZOP": "", "BARREIRA": "B2", "SITE CODE": "UTE-X", "ID": "1", "TAG": "PT-1",
                  "DESCRIPTION": "TRANSMISSOR", "FLOC": "X.1", "TC_LIST": "A1, A2", "AMEACA_OU_CONSEQUENCIA": "", "LINHA": 2},
                 {"CENARIO_APR": "N1.6", "CENARIO_HAZOP": "", "BARREIRA": "B8", "SITE CODE": "UTE-X", "ID": "1", "TAG": "GD-1",
                  "DESCRIPTION": "DETECTOR", "FLOC": "X.2", "TC_LIST": "C1", "AMEACA_OU_CONSEQUENCIA": "", "LINHA": 3}]
    pack, issues, _ = assemble([apr], [], {}, elementos, "UTE-X", catalogo, {"N1.6": 1}, excluir=marcas)
    z = zipfile.ZipFile(io.BytesIO(pack))
    bt = load_workbook(io.BytesIO(z.read([n for n in z.namelist() if n.endswith(".xlsm")][0])), keep_vba=True)["BT"]
    assert [bt.cell(r, 3).value for r in (6, 7, 8)] == ["RUPTURA DE TUBULAÇÃO", "COLISÃO VEICULAR", None]
    assert any("Colisão veicular" in i and "associar as barreiras" in i for i in issues)


def _planilha_pid(marcas, extra_elementos=None):
    """Planilha de relações com ELEMENTOS, TC_CENARIOS e ELEMENTOS_PID (formato da UTE-VLA)."""
    cab_el = ["CENARIO_APR", "CENARIO_HAZOP", "BARREIRA", "SITE CODE", "ID", "TAG", "DESCRIPTION", "FLOC", "TC_LIST"]
    tc = [["FONTE", "CENARIO", "CODIGO", "TIPO", "DESCRICAO"],
          ["APR", "N1.2", "A1", "AMEACA", "Ruptura da tubulação"], ["APR", "N1.2", "A2", "AMEACA", "Colisão"],
          ["APR", "N1.2", "C1", "CONSEQUENCIA", "Jato de fogo"], ["APR", "N1.2", "C2", "CONSEQUENCIA", "Explosão"],
          ["APR", "N1.4", "A1", "AMEACA", "Ruptura"], ["APR", "N1.4", "C1", "CONSEQUENCIA", "Incêndio"],
          ["HAZOP", "N1.1.5", "A1", "AMEACA", "Recebimento do gás com desvio de pressão"]]
    pid = [["TAG", "DESCRIPTION", "FLOC", "LISTA_SAP", "DOCUMENTO", "O_QUE_O_PID_MOSTRA", "BARREIRA_SUGERIDA", "LADO", "APLICA_A",
            "JUSTIFICATIVA", "JA_NA_ABA_ELEMENTOS", 'N1.2 (linha 12")', 'N1.4 (linha 8")']]
    pid += marcas
    return _xlsx({"ELEMENTOS": [cab_el] + (extra_elementos or []), "TC_CENARIOS": tc, "ELEMENTOS_PID": pid})


def _cenarios_pid():
    aprs = [{"ID": "N1.2", "Nó": 1, "Causas": "- Ruptura da tubulação\n- Colisão", "Possíveis efeitos": "- Jato de fogo\n- Explosão"},
            {"ID": "N1.4", "Nó": 1, "Causas": "- Ruptura", "Possíveis efeitos": "- Incêndio"}]
    hz = [{"ID": "N1.1.5", "Desvio": "Pressão Maior", "Causa": "-Recebimento do gás com desvio de pressão"}]
    return aprs, hz, {"N1.1.5": ["N1.2", "N1.4"]}


def test_elementos_pid_sim_leva_elemento_ao_evento_marcado():
    from bowtie_integrado import elementos_pid
    aprs, hz, links = _cenarios_pid()
    data = _planilha_pid([
        ["HS-1", "BOTOEIRA", "X.1", "", "DE-1", "", "B8", "Mitigadora", "Todas as consequências", "", "", "sim", "não"],
        ["FT-1", "FILTRO", "X.2", "", "DE-1", "", "B1", "Preventiva", "Ameaças da APR que não são de pressão", "", "", "Sim", ""],
        ["SPDA", "SPDA", "", "", "DE-1", "", "B7", "Mitigadora", "Todas as consequências", "", "", "sim", "não"],
        ["LG-1", "VISOR", "", "", "DE-1", "", "B3", "Preventiva", "", "", "", "não", "não"]])
    novos, avisos = elementos_pid(data, aprs, hz, links, parse_catalogo(data), [])
    por_tag = {(e["TAG"], e["CENARIO_APR"]): e for e in novos}
    assert set(por_tag) == {("HS-1", "N1.2"), ("FT-1", "N1.2"), ("SPDA", "N1.2")}
    assert por_tag[("HS-1", "N1.2")]["TC_LIST"] == "C1,C2" and por_tag[("HS-1", "N1.2")]["BARREIRA"] == "B8"
    assert por_tag[("FT-1", "N1.2")]["TC_LIST"] == "A1,A2"
    assert por_tag[("SPDA", "N1.2")]["TC_LIST"] == "C1"          # B7 não entra em explosão
    assert por_tag[("HS-1", "N1.2")]["REFERENCIAS"] == "DE-1"
    assert any("3 elemento(s)" in a for a in avisos)


def test_elementos_pid_pressao_usa_ameaca_do_hazop_so_no_evento_marcado():
    import io, zipfile
    from openpyxl import load_workbook
    from bowtie_integrado import elementos_pid, assemble
    aprs, hz, links = _cenarios_pid()
    data = _planilha_pid([["PSV-1", "PSV", "X.3", "", "DE-2", "", "B5", "Preventiva", "Ameaças de pressão", "", "", "não", "sim"]])
    catalogo = parse_catalogo(data)
    novos, _ = elementos_pid(data, aprs, hz, links, catalogo, [])
    assert len(novos) == 1
    e = novos[0]
    assert (e["CENARIO_APR"], e["CENARIO_HAZOP"], e["TC_LIST"], e.get("_TC_FONTE")) == ("N1.4", "N1.1.5", "A1", "HAZOP")
    hz_full = [dict(hz[0], **{"Nó": 1, "Consequência": "- Rompimento"})]
    pack, issues, _ = assemble(aprs, hz_full, links, novos, "UTE-X", catalogo, {"N1.2": 1, "N1.4": 2})
    z = zipfile.ZipFile(io.BytesIO(pack))
    def b5(n):
        wb = load_workbook(io.BytesIO(z.read([x for x in z.namelist() if f"#0{n}_" in x and x.endswith(".xlsm")][0])), keep_vba=True)
        return [(wb["B5"].cell(r, 5).value, wb["B5"].cell(r, 10).value) for r in range(2, wb["B5"].max_row + 1) if wb["B5"].cell(r, 5).value]
    assert b5(1) == []                       # não marcado no N1.2
    assert b5(2) == [("PSV-1", "A2")]        # no N1.4: ameaça do HAZOP, que vem depois da A1 da APR


def test_elementos_pid_nao_repete_tag_da_aba_elementos_e_exige_catalogo():
    from bowtie_integrado import elementos_pid
    aprs, hz, links = _cenarios_pid()
    existentes = [{"CENARIO_APR": "", "CENARIO_HAZOP": "N1.1.5", "BARREIRA": "B5", "TAG": "PSV-1"},
                  {"CENARIO_APR": "N1.2", "CENARIO_HAZOP": "", "BARREIRA": "B8", "TAG": "HS-1"}]
    data = _planilha_pid([["PSV-1", "PSV", "", "", "", "", "B5", "Preventiva", "Ameaças de pressão", "", "", "sim", "sim"],
                          ["HS-1", "BOT", "", "", "", "", "B8", "Mitigadora", "", "", "", "sim", "sim"]])
    novos, avisos = elementos_pid(data, aprs, hz, links, parse_catalogo(data), existentes)
    assert [(e["TAG"], e["CENARIO_APR"]) for e in novos] == [("HS-1", "N1.4")]
    assert any("já estavam na aba ELEMENTOS" in a for a in avisos)
    novos, avisos = elementos_pid(data, aprs, hz, links, {}, [])
    assert novos == [] and any("TC_CENARIOS" in a for a in avisos)


def test_lista_de_locais_sap_do_term_filtra_pela_usina():
    from bowtie_integrado import ler_sap
    data = _xlsx({"Export": [["Usina", "Centro", "Local", "Descrição do Local", "CD ABC"],
                             ["UTE-BF", "0238", "0238.X.1", "PSV-90001 OUTRA USINA", ""],
                             ["UTE-VLA", "0296", "JSEGAL.SITO.VALV01.000001", "PSV-90001 SAIDA FILTRO SCRUBBER /SO", ""],
                             ["UTE-VLA", "0296", "JSEGAL.SITO", "SISTEMA DE GAS", ""]]})
    sap = ler_sap(data, "UTE-VLA")
    assert sap == {"PSV-90001": ("PSV-90001 SAIDA FILTRO SCRUBBER /SO", "JSEGAL.SITO.VALV01.000001")}


def test_tag_fora_do_sap_nao_entra_no_bowtie():
    import io, zipfile
    from openpyxl import load_workbook
    from bowtie_integrado import assemble
    apr = {"ID": "N4.2", "Nó": 4, "Sistema": "X", "Perigo": "Vazamento", "Sev S": "IV",
           "Causas": "- Corrosão", "Possíveis efeitos": "- Incêndio"}
    base = {"CENARIO_APR": "N4.2", "CENARIO_HAZOP": "", "SITE CODE": "", "ID": "", "FLOC": "", "AMEACA_OU_CONSEQUENCIA": ""}
    elementos = [dict(base, BARREIRA="B5", TAG="PSV-1", DESCRIPTION="PSV", TC_LIST="A1", LINHA=2),
                 dict(base, BARREIRA="B3", TAG="LAHH-9", DESCRIPTION="ALARME", TC_LIST="A1", LINHA=3),
                 dict(base, BARREIRA="B3", TAG="PE-3UTE-01", DESCRIPTION="PROCEDIMENTO", TC_LIST="A1", LINHA=4),
                 dict(base, BARREIRA="B6", TAG="", DESCRIPTION="DIQUE", TC_LIST="C1", LINHA=5)]
    sap = {"PSV-1": ("PSV-1 VALVULA", "X.1")}
    pack, issues, _ = assemble([apr], [], {}, elementos, "UTE-X", None, {"N4.2": 1}, sap=sap)
    wb = load_workbook(io.BytesIO(zipfile.ZipFile(io.BytesIO(pack)).read(
        [n for n in zipfile.ZipFile(io.BytesIO(pack)).namelist() if n.endswith(".xlsm")][0])), keep_vba=True)
    tags = lambda b: [wb[b].cell(r, 5).value for r in range(2, wb[b].max_row + 1) if wb[b].cell(r, 5).value or wb[b].cell(r, 6).value]
    assert tags("B5") == ["PSV-1"] and tags("B3") == ["PE-3UTE-01"] and tags("B6") == [None]
    assert any("LAHH-9 (B3)" in i and "não está na lista SAP" in i for i in issues)
    # sem lista SAP não filtra
    pack, issues, _ = assemble([apr], [], {}, elementos, "UTE-X", None, {"N4.2": 1})
    assert not any("não está na lista SAP" in i for i in issues)


def test_linha_entra_sem_floc_e_sem_sap():
    from bowtie_integrado import _no_sap
    sap = {"PSV-1": ("PSV-1 VALVULA", "X.1")}
    assert _no_sap({"TAG": '12"-GNT-90001-GBD2', "DESCRIPTION": "TUBULAÇÃO", "FLOC": ""}, sap)
    assert _no_sap({"TAG": '1 1/2"-GNT-90004-GBD2', "DESCRIPTION": "", "FLOC": ""}, sap)
    assert not _no_sap({"TAG": "HS-90010A", "DESCRIPTION": "BOTOEIRA", "FLOC": ""}, sap)


def test_hazop_com_numero_de_evento_da_apr_entra_no_bowtie_dela():
    from bowtie_integrado import ligar_pelo_evento
    apr = [{"ID": "N2.2"}, {"ID": "N2.3"}]
    hazop = [{"ID": "N2.6.7"}, {"ID": "N2.7.2"}, {"ID": "N2.7.3"}, {"ID": "N5.1.7"}]
    links = {"N2.6.7": ["N2.2"]}
    grupos = {"N2.2": 7, "N2.3": 7, "N2.6.7": 7, "N2.7.2": 7, "N2.7.3": 0, "N5.1.7": 18}
    novos, avisos = ligar_pelo_evento(apr, hazop, links, grupos)
    # sem vínculo e com o nº 7 da APR: liga às duas APR do evento 7
    assert novos["N2.7.2"] == ["N2.2", "N2.3"]
    # já ligado, com 0 ou com nº só de HAZOP: não muda
    assert novos["N2.6.7"] == ["N2.2"] and "N2.7.3" not in novos and "N5.1.7" not in novos
    assert len(avisos) == 1 and "N2.7.2" in avisos[0]
    assert links == {"N2.6.7": ["N2.2"]}      # o dicionário recebido não é alterado
