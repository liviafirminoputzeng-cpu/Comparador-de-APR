"""Draft BowTies from APR/HAZOP and explicitly assigned P&ID elements.

The shipped XLSM template has been stripped of all example case data. Technical
correlations and barrier assignments are supplied by the reviewer, never inferred
from a tag or from an unrelated example workbook.
"""

from collections import defaultdict
from copy import copy
from io import BytesIO
from pathlib import Path
import re
import unicodedata
from zipfile import ZipFile, ZIP_DEFLATED

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Alignment, Color, Font, PatternFill
from reportlab.lib import colors
from reportlab.lib.pagesizes import A3, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle

from hazop import severidade_iv_v
from bowtie_excel import _itens


TEMPLATE = Path(__file__).resolve().parent / "assets" / "modelo_bowtie_integrado.xlsm"
SM1_DESCRICAO = "PLANO DE RESPOSTA À EMERGÊNCIA"
COLUMNS = ("CENARIO_APR", "CENARIO_HAZOP", "BARREIRA", "SITE CODE", "ID", "TAG", "DESCRIPTION", "FLOC", "TC_LIST", "AMEACA_OU_CONSEQUENCIA",
           "SYSTEM", "INSTRUMENT", "ALARM", "OBSERVACOES", "REFERENCIAS")
ALIASES = {
    "CENARIO APR": "CENARIO_APR", "CENARIO HAZOP": "CENARIO_HAZOP",
    "SITE_CODE": "SITE CODE", "BARRIER": "BARREIRA", "BARRIER_DESC": "BARREIRA",
    "DESCRICAO": "DESCRIPTION", "AMEACA OU CONSEQUENCIA": "AMEACA_OU_CONSEQUENCIA",
    "OBSERVACAO": "OBSERVACOES", "REFERENCIA": "REFERENCIAS", "SISTEMA": "SYSTEM", "INSTRUMENTO": "INSTRUMENT", "ALARME": "ALARM",
}


def _key(value):
    ascii_text = unicodedata.normalize("NFKD", str(value or "")).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", ascii_text.upper().strip())


def _cell(value):
    value = str(value or "").strip()
    return ("'" + value) if value.startswith("=") else value.upper()


def _lines(value):
    return [part.strip() for part in _itens(value) if part.strip()]


def normalizar_cenario(valor):
    """Padroniza o cenário para o formato do site: '1.2', 'N1.2', 'APR 1.2' e 'HAZOP N1.2' viram 'N1.2'.

    IDs internos sem nó (SEM-NÓ-...) e textos que não sejam número de cenário são mantidos.
    """
    texto = str(valor or "").strip()
    if not texto:
        return ""
    limpo = re.sub(r"^(?:APR|HAZOP)\s*[-:]?\s*", "", texto, flags=re.I).strip()
    achado = re.fullmatch(r"(?:N|N[OÓ]\s*)?(\d+(?:\.\d+)+)", limpo, flags=re.I)
    if achado:
        return "N" + achado.group(1)
    return texto


def empty_elements_template():
    wb = Workbook()
    ws = wb.active
    ws.title = "ELEMENTOS"
    ws.append(COLUMNS)
    ws.append(("N1.1.10", "", "B1", "", "", "", "", "", "", "A1"))
    # The demonstration row is removed; it documents only column layout here.
    ws.delete_rows(2)
    ws.auto_filter.ref = "A1:J1"
    for c in ws[1]:
        c.fill = PatternFill("solid", fgColor="18335C")
        c.font = Font(color="FFFFFF", bold=True)
    for column in "ABCDEFGHIJ":
        ws.column_dimensions[column].width = 27
    buf = BytesIO(); wb.save(buf); return buf.getvalue()


def parse_elements(data):
    """Lê a lista de elementos.

    SITE CODE, ID e FLOC normalmente só existem depois do cadastro no SAP; a falta
    deles gera pendência, mas o elemento continua sendo levado ao BowTie.
    Só é descartada a linha sem barreira, sem cenário ou sem TAG, DESCRIPTION e FLOC.
    """
    if len(data) > 15 * 1024 * 1024:
        raise ValueError("A lista de elementos excede 15 MB.")
    wb = load_workbook(BytesIO(data), read_only=True, data_only=True)
    ws = wb["ELEMENTOS"] if "ELEMENTOS" in wb.sheetnames else wb.active
    headers = [ALIASES.get(_key(c.value), _key(c.value)) for c in next(ws.iter_rows(min_row=1, max_row=1))]
    required = {"CENARIO_APR", "CENARIO_HAZOP", "BARREIRA", "TAG", "DESCRIPTION"}
    missing = required.difference(headers)
    if missing:
        raise ValueError("Faltam colunas obrigatórias na lista: " + ", ".join(sorted(missing)))
    rows, issues = [], []
    pendentes = {"SITE CODE": 0, "ID": 0, "FLOC": 0}
    for index, line in enumerate(ws.iter_rows(min_row=2, values_only=True), 2):
        if not any(v is not None and str(v).strip() for v in line):
            continue
        item = {key: str(line[headers.index(key)] or "").strip() if headers.index(key) < len(line) else "" for key in COLUMNS if key in headers}
        for key in COLUMNS:
            item.setdefault(key, "")
        item["LINHA"] = index
        barrier = _key(item.get("BARREIRA", "")).replace(" ", "")
        if not re.fullmatch(r"B(?:10|[1-9])", barrier):
            issues.append(f"Linha {index}: barreira deve ser B1 a B10.")
            continue
        item["BARREIRA"] = barrier
        item["CENARIO_APR"] = normalizar_cenario(item.get("CENARIO_APR"))
        item["CENARIO_HAZOP"] = normalizar_cenario(item.get("CENARIO_HAZOP"))
        if not item["CENARIO_APR"] and not item["CENARIO_HAZOP"]:
            issues.append(f"Linha {index}: indique CENARIO_APR ou CENARIO_HAZOP.")
            continue
        if not item.get("TAG"):
            # Equipamento cadastrado no SAP sem TAG (bateria, luminária, dique...): entra no
            # BowTie com a TAG em branco, identificado pela DESCRIPTION e pelo FLOC.
            if not item.get("DESCRIPTION") and not item.get("FLOC"):
                issues.append(f"Linha {index}: sem TAG, DESCRIPTION e FLOC; linha descartada.")
                continue
            issues.append(f"Linha {index}: elemento sem TAG ({item.get('DESCRIPTION') or item.get('FLOC')}); entra no BowTie com a TAG em branco.")
        if not item.get("DESCRIPTION"):
            issues.append(f"Linha {index}: falta a DESCRIPTION de {item['TAG']}.")
        for campo in pendentes:
            if not item.get(campo):
                pendentes[campo] += 1
        rows.append(item)
    wb.close()
    if pendentes["SITE CODE"] or pendentes["ID"]:
        issues.append("SITE CODE e ID em branco na lista: o site usa o código da unidade e o número de cada BowTie (células V4 e W4 da aba BT).")
    if pendentes["FLOC"]:
        issues.append(f"{pendentes['FLOC']} elemento(s) sem FLOC na lista. Linhas (DESCRIPTION = LINHA) e procedimentos (PE-, SM) ficam sem FLOC, como no padrão da equipe; para os demais, envie a lista SAP da unidade.")
    return rows, issues


def abas_planilha(data):
    """Nomes das abas de um .xlsx (vazio quando o arquivo não abre)."""
    try:
        wb = load_workbook(BytesIO(data), read_only=True)
        nomes = list(wb.sheetnames)
        wb.close()
        return nomes
    except Exception:
        return []


_PRESSAO = re.compile(r"SOBREPRESS|PRESSAO|FORA DA ESPEC")


def elementos_pid(data, apr_candidates, hazop_todos, links, catalogo, existentes=None):
    """Lê a aba ELEMENTOS_PID (TAGs dos P&IDs com 'sim'/'não' por evento topo) e devolve
    (elementos, avisos) no mesmo formato de parse_elements.

    Cada coluna cujo cabeçalho começa pelo cenário (ex.: 'N1.2 (linha 12")') é um evento topo;
    'sim' leva o elemento para esse cenário. O TC_LIST sai das colunas BARREIRA_SUGERIDA, LADO e
    APLICA_A, com os códigos da aba TC_CENARIOS:
    mitigadora = todas as consequências da APR (B7 sem as de explosão);
    preventiva 'ameaças de pressão' = ameaças de pressão da APR e as do HAZOP ligado com pressão maior;
    preventiva 'que não são de pressão' (e toda B1) = ameaças da APR sem as de pressão;
    demais preventivas = todas as ameaças da APR.
    Cenário sem linha na aba TC_CENARIOS não recebe elementos do P&ID (fica nas pendências),
    para não misturar a numeração das ameaças.
    """
    if "ELEMENTOS_PID" not in abas_planilha(data):
        return [], []
    wb = load_workbook(BytesIO(data), read_only=True, data_only=True)
    ws = wb["ELEMENTOS_PID"]
    linhas = ws.iter_rows(values_only=True)
    cab_txt = [str(v or "").strip() for v in next(linhas, ())]
    cab = [re.sub(r"[^A-Z_]", "", _key(v).replace(" ", "_")) for v in cab_txt]

    def col(*nomes):
        return next((i for i, c in enumerate(cab) if c in nomes), None)

    i_tag, i_desc, i_floc = col("TAG"), col("DESCRIPTION", "DESCRICAO"), col("FLOC")
    i_bar, i_lado, i_apl, i_doc = col("BARREIRA_SUGERIDA", "BARREIRA"), col("LADO"), col("APLICA_A"), col("DOCUMENTO")
    apr = {a["ID"]: a for a in apr_candidates}
    hz = {h["ID"]: h for h in hazop_todos}
    avisos, eventos = [], []
    for i, t in enumerate(cab_txt):
        m = re.match(r"^\s*(N?\d+(?:\.\d+)+)\b", t)
        if not m:
            continue
        cen = normalizar_cenario(m.group(1))
        if cen in apr or cen in hz:
            eventos.append((i, cen))
        else:
            avisos.append(f"ELEMENTOS_PID: a coluna '{t}' é de um cenário que não está entre os IV/V lidos nos PDFs; ignorada.")
    if i_tag is None or i_bar is None or not eventos:
        wb.close()
        avisos.append("ELEMENTOS_PID não aplicada: faltam as colunas TAG, BARREIRA_SUGERIDA ou as colunas dos eventos topo.")
        return [], avisos
    if not catalogo:
        wb.close()
        return [], avisos + ["ELEMENTOS_PID não aplicada: a lista de elementos usada não tem a aba TC_CENARIOS, que dá os códigos das ameaças e consequências. Envie a planilha de relações com as abas ELEMENTOS e TC_CENARIOS, sem lista separada, ou inclua a aba TC_CENARIOS na lista."]

    def cel(linha, i):
        return str(linha[i] or "").strip() if i is not None and i < len(linha) else ""

    ja = {(normalizar_cenario(e.get("CENARIO_APR")), normalizar_cenario(e.get("CENARIO_HAZOP")), e.get("BARREIRA"), _key(e.get("TAG"))) for e in (existentes or []) if e.get("TAG")}
    novos, repetidos, sem_cat, sem_tc = [], 0, set(), []
    for n, linha in enumerate(linhas, 2):
        if not linha:
            continue
        tag, desc = cel(linha, i_tag), cel(linha, i_desc)
        marcados = [cen for i, cen in eventos if i < len(linha) and _key(linha[i]) == "SIM"]
        if not marcados or (not tag and not desc):
            continue
        barreira = _key(cel(linha, i_bar)).replace(" ", "")
        if not re.fullmatch(r"B(?:10|[1-9])", barreira):
            avisos.append(f"ELEMENTOS_PID, linha {n}: {tag or desc} marcado com 'sim', mas a barreira '{cel(linha, i_bar)}' não é B1 a B10; não entrou.")
            continue
        lado = _key(cel(linha, i_lado))
        mitigadora = lado.startswith("MITIG") if lado else int(barreira[1:]) >= 6
        aplica = _key(cel(linha, i_apl))
        for cen in marcados:
            fonte = "APR" if cen in apr else "HAZOP"
            itens = catalogo.get((fonte, cen))
            if not itens:
                sem_cat.add(cen); continue
            destinos = []   # (CENARIO_APR, CENARIO_HAZOP, códigos)
            if mitigadora:
                cods = [c for c, d in itens if c.startswith("C") and not (barreira == "B7" and "EXPLOSAO" in _key(d))]
                destinos.append((cen if fonte == "APR" else "", "" if fonte == "APR" else cen, cods))
            else:
                ameacas = [(c, d) for c, d in itens if c.startswith("A")]
                if "PRESS" in aplica and "NAO SAO" not in aplica and barreira != "B1":
                    cods = [c for c, d in ameacas if _PRESSAO.search(_key(d))]
                    if cods:
                        destinos.append((cen if fonte == "APR" else "", "" if fonte == "APR" else cen, cods))
                    if fonte == "APR":
                        for h, ligadas in links.items():
                            if cen in (ligadas or []) and h in hz and "PRESSAO MAIOR" in _key(hz[h].get("Desvio")):
                                cods_h = [c for c, _ in catalogo.get(("HAZOP", h), []) if c.startswith("A")]
                                if cods_h:
                                    destinos.append((cen, h, cods_h))
                    if not destinos:
                        destinos.append((cen if fonte == "APR" else "", "" if fonte == "APR" else cen, [c for c, _ in ameacas]))
                        avisos.append(f"ELEMENTOS_PID, linha {n}: {tag or desc} é de pressão, mas o cenário {cen} não tem ameaça de pressão nem HAZOP de pressão maior ligado; entrou em todas as ameaças. Conferir o TC_LIST.")
                elif barreira == "B1" or "NAO SAO" in aplica:
                    destinos.append((cen if fonte == "APR" else "", "" if fonte == "APR" else cen, [c for c, d in ameacas if not _PRESSAO.search(_key(d))]))
                else:
                    destinos.append((cen if fonte == "APR" else "", "" if fonte == "APR" else cen, [c for c, _ in ameacas]))
            for cen_a, cen_h, cods in destinos:
                if not cods:
                    sem_tc.append(f"{tag or desc} ({cen})"); continue
                tc_hazop = bool(cen_a and cen_h)
                chave = (cen_a, cen_h, barreira, _key(tag))
                # HAZOP ligado à APR: o elemento da lista com só o CENARIO_HAZOP já entra neste BowTie.
                if tag and (chave in ja or (cen_h and ("", cen_h, barreira, _key(tag)) in ja)):
                    repetidos += 1; continue
                ja.add(chave)
                textos = dict(catalogo.get(("HAZOP", cen_h) if (tc_hazop or not cen_a) else ("APR", cen_a), []))
                item = {k: "" for k in COLUMNS}
                item.update({"CENARIO_APR": cen_a, "CENARIO_HAZOP": cen_h, "BARREIRA": barreira, "TAG": tag, "DESCRIPTION": desc,
                             "FLOC": cel(linha, i_floc), "TC_LIST": ",".join(cods),
                             "AMEACA_OU_CONSEQUENCIA": " | ".join(f"{c}: {textos.get(c, '')}" for c in cods),
                             "REFERENCIAS": cel(linha, i_doc), "LINHA": f"{n} da aba ELEMENTOS_PID", "_PID": True})
                if tc_hazop:
                    item["_TC_FONTE"] = "HAZOP"
                novos.append(item)
    wb.close()
    if novos:
        avisos.append(f"ELEMENTOS_PID: {len(novos)} elemento(s) dos P&IDs entraram nos BowTies pelas marcações 'sim'; o TC_LIST foi montado pelas colunas LADO e APLICA_A. Conferir nas abas B1 a B10.")
    if repetidos:
        avisos.append(f"ELEMENTOS_PID: {repetidos} marcação(ões) já estavam na aba ELEMENTOS com a mesma TAG, barreira e cenário; não foram repetidas.")
    if sem_cat:
        avisos.append(f"ELEMENTOS_PID: os cenários {', '.join(sorted(sem_cat))} não estão na aba TC_CENARIOS; as marcações 'sim' deles não entraram.")
    if sem_tc:
        avisos.append("ELEMENTOS_PID: sem ameaça ou consequência compatível, não entraram: " + "; ".join(sem_tc[:15]) + (" ..." if len(sem_tc) > 15 else "") + ".")
    return novos, avisos


def parse_catalogo(data):
    """Lê a aba TC_CENARIOS da lista (FONTE, CENARIO, CODIGO, TIPO, DESCRICAO), se existir.

    Devolve {("APR"|"HAZOP", "N1.2"): [(codigo, descricao), ...]} com ameaças (A..) e
    consequências (C..) na ordem da planilha. Sem a aba, devolve {} e o site usa as
    causas e efeitos extraídos dos PDFs, como antes.
    """
    wb = load_workbook(BytesIO(data), read_only=True, data_only=True)
    if "TC_CENARIOS" not in wb.sheetnames:
        wb.close()
        return {}
    ws = wb["TC_CENARIOS"]
    linhas = ws.iter_rows(values_only=True)
    cab = [_key(v) for v in next(linhas, ())]
    try:
        i_fonte, i_cen, i_cod, i_desc = (cab.index(c) for c in ("FONTE", "CENARIO", "CODIGO", "DESCRICAO"))
    except ValueError:
        wb.close()
        return {}
    catalogo = {}
    for linha in linhas:
        if not linha or max(i_fonte, i_cen, i_cod, i_desc) >= len(linha):
            continue
        fonte = _key(linha[i_fonte]); cen = normalizar_cenario(linha[i_cen])
        cod = _key(linha[i_cod]).replace(" ", ""); desc = str(linha[i_desc] or "").strip()
        if fonte not in ("APR", "HAZOP") or not cen or not re.fullmatch(r"[AC]\d+", cod) or not desc:
            continue
        catalogo.setdefault((fonte, cen), []).append((cod, desc))
    wb.close()
    return catalogo


def _parecido(x, y, limite=0.85):
    """Compara dois textos ignorando acentos, caixa e pontuação."""
    from difflib import SequenceMatcher
    kx = re.sub(r"[^A-Z0-9 ]", " ", _key(x)); ky = re.sub(r"[^A-Z0-9 ]", " ", _key(y))
    kx = re.sub(r"\s+", " ", kx).strip(); ky = re.sub(r"\s+", " ", ky).strip()
    if not kx or not ky:
        return False
    return kx == ky or SequenceMatcher(None, kx, ky).ratio() >= limite


_OPOSTOS = (("ALTA", "BAIXA"), ("ALTO", "BAIXO"), ("MAIOR", "MENOR"), ("ABERTA", "FECHADA"), ("ABERTO", "FECHADO"))


def _repetido(x, y):
    """Textos que dizem a mesma coisa com outras palavras (mesmos TAGs/números e sem sentido oposto)."""
    if not _parecido(x, y, 0.75):
        return False
    tx, ty = set(_key(x).replace(",", " ").split()), set(_key(y).replace(",", " ").split())
    if {t for t in tx if re.search(r"\d", t)} != {t for t in ty if re.search(r"\d", t)}:
        return False
    return not any((a in tx and b in ty) or (b in tx and a in ty) for a, b in _OPOSTOS)


def _excluido(excluir, cen, prefixo, desc):
    """Texto marcado com "não" na aba AMEACAS_CONSEQUENCIAS para este cenário (A = ameaça, C = consequência)."""
    alvo = (excluir or {}).get(cen, {}).get(prefixo, [])
    achado = next((t for t in alvo if _parecido(t, desc)), None)
    if achado and "#USADOS" in excluir:
        excluir["#USADOS"].add((cen, prefixo, achado))
    return achado


def _montar_codigos(aprs, linked_hazop, catalogo, top="", excluir=None):
    """Junta ameaças e consequências do evento topo numa só numeração.

    Regra da equipe (BowTie #01 da UTE-CBT): do HAZOP vinculado à APR entram só as
    causas, como ameaças; as consequências do BowTie vêm dos efeitos da APR, porque a
    consequência do HAZOP descreve o efeito do desvio (em geral o próprio evento topo).
    Causa do HAZOP igual ao evento topo também não entra. Sem APR (BowTie só de HAZOP),
    as consequências do HAZOP são usadas.
    Devolve (ameaças, consequências, mapa, origem, descartados).
    """
    ameacas, consequencias, mapa, origem, descartados = [], [], {}, {}, []
    fontes = [("APR", a["ID"], a) for a in aprs] + [("HAZOP", h["ID"], h) for h in linked_hazop]
    tem_catalogo = any(catalogo.get((f, c)) for f, c, _ in fontes)
    for fonte, cen, cenario in fontes:
        itens = catalogo.get((fonte, cen), [])
        if not itens and tem_catalogo and fonte == "HAZOP" and aprs:
            # HAZOP ligado à APR sem linha na aba TC_CENARIOS: as causas do PDF entram como ameaças.
            itens = [(f"A{i}", t) for i, t in enumerate(_causas(cenario.get("Causa")), 1)]
        elif not itens and tem_catalogo:
            # APR (ou HAZOP de BowTie só de HAZOP) sem linha na aba TC_CENARIOS, com outros cenários
            # do mesmo BowTie no catálogo: ameaças e consequências vêm do PDF, para o BowTie não sair
            # sem consequências.
            efeitos = cenario.get("Possíveis efeitos") if fonte == "APR" else cenario.get("Consequência")
            causas = cenario.get("Causas") if fonte == "APR" else cenario.get("Causa")
            itens = [(f"A{i}", t) for i, t in enumerate(_causas(causas), 1)] + [(f"C{i}", t) for i, t in enumerate(_causas(efeitos), 1)]
            if itens:
                descartados.append(f"{fonte} {cen.lstrip('N')} não está na aba TC_CENARIOS da lista; ameaças e consequências dele foram copiadas do PDF")
        for cod, desc in itens:
            lista, prefixo = (ameacas, "A") if cod.startswith("A") else (consequencias, "C")
            if _excluido(excluir, cen, prefixo, desc):
                mapa[(fonte, cen, cod)] = None
                mapa[("#EXCL", fonte, cen, cod)] = True
                descartados.append(f"{'ameaça' if prefixo == 'A' else 'consequência'} {cod} da {fonte} {cen.lstrip('N')} ({desc}) retirada: marcada com \"não\" na aba AMEACAS_CONSEQUENCIAS")
                continue
            if fonte == "HAZOP" and aprs:
                if prefixo == "C":
                    igual = next((c for c, d in consequencias if _parecido(d, desc)), None)
                    mapa[(fonte, cen, cod)] = igual
                    if not igual:
                        descartados.append(f"consequência {cod} do HAZOP {cen.lstrip('N')} ({desc}) não entra: descreve o efeito do desvio, não uma consequência do evento topo")
                    continue
                if top and _parecido(desc, top):
                    mapa[(fonte, cen, cod)] = None
                    descartados.append(f"causa {cod} do HAZOP {cen.lstrip('N')} ({desc}) não entra: é o próprio evento topo")
                    continue
            k = _key(desc)
            novo = next((c for c, d in lista if _key(d) == k), None)
            if novo is None:
                novo = f"{prefixo}{len(lista) + 1}"
                lista.append((novo, desc))
                origem[novo] = fonte
            mapa[(fonte, cen, cod)] = novo
    return ameacas, consequencias, mapa, origem, descartados


def _fonte_tc(e):
    """Cenário dono dos códigos do TC_LIST. Elemento do P&ID marcado num evento topo da APR, mas
    ligado à ameaça de um HAZOP desse evento, vem com CENARIO_APR (escolhe o BowTie) e
    _TC_FONTE = 'HAZOP' (os códigos são do HAZOP)."""
    if e.get("_TC_FONTE") == "HAZOP" and e.get("CENARIO_HAZOP"):
        return ("HAZOP", e["CENARIO_HAZOP"])
    return ("APR", e["CENARIO_APR"]) if e.get("CENARIO_APR") else ("HAZOP", e.get("CENARIO_HAZOP"))


def _remapear_elemento(e, mapa):
    """Troca os códigos do TC_LIST da lista pelos códigos finais da aba BT.
    Códigos que apontam para item descartado saem do TC_LIST e ficam em _FORA."""
    if not e.get("TC_LIST"):
        return e
    fonte, cen = _fonte_tc(e)
    codigos = [c for c in re.split(r"[\s,;]+", _key(e["TC_LIST"])) if c]
    novos, fora = [], []
    for c in codigos:
        chave = (fonte, cen, c)
        if chave in mapa and mapa[chave] is None:
            fora.append(c)
        else:
            novos.append(mapa.get(chave, c))
    if novos == codigos:
        return e
    e = dict(e)
    e["TC_LIST"] = ", ".join(dict.fromkeys(novos))
    e["_FORA"] = fora
    return e


_CONECTIVOS = {"E", "DE", "DA", "DO", "DAS", "DOS", "A", "O", "AS", "OS", "AO", "AOS", "EM", "NO", "NA", "NOS", "NAS", "COM",
               "PARA", "POR", "PELA", "PELO", "OU", "SOBRE", "ENTRE", "SEM"}


def _separar_sem_marcador(linhas):
    """Itens de uma célula sem "-" no início: o PDF quebra cada item em várias linhas.

    Uma linha começa item novo quando começa com letra maiúscula, não é só uma TAG
    ("DE1441A/B") e a linha anterior não termina em conectivo ("Falha de manutenção e" +
    "montagem") nem em vírgula ou barra."""
    partes = []
    for linha in linhas:
        anterior = partes[-1] if partes else ""
        ultima = _key(anterior.split()[-1]) if anterior.split() else ""
        tag = not re.search(r"[a-zà-ú]", linha) and re.search(r"\d", linha)  # "DE1441A/B", "YV-7-1A/2A"
        continua = (not linha[:1].isalpha() or not linha[:1].isupper() or tag or ultima in _CONECTIVOS
                    or anterior.rstrip().endswith((",", "/", "-", "(")))
        if partes and continua:
            partes[-1] += " " + linha
        else:
            partes.append(linha)
    return partes


def _causas(texto):
    """Itens de causa sem o trecho entre colchetes ("[Linha de 250mm da válvula ...]"),
    que identifica o trecho analisado e não é uma causa."""
    bruto = re.sub(r"\[[^\]]*\]", "", str(texto or ""))
    linhas = [l.strip() for l in _texto(bruto).splitlines() if l.strip()]
    if any(re.match(r"^[-•]", l) for l in linhas):
        brutos = _lines(bruto)
    else:
        brutos = _separar_sem_marcador(linhas)
    itens = []
    for t in brutos:
        # Aspas e ponto e vírgula que sobram da célula do PDF ('"-Falha no processo ;', 'Falha das BB-20209 A/B/C"').
        t = t.strip().strip("\"'“”").lstrip("- ").strip().rstrip(";").strip().strip("\"'“”").strip()
        if t:
            itens.append(t)
    return itens


def conferir_cenarios_lista(elements, apr_ids, hazop_ids):
    """Confere se os cenários da lista existem entre os lidos nos PDFs.

    Devolve (erro, aviso). erro: nenhum elemento casou com a APR (ou com o HAZOP) embora a
    lista traga elementos desse estudo; nesse caso os BowTies sairiam sem barreiras.
    aviso: parte dos cenários da lista não existe nos PDFs.
    """
    apr_ids, hazop_ids = set(apr_ids), set(hazop_ids)
    lista_a = {e["CENARIO_APR"] for e in elements if e.get("CENARIO_APR")}
    lista_h = {e["CENARIO_HAZOP"] for e in elements if e.get("CENARIO_HAZOP")}
    fora_a, fora_h = sorted(lista_a - apr_ids), sorted(lista_h - hazop_ids)
    def amostra(v):
        return ", ".join(v[:8]) + (" ..." if len(v) > 8 else "")
    erros = []
    if lista_a and not (lista_a & apr_ids):
        erros.append(f"nenhum cenário APR da lista ({amostra(sorted(lista_a))}) existe na APR enviada, cujos cenários IV/V são {amostra(sorted(apr_ids))}")
    if lista_h and not (lista_h & hazop_ids):
        erros.append(f"nenhum cenário HAZOP da lista ({amostra(sorted(lista_h))}) existe no HAZOP enviado")
    if erros:
        return ("A lista de elementos não corresponde aos PDFs: " + "; ".join(erros)
                + ". Confira se a lista é deste estudo e use na coluna CENARIO_APR/CENARIO_HAZOP os IDs mostrados na tabela de cenários acima."), ""
    avisos = []
    if fora_a: avisos.append(f"APR {amostra(fora_a)}")
    if fora_h: avisos.append(f"HAZOP {amostra(fora_h)}")
    return "", ("Cenários da lista que não existem nos PDFs (os elementos deles não entram): " + "; ".join(avisos) + ".") if avisos else ""


def _sem_colchetes(texto):
    return re.sub(r"\s+", " ", re.sub(r"\[[^\]]*\]", "", str(texto or ""))).strip(" -")


def agrupar_eventos_topo(apr_candidates):
    """Sugere o nº do evento topo de cada cenário APR: mesmo nó e mesmo perigo
    (desconsiderando o trecho entre colchetes) ficam no mesmo BowTie. A sugestão
    é editável na tela; é só um ponto de partida."""
    grupos, chaves = {}, {}
    for a in apr_candidates:
        chave = (str(a.get("Nó")), _key(_sem_colchetes(a.get("Perigo"))))
        if chave not in chaves:
            chaves[chave] = len(chaves) + 1
        grupos[a["ID"]] = chaves[chave]
    return grupos


def codigo_projeto(project):
    return re.sub(r"[^A-Z0-9]+", "-", _key(project)).strip("-") or "PROJETO"


def nome_evento_topo(numero, project):
    return f"Evento Topo #{int(numero):02d}_BT-{codigo_projeto(project)}-{int(numero):03d}"


def _eventos(apr_candidates, grupos):
    """Agrupa os cenários APR pelo nº do evento topo; nº 0 = cenário sem BowTie."""
    eventos = {}
    for a in apr_candidates:
        n = grupos.get(a["ID"])
        n = 0 if n is None else int(n)
        if n > 0:
            eventos.setdefault(n, []).append(a)
    return dict(sorted(eventos.items()))


def _numero_no(texto):
    achado = re.search(r"N[OÓ]\s*-?\s*(\d+(?:\.\d+)*)", str(texto or ""), flags=re.I)
    return achado.group(1) if achado else ""


def _preenchida(celula):
    f = celula.fill
    if not f or f.fill_type != "solid":
        return False
    cor = f.fgColor
    if cor.type == "theme":
        return cor.theme not in (0, None) or bool(cor.tint)
    return cor.type == "rgb" and str(cor.rgb).upper() not in ("FFFFFFFF", "00000000", "FFFFFF")


def _ler_matriz_bt(wb, apr_ids, hazop_ids):
    """Lê a matriz no formato da equipe (cenários APR em colunas a partir de I e
    cenários HAZOP em linhas a partir da 12); a célula pintada indica o vínculo."""
    for ws in wb.worksheets:
        if "SISTEMA NA APR" not in _key(ws.cell(1, 8).value):
            continue
        colunas = {}
        for c in range(9, ws.max_column + 1):
            no, cen = _numero_no(ws.cell(1, c).value), str(ws.cell(4, c).value or "").strip()
            if no and cen:
                colunas[c] = normalizar_cenario(f"{no}.{cen}")
        links, ignorados = {}, 0
        for r in range(12, ws.max_row + 1):
            no, cen = _numero_no(ws.cell(r, 8).value), str(ws.cell(r, 6).value or "").strip()
            if not no or not cen:
                continue
            h = normalizar_cenario(f"{no}.{cen}")
            for c, a in colunas.items():
                if not _preenchida(ws.cell(r, c)):
                    continue
                if h not in hazop_ids or a not in apr_ids:
                    ignorados += 1
                    continue
                links.setdefault(h, [])
                if a not in links[h]:
                    links[h].append(a)
        avisos = [f"{ignorados} célula(s) pintada(s) ligam cenários que não são IV/V nos PDFs lidos e foram ignoradas."] if ignorados else []
        return links, avisos
    return None


def ler_correlacoes(data, apr_ids, hazop_ids):
    """Lê vínculos HAZOP -> APR de uma planilha.

    Aceita a matriz exportada pelo próprio site (colunas APR_ID e HAZOP_ID) e
    planilhas com colunas equivalentes, como "Desvio HAZOP" e "Cenário APR".
    Devolve ({hazop_id: [apr_id, ...]}, avisos).
    """
    apr_ids, hazop_ids = set(apr_ids), set(hazop_ids)
    completo = load_workbook(BytesIO(data), data_only=True)
    lido = _ler_matriz_bt(completo, apr_ids, hazop_ids)
    if lido is not None:
        return lido
    wb = load_workbook(BytesIO(data), read_only=True, data_only=True)
    def coluna(cabecalho, preferidas, contem):
        for i, c in enumerate(cabecalho):
            if c in preferidas:
                return i
        for i, c in enumerate(cabecalho):
            if all(p in c for p in contem):
                return i
        return None
    for ws in wb.worksheets:
        linhas = list(ws.iter_rows(min_row=1, max_row=min(ws.max_row or 1, 2000), values_only=True))
        for pos, linha in enumerate(linhas[:15]):
            cab = [re.sub(r"[^A-Z]", "", _key(v)) for v in linha]
            ca = coluna(cab, {"APRID", "CENARIOAPR", "CENARIOAPRRELACIONADO"}, ("CENARIO", "APR"))
            ch = coluna(cab, {"HAZOPID", "DESVIOHAZOP", "CENARIOHAZOP"}, ("HAZOP",))
            if ca is None or ch is None or ca == ch:
                continue
            links, avisos, ignorados = {}, [], 0
            for numero, linha_dados in enumerate(linhas[pos + 1:], pos + 2):
                if not linha_dados or max(ca, ch) >= len(linha_dados):
                    continue
                h = normalizar_cenario(linha_dados[ch]); a = normalizar_cenario(linha_dados[ca])
                if not h or not a:
                    continue
                if h not in hazop_ids or a not in apr_ids:
                    ignorados += 1
                    continue
                links.setdefault(h, [])
                if a not in links[h]:
                    links[h].append(a)
            wb.close()
            if ignorados:
                avisos.append(f"{ignorados} linha(s) da planilha ligam cenários que não são IV/V na APR ou no HAZOP lidos e foram ignoradas.")
            return links, avisos
    wb.close()
    raise ValueError("Não encontrei colunas de cenário APR e de cenário HAZOP na planilha (ex.: APR_ID e HAZOP_ID).")


def _label(c, source):
    return f"{source}: {c.get('ID','')} | {c.get('Sistema','')} | CENÁRIO {c.get('Cenário','')}"


def _risk(c):
    return " | ".join(f"{d}: {c.get('Sev '+d)}" for d in "SPMI" if c.get("Sev "+d))


def matrix_rows(apr, hazop, links):
    """One row per source scenario, with confirmed links expanded explicitly."""
    rows = []
    apr_by_id = {c["ID"]: c for c in apr}
    hazop_by_id = {c["ID"]: c for c in hazop}
    for a in apr:
        connected = [h for h in hazop if a["ID"] in links.get(h["ID"], [])]
        for h in (connected or [None]):
            rows.append({"APR_ID": a["ID"], "APR_RELATÓRIO": a.get("Relatório"), "APR_NÓ": a.get("Nó"), "APR_SISTEMA": a.get("Sistema"),
                "APR_CENÁRIO": a.get("Cenário"), "APR_EVENTO_TOPO": a.get("Perigo"),
                "APR_CAUSA": a.get("Causas"), "APR_EFEITO": a.get("Possíveis efeitos"),
                "APR_PROTEÇÕES": a.get("Proteções (texto original)"), "APR_SEVERIDADE": _risk(a),
                "APR_PÁGINA": a.get("Página PDF"),
                "HAZOP_ID": h["ID"] if h else "", "HAZOP_RELATÓRIO": h.get("Relatório") if h else "",
                "HAZOP_NÓ": h.get("Nó") if h else "",
                "HAZOP_SISTEMA": h.get("Sistema") if h else "",
                "HAZOP_CENÁRIO": h.get("Cenário") if h else "",
                "HAZOP_DESVIO": h.get("Desvio") if h else "",
                "HAZOP_CAUSA": h.get("Causa") if h else "",
                "HAZOP_CONSEQUÊNCIA": h.get("Consequência") if h else "",
                "HAZOP_SALVAGUARDAS": h.get("Detecção e salvaguardas") if h else "",
                "HAZOP_SEVERIDADE": _risk(h) if h else "",
                "HAZOP_PÁGINA": h.get("Página PDF") if h else "",
                "SITUAÇÃO": "CORRELAÇÃO INDICADA - REVISAR" if h else "APR SEM CORRELAÇÃO - REVISAR"})
    for h in hazop:
        if not links.get(h["ID"]):
            rows.append({"APR_ID": "", "HAZOP_ID": h["ID"], "HAZOP_RELATÓRIO": h.get("Relatório"), "HAZOP_NÓ": h.get("Nó"),
                "HAZOP_SISTEMA": h.get("Sistema"), "HAZOP_CENÁRIO": h.get("Cenário"),
                "HAZOP_DESVIO": h.get("Desvio"), "HAZOP_CAUSA": h.get("Causa"),
                "HAZOP_CONSEQUÊNCIA": h.get("Consequência"), "HAZOP_PÁGINA": h.get("Página PDF"),
                "HAZOP_SALVAGUARDAS": h.get("Detecção e salvaguardas"), "HAZOP_SEVERIDADE": _risk(h),
                "SITUAÇÃO": "HAZOP SEM CORRELAÇÃO - REVISAR"})
    if any(a not in apr_by_id for ids in links.values() for a in ids) or any(h not in hazop_by_id for h in links):
        raise ValueError("A correlação menciona cenário inexistente nos documentos enviados.")
    return rows


def export_matrix(rows, issues=()):
    wb = Workbook(); ws = wb.active; ws.title = "Matriz APR HAZOP"
    headers = ("APR_ID", "APR_RELATÓRIO", "APR_NÓ", "APR_SISTEMA", "APR_CENÁRIO", "APR_EVENTO_TOPO", "APR_CAUSA", "APR_EFEITO", "APR_PROTEÇÕES", "APR_SEVERIDADE", "APR_PÁGINA",
               "HAZOP_ID", "HAZOP_RELATÓRIO", "HAZOP_NÓ", "HAZOP_SISTEMA", "HAZOP_CENÁRIO", "HAZOP_DESVIO", "HAZOP_CAUSA", "HAZOP_CONSEQUÊNCIA", "HAZOP_SALVAGUARDAS", "HAZOP_SEVERIDADE", "HAZOP_PÁGINA", "SITUAÇÃO")
    ws.append(headers)
    for row in rows:
        ws.append([_cell(row.get(k)) if isinstance(row.get(k), str) else row.get(k) for k in headers])
    ws.auto_filter.ref = f"A1:W{max(2,ws.max_row)}"
    for c in ws[1]:c.fill=PatternFill("solid",fgColor="18335C");c.font=Font(color="FFFFFF",bold=True)
    for c in ws["W"][1:]:c.fill=PatternFill("solid",fgColor="FFF0B3")
    for column in ws.columns:ws.column_dimensions[column[0].column_letter].width=55 if column[0].column in (4,6,7,8,9,15,17,18,19,20) else 23
    review = wb.create_sheet("Pendências");review.append(["PENDÊNCIA"])
    for issue in issues:review.append([issue])
    review.column_dimensions["A"].width=100
    buf=BytesIO();wb.save(buf);return buf.getvalue()


MODELO_MATRIZ = Path(__file__).resolve().parent / "assets" / "modelo_matriz_bt.xlsx"
VERDE_VINCULO = PatternFill("solid", fgColor=Color(theme=9))  # mesmo verde da MATRIZ_BT_UTE_CBT


def _lista_tracos(valor):
    itens = _lines(valor)
    return "\n".join(f"- {i.lstrip('- ').strip()}" for i in itens) if itens else str(valor or "").strip()


def _texto(valor):
    valor = "" if valor is None else valor
    return ("'" + valor) if isinstance(valor, str) and valor.startswith("=") else valor


def _revisao(relatorio):
    achado = re.search(r"REV\.?\s*([A-Z0-9]+)\s*$", _key(relatorio))
    return achado.group(1) if achado else ""


def excel_matriz_bt(apr_candidates, hazop_candidates, links, grupos, project, relatorio_apr="", relatorio_hazop=""):
    """Matriz APR x HAZOP no formato usado pela equipe (MATRIZ_BT_UTE_XXX).

    Cenários APR IV/V em colunas (a partir de I), ordenados pelo nº do evento topo, com o
    nome do evento topo repetido em cada coluna (linha 9, sem mesclagem);
    cenários HAZOP ligados à APR (de qualquer severidade) em linhas, a partir da 12;
    célula verde = vínculo indicado.
    """
    wb = load_workbook(MODELO_MATRIZ)
    ws = wb["APR X HAZOP"]
    proj = codigo_projeto(project)
    ws.title = f"APR X HAZOP_{proj} - {__import__('datetime').date.today().year}"[:31]
    estilo_col = {r: copy(ws.cell(r, 9)._style) for r in range(1, 13)}
    estilo_lin = {c: copy(ws.cell(12, c)._style) for c in range(1, 9)}
    altura_lin = ws.row_dimensions[12].height
    largura = ws.column_dimensions["I"].width
    for c in range(9, 10):
        for r in range(1, 13):
            ws.cell(r, c).value = None
    eventos = _eventos(apr_candidates, grupos)
    colunas = [(n, a) for n, aprs in eventos.items() for a in aprs]
    for pos, (n, a) in enumerate(colunas, 9):
        valores = [
            f"NÓ {a.get('Nó')} - {a.get('Sistema','')}" if a.get("Nó") is not None else a.get("Sistema", ""),
            a.get("Documentos de referência", ""), a.get("Trecho de análise", ""), a.get("Cenário", ""),
            a.get("Perigo", ""), _lista_tracos(a.get("Causas")), _lista_tracos(a.get("Possíveis efeitos")),
            a.get("Proteções (texto original)", ""), "",
        ]
        for r, valor in enumerate(valores, 1):
            cel = ws.cell(r, pos)
            cel._style = copy(estilo_col[r])
            cel.value = _texto(valor)
        for r in (10, 11):
            ws.cell(r, pos)._style = copy(estilo_col[r])
        ws.column_dimensions[ws.cell(1, pos).column_letter].width = largura
    # Sem mesclagem: cada coluna da APR recebe o nome do seu evento topo, para que
    # filtros, cópias e conferências não dependam de células mescladas.
    for i, (n, _) in enumerate(colunas):
        ws.cell(9, 9 + i).value = nome_evento_topo(n, project)
    col_por_apr = {a["ID"]: 9 + i for i, (_, a) in enumerate(colunas)}
    # Como na matriz da equipe: só entram as linhas do HAZOP ligadas a algum cenário da APR.
    hazop = sorted([h for h in hazop_candidates if any(a in col_por_apr for a in links.get(h["ID"], []))], key=lambda h: (tuple(int(x) for x in re.findall(r"\d+", str(h.get("Nó") or ""))) or (999,), int(h.get("Cenário") or 0)))
    for r, h in enumerate(hazop, 12):
        valores = [h.get("Fluxogramas", ""), h.get("Desvio", ""), _lista_tracos(h.get("Causa")),
                   _lista_tracos(h.get("Consequência")), h.get("Detecção e salvaguardas", ""), h.get("Cenário", ""),
                   h.get("Descrição do nó", ""), f"Nó {h.get('Nó')} - {h.get('Sistema','')}" if h.get("Nó") is not None else h.get("Sistema", "")]
        for c, valor in enumerate(valores, 1):
            cel = ws.cell(r, c)
            cel._style = copy(estilo_lin[c])
            cel.value = _texto(valor)
        for c in range(9, 9 + len(colunas)):
            ws.cell(r, c)._style = copy(estilo_col[12])
            ws.cell(r, c).value = None
        for a in links.get(h["ID"], []):
            if a in col_por_apr:
                ws.cell(r, col_por_apr[a]).fill = VERDE_VINCULO
        ws.row_dimensions[r].height = altura_lin
    if not hazop:
        for c in range(1, 10):
            ws.cell(12, c)._style = copy(estilo_lin.get(c, estilo_col[12]))
    if not colunas:
        for r in range(1, 13):
            ws.cell(r, 9).value = None
    ws["A1"] = f"{proj}\nMatriz de cenários candidatos a BowTie\n\n{relatorio_apr or ''}\n"
    capa = wb["CAPA"]
    capa["B2"] = relatorio_apr or None
    capa["C2"] = relatorio_hazop or None
    doc = wb["Documentação"]
    doc["C4"] = _revisao(relatorio_apr) or None
    doc["C5"] = _revisao(relatorio_hazop) or None
    doc["D4"] = f"ANÁLISE PRELIMINAR DE RISCOS - APR ({proj})"
    doc["D5"] = f"Estudo de Perigos e Operabilidade - HAZOP ({proj})"
    buf = BytesIO(); wb.save(buf); return buf.getvalue()


def export_pendencias(issues):
    wb=Workbook();ws=wb.active;ws.title="Pendências"
    ws.append(["PENDÊNCIA"])
    for issue in issues:ws.append([issue])
    ws["A1"].fill=PatternFill("solid",fgColor="18335C");ws["A1"].font=Font(color="FFFFFF",bold=True)
    ws.column_dimensions["A"].width=120
    for row in ws.iter_rows(min_row=2):
        row[0].alignment=Alignment(wrap_text=True,vertical="top")
    buf=BytesIO();wb.save(buf);return buf.getvalue()


LINHAS_RELACOES = 300


def _sev(c):
    return " ".join(f"{d}:{c.get('Sev '+d)}" for d in "SPMI" if c.get("Sev " + d))


def itens_ameacas_consequencias(apr_candidates, hazop_candidates, links=None, hazop_todos=None, catalogo=None):
    """Linhas da aba AMEACAS_CONSEQUENCIAS: [(cenário, [(ameaça, marca)], [(consequência, marca)])].

    Entram as ameaças e consequências do PDF e, quando a lista de elementos tem a aba
    TC_CENARIOS, também os itens da lista que o PDF não tem. Marca inicial: com itens da lista
    para o cenário, "sim" só para o que a lista tem (é o que o BowTie usa); sem itens da
    lista, "sim" para tudo. Do HAZOP ligado à APR vêm só as ameaças.
    """
    links = links or {}
    cat = {}
    for (_, c), itens in (catalogo or {}).items():
        cat.setdefault(c, []).extend(itens)
    hz = {h["ID"]: h for h in (hazop_todos or [])}
    hz.update({h["ID"]: h for h in hazop_candidates})
    fontes = [(a["ID"], a.get("Causas"), a.get("Possíveis efeitos"), True) for a in apr_candidates]
    ligados = list(dict.fromkeys(h for h, aprs in links.items() if aprs and h in hz))
    fontes += [(h, hz[h].get("Causa"), None, False) for h in ligados]
    fontes += [(h["ID"], h.get("Causa"), h.get("Consequência"), True) for h in hazop_candidates if h["ID"] not in ligados]
    linhas = []
    for cen, causas, efeitos, com_c in fontes:
        grupos_txt = []
        for pref, textos in (("A", _causas(causas)), ("C", _causas(efeitos) if com_c else [])):
            itens_cat = [d for cod, d in cat.get(cen, []) if cod.startswith(pref)]
            marcados = [(t, "sim" if cen not in cat or any(_parecido(t, d) for d in itens_cat) else "não") for t in textos]
            if pref == "A" or com_c:
                marcados += [(d, "sim") for d in itens_cat if not any(_parecido(t, d) for t in textos)]
            grupos_txt.append(marcados)
        linhas.append((cen, grupos_txt[0], grupos_txt[1]))
    return linhas


def planilha_relacoes(apr_candidates, hazop_candidates, links=None, grupos=None, project="", hazop_todos=None, catalogo=None):
    """Planilha só de relações para preencher e enviar ao site.

    RELACOES: uma linha por vínculo HAZOP -> APR (CENARIO_HAZOP e CENARIO_APR).
    EVENTOS_TOPO: nº do evento topo de cada cenário APR (mesmo nº = mesmo BowTie).
    CENARIOS: cenários APR IV/V e todos os cenários do HAZOP (IV/V primeiro), usados nas
    listas suspensas e nas fórmulas de conferência. O HAZOP ligado à APR pode ter qualquer
    severidade, como na matriz da equipe (ex.: UTE-IBT, Nó 1, cenários 2, 5, 6 e 8).
    """
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.comments import Comment
    links = links or {}
    grupos = grupos or agrupar_eventos_topo(apr_candidates)
    ids_iv = {h["ID"] for h in hazop_candidates}
    hazop_lista = list(hazop_candidates) + [h for h in (hazop_todos or []) if h["ID"] not in ids_iv]
    wb = Workbook()
    azul = PatternFill("solid", fgColor="18335C"); branco = Font(name="Arial", color="FFFFFF", bold=True)
    amarelo = PatternFill("solid", fgColor="FFF2CC"); normal = Font(name="Arial", size=10)
    topo = Alignment(wrap_text=True, vertical="top")

    def cabecalho(ws, titulos, larguras):
        ws.append(titulos)
        for i, (c, w) in enumerate(zip(ws[1], larguras), 1):
            c.fill = azul; c.font = branco; c.alignment = Alignment(wrap_text=True, vertical="center")
            ws.column_dimensions[c.column_letter].width = w
        ws.row_dimensions[1].height = 30

    ins = wb.active; ins.title = "INSTRUCOES"
    texto = [
        ("PLANILHA DE RELAÇÕES APR x HAZOP", None),
        ("Projeto", codigo_projeto(project)),
        ("", None),
        ("Como preencher", None),
        ("1", "A planilha vem com todos os cenários IV/V da APR e do HAZOP. Apague as linhas dos cenários que não terão BowTie, nas abas RELACOES e EVENTOS_TOPO: cenário apagado fica sem BowTie e fora da matriz."),
        ("2", "Aba RELACOES: em cada linha, informe o CENARIO_APR e o CENARIO_HAZOP ligados (células amarelas). Um HAZOP ligado a duas APR ocupa duas linhas; uma APR com dois HAZOP também. APR sem HAZOP: deixe CENARIO_HAZOP em branco. O CENARIO_HAZOP ligado à APR pode ser de qualquer severidade: a aba CENARIOS traz os IV/V primeiro e, abaixo, os demais cenários do HAZOP."),
        ("3", "Aba EVENTOS_TOPO: informe o nº do evento topo (célula amarela). Cenários com o mesmo número formam um único BowTie; 0 = cenário sem BowTie (fica fora da matriz, como acontece ao apagar a linha). Para o HAZOP, o número só vale quando ele não está ligado a nenhuma APR (BowTie só de HAZOP); HAZOP ligado segue o BowTie da APR."),
        ("4", "Aba AMEACAS_CONSEQUENCIAS: cada ameaça e cada consequência dos cenários (do PDF e da lista de elementos) vem numa linha, com 'sim' (entra no BowTie) ou 'não' (fica fora). Item com 'sim' que a lista de elementos não tem entra no BowTie sem barreira e fica nas pendências para associar os elementos. Do HAZOP ligado à APR entram só as ameaças; as consequências do BowTie vêm da APR."),
        ("5", "As colunas brancas (desvio, causa, perigo, nome do BowTie) são fórmulas de conferência e se preenchem sozinhas. TEXTO_DO_EVENTO_TOPO é opcional: preencha em uma linha do grupo para fixar o texto da célula I6 da aba BT; em branco, o site monta pelo perigo da APR."),
        ("6", "Envie a planilha corrigida no site, no campo 'Planilha de relações corrigida'. A matriz e os BowTies passam a usar só os cenários e as relações desta planilha."),
        ("", None),
        ("Exemplo", "RELACOES: CENARIO_APR = N1.2 e CENARIO_HAZOP = N1.1. EVENTOS_TOPO: N1.2 = 1 e N1.3 = 1 formam o Evento Topo #01; N9.2 = 0 fica sem BowTie; HAZOP N2.6.7 e N2.6.8 = 7 formam um BowTie só de HAZOP."),
    ]
    for linha in texto:
        ins.append(list(linha))
    ins["A1"].font = Font(name="Arial", bold=True, size=13); ins["A4"].font = Font(name="Arial", bold=True)
    ins["B2"].fill = amarelo
    ins.column_dimensions["A"].width = 16; ins.column_dimensions["B"].width = 120
    for row in ins.iter_rows(min_row=2):
        for c in row:
            c.alignment = topo
            if c.coordinate not in ("A4",):
                c.font = Font(name="Arial", size=10, bold=c.column == 1 and c.row == 2)

    cen = wb.create_sheet("CENARIOS")
    cabecalho(cen, ["APR_ID", "NÓ", "SISTEMA", "PERIGO", "SEVERIDADE", "", "HAZOP_ID", "NÓ", "SISTEMA", "DESVIO", "CAUSA", "SEVERIDADE"],
              [10, 6, 34, 40, 18, 3, 10, 6, 34, 22, 50, 18])
    cen["F1"].fill = PatternFill(fill_type=None)
    for i, a in enumerate(apr_candidates, 2):
        for col, v in zip("ABCDE", [a["ID"], a.get("Nó"), a.get("Sistema", ""), a.get("Perigo", ""), _sev(a)]):
            cen[f"{col}{i}"] = _texto(v); cen[f"{col}{i}"].font = normal; cen[f"{col}{i}"].alignment = topo
    for i, h in enumerate(hazop_lista, 2):
        causa = " | ".join(_lines(h.get("Causa")))
        for col, v in zip("GHIJKL", [h["ID"], h.get("Nó"), h.get("Sistema", ""), h.get("Desvio", ""), causa, _sev(h)]):
            cen[f"{col}{i}"] = _texto(v); cen[f"{col}{i}"].font = normal; cen[f"{col}{i}"].alignment = topo
    fim_a = max(2, len(apr_candidates) + 1); fim_h = max(2, len(hazop_lista) + 1)
    lista_apr = f"CENARIOS!$A$2:$A${fim_a}"; lista_hz = f"CENARIOS!$G$2:$G${fim_h}"

    rel = wb.create_sheet("RELACOES", 1)
    cabecalho(rel, ["CENARIO_APR", "PERIGO_APR", "CENARIO_HAZOP", "DESVIO_HAZOP", "CAUSA_HAZOP", "OBSERVACAO"], [16, 34, 16, 24, 45, 60])
    # Vínculos primeiro; depois cada APR IV/V sem HAZOP e cada HAZOP IV/V sem APR, para a equipe
    # completar ou apagar.
    linhas = [(a, h["ID"]) for h in hazop_lista for a in (links.get(h["ID"]) or [])]
    ligadas = {a for a, _ in linhas}
    linhas += [(a["ID"], "") for a in apr_candidates if a["ID"] not in ligadas]
    linhas += [("", h["ID"]) for h in hazop_candidates if not links.get(h["ID"])]
    total = max(LINHAS_RELACOES, len(linhas) + 50)
    for r in range(2, total + 2):
        a, h = linhas[r - 2] if r - 2 < len(linhas) else ("", "")
        rel[f"A{r}"] = a or None; rel[f"C{r}"] = h or None
        rel[f"B{r}"] = f'=IF($A{r}="","",IFERROR(INDEX(CENARIOS!$D:$D,MATCH($A{r},CENARIOS!$A:$A,0)),"cenário não é IV/V"))'
        rel[f"D{r}"] = f'=IF($C{r}="","",IFERROR(INDEX(CENARIOS!$J:$J,MATCH($C{r},CENARIOS!$G:$G,0)),"cenário não existe no HAZOP"))'
        rel[f"E{r}"] = f'=IF($C{r}="","",IFERROR(INDEX(CENARIOS!$K:$K,MATCH($C{r},CENARIOS!$G:$G,0)),""))'
        for col in "AC":
            rel[f"{col}{r}"].fill = amarelo; rel[f"{col}{r}"].number_format = "@"
        rel[f"F{r}"].fill = amarelo
        for col in "ABCDEF":
            rel[f"{col}{r}"].font = normal; rel[f"{col}{r}"].alignment = topo
    dv_h = DataValidation(type="list", formula1=f"={lista_hz}", allow_blank=True, showErrorMessage=False)
    dv_a = DataValidation(type="list", formula1=f"={lista_apr}", allow_blank=True, showErrorMessage=False)
    rel.add_data_validation(dv_h); rel.add_data_validation(dv_a)
    dv_a.add(f"A2:A{total + 1}"); dv_h.add(f"C2:C{total + 1}")
    rel.auto_filter.ref = f"A1:F{total + 1}"
    rel["A1"].comment = Comment("Cenário da APR (evento topo IV/V). Em branco = HAZOP sem ligação.", "Site")

    eve = wb.create_sheet("EVENTOS_TOPO", 2)
    cabecalho(eve, ["CENARIO", "FONTE", "PERIGO_OU_DESVIO", "EVENTO_TOPO_N", "NOME_DO_BOWTIE", "TEXTO_DO_EVENTO_TOPO (opcional)"], [14, 9, 50, 16, 46, 60])
    textos_usados = set()
    proximo = max([int(v) for k, v in grupos.items() if not str(k).startswith("#") and v] or [0])
    linhas_ev = [(a["ID"], "APR", int(grupos.get(a["ID"]) or 0)) for a in apr_candidates]
    for h in hazop_candidates:
        if h["ID"] in grupos:
            n = int(grupos[h["ID"]] or 0)
        elif links.get(h["ID"]):
            n = None
        else:
            proximo += 1; n = proximo
        linhas_ev.append((h["ID"], "HAZOP", n))
    for r, (cid, fonte, n) in enumerate(linhas_ev, 2):
        eve[f"A{r}"] = cid; eve[f"B{r}"] = fonte; eve[f"D{r}"] = n
        if fonte == "APR":
            eve[f"C{r}"] = f'=IFERROR(INDEX(CENARIOS!$D:$D,MATCH($A{r},CENARIOS!$A:$A,0)),"")'
            eve[f"E{r}"] = f'=IF($D{r}="","",IF($D{r}=0,"SEM BOWTIE","Evento Topo #"&TEXT($D{r},"00")&"_BT-"&INSTRUCOES!$B$2&"-"&TEXT($D{r},"000")))'
        else:
            eve[f"C{r}"] = f'=IFERROR(INDEX(CENARIOS!$J:$J,MATCH($A{r},CENARIOS!$G:$G,0)),"")'
            eve[f"E{r}"] = (f'=IF(COUNTIFS(RELACOES!$C:$C,$A{r},RELACOES!$A:$A,"<>")>0,"VINCULADO À APR (segue o BowTie da APR)",'
                            f'IF($D{r}="","",IF($D{r}=0,"SEM BOWTIE","Evento Topo #"&TEXT($D{r},"00")&"_BT-"&INSTRUCOES!$B$2&"-"&TEXT($D{r},"000"))))')
        if n and n > 0 and grupos.get(f"#TOPO{n}") and n not in textos_usados:
            eve[f"F{r}"] = grupos[f"#TOPO{n}"]; textos_usados.add(n)
        eve[f"F{r}"].fill = amarelo
        eve[f"A{r}"].number_format = "@"; eve[f"D{r}"].fill = amarelo; eve[f"D{r}"].number_format = "0"
        for col in "ABCDEF":
            eve[f"{col}{r}"].font = normal; eve[f"{col}{r}"].alignment = topo
    dv_n = DataValidation(type="whole", operator="between", formula1="0", formula2="999", allow_blank=True)
    eve.add_data_validation(dv_n); dv_n.add(f"D2:D{max(2, len(linhas_ev) + 1)}")
    # AMEACAS_CONSEQUENCIAS: cada ameaça e cada consequência dos cenários candidatos, com
    # "sim" (entra no BowTie) ou "não" (fica fora).
    ac = wb.create_sheet("AMEACAS_CONSEQUENCIAS", 3)
    cabecalho(ac, ["CENARIO", "AMEAÇA", "ENTRA NO BOWTIE?", "CONSEQUÊNCIA", "ENTRA NO BOWTIE?"], [12, 50, 16, 40, 16])
    r = 2
    for cen, amea, cons in itens_ameacas_consequencias(apr_candidates, hazop_candidates, links, hazop_todos, catalogo):
        for i in range(max(len(amea), len(cons), 1)):
            ac[f"A{r}"] = cen; ac[f"A{r}"].fill = amarelo; ac[f"A{r}"].number_format = "@"
            if i < len(amea): ac[f"B{r}"], ac[f"C{r}"] = amea[i]
            if i < len(cons): ac[f"D{r}"], ac[f"E{r}"] = cons[i]
            for col in "ABCDE":
                ac[f"{col}{r}"].font = normal; ac[f"{col}{r}"].alignment = topo
            r += 1
    dv_sn = DataValidation(type="list", formula1='"sim,não"', allow_blank=True)
    ac.add_data_validation(dv_sn); dv_sn.add(f"C2:C{max(2, r - 1)}"); dv_sn.add(f"E2:E{max(2, r - 1)}")
    ac.auto_filter.ref = f"A1:E{max(2, r - 1)}"
    for ws in wb:
        ws.sheet_state = "visible" if ws.title in ("RELACOES", "EVENTOS_TOPO", "AMEACAS_CONSEQUENCIAS") else "hidden"
        ws.sheet_view.tabSelected = ws.title == "RELACOES"
        ws.freeze_panes = None
    wb.active = wb.sheetnames.index("RELACOES")
    buf = BytesIO(); wb.save(buf); return buf.getvalue()


def _celula_cenario(valor):
    if isinstance(valor, float):
        valor = repr(valor)
    return normalizar_cenario(valor)


class PlanilhaDeOutroEstudo(ValueError):
    """A planilha de relações não corresponde à APR/HAZOP enviada."""


def _conferir_origem(wb, apr_ids, hazop_ids, apr_candidates):
    """Bloqueia planilha de relações montada para outra APR/HAZOP.

    Compara os cenários da aba CENARIOS (e, quando houver, o perigo de cada cenário APR)
    com os cenários IV/V lidos nos PDFs. Sem essa trava, uma planilha de outra unidade
    seria aplicada em silêncio: nenhuma relação casaria e a matriz sairia sem vínculos,
    ou cenários de mesmo número seriam agrupados no evento topo errado.
    """
    if "CENARIOS" not in wb.sheetnames:
        return
    ws = wb["CENARIOS"]
    ids_a, ids_h, perigos = set(), set(), {}
    for linha in ws.iter_rows(min_row=2, values_only=True):
        if linha and linha[0]:
            a = _celula_cenario(linha[0]); ids_a.add(a)
            if len(linha) > 3 and linha[3]:
                perigos[a] = str(linha[3])
        if linha and len(linha) > 6 and linha[6]:
            ids_h.add(_celula_cenario(linha[6]))
    if not ids_a and not ids_h:
        return
    comuns = (ids_a & apr_ids) | (ids_h & hazop_ids)
    total = len(ids_a | ids_h)
    perigo_pdf = {c["ID"]: c.get("Perigo", "") for c in (apr_candidates or [])}
    diferentes = [a for a in ids_a & apr_ids if a in perigos and a in perigo_pdf and not _parecido(perigos[a], perigo_pdf[a], 0.8)]
    projeto = ""
    if "INSTRUCOES" in wb.sheetnames:
        projeto = str(wb["INSTRUCOES"]["B2"].value or "").strip()
    origem = f" (planilha do projeto {projeto})" if projeto else ""
    if not comuns or len(comuns) <= 0.5 * total:
        raise PlanilhaDeOutroEstudo(
            f"A planilha de relações{origem} não corresponde à APR/HAZOP enviada: só {len(comuns)} de {total} cenários dela existem entre os "
            f"cenários lidos nos PDFs. Baixe a planilha de relações deste estudo pelo botão acima ou confira se os PDFs são da unidade certa.")
    if diferentes and len(diferentes) >= max(1, 0.3 * len(ids_a & apr_ids)):
        raise PlanilhaDeOutroEstudo(
            f"A planilha de relações{origem} tem cenários com o mesmo número, mas com perigo diferente do PDF da APR "
            f"({', '.join(sorted(diferentes)[:6])}). Ela parece ser de outra unidade ou de outra revisão da APR.")


def ler_planilha_relacoes(data, apr_ids, hazop_ids, apr_candidates=None):
    """Lê a planilha de relações (abas RELACOES e EVENTOS_TOPO).

    Também aceita a matriz no formato da equipe e planilhas com colunas APR/HAZOP.
    Devolve (links, grupos ou None, avisos). Levanta PlanilhaDeOutroEstudo quando a
    planilha foi montada para outra APR/HAZOP.
    """
    apr_ids, hazop_ids = set(apr_ids), set(hazop_ids)
    wb = load_workbook(BytesIO(data), data_only=True)
    if "RELACOES" not in wb.sheetnames:
        links, avisos = ler_correlacoes(data, apr_ids, hazop_ids)
        if not any(links.values()):
            raise PlanilhaDeOutroEstudo("Nenhuma relação da planilha casou com os cenários lidos nos PDFs; confira se a planilha é deste estudo.")
        return links, None, avisos
    _conferir_origem(wb, apr_ids, hazop_ids, apr_candidates)
    links, avisos, fora = {h: [] for h in hazop_ids}, [], []
    ws = wb["RELACOES"]
    cab = [re.sub(r"[^A-Z]", "", _key(v)) for v in next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
    ih, ia = cab.index("CENARIOHAZOP"), cab.index("CENARIOAPR")
    for n, linha in enumerate(ws.iter_rows(min_row=2, values_only=True), 2):
        h = _celula_cenario(linha[ih] if ih < len(linha) else None)
        a = _celula_cenario(linha[ia] if ia < len(linha) else None)
        if not h and not a:
            continue
        if not h:
            continue
        if h not in hazop_ids:
            fora.append(f"{h} (linha {n})"); continue
        if not a:
            continue
        if a not in apr_ids:
            fora.append(f"{a} (linha {n})"); continue
        if a not in links[h]:
            links[h].append(a)
    if fora:
        avisos.append("Cenários que não existem nos PDFs (APR IV/V e HAZOP) foram ignorados: " + ", ".join(fora[:15]) + (" ..." if len(fora) > 15 else ""))
    grupos = None
    if "EVENTOS_TOPO" in wb.sheetnames:
        ws = wb["EVENTOS_TOPO"]; grupos = {}
        linhas = ws.iter_rows(values_only=True)
        cab = [re.sub(r"[^A-Z]", "", _key(v)) for v in next(linhas, ())]
        ic = next((i for i, c in enumerate(cab) if c in ("CENARIO", "CENARIOAPR")), 0)
        inum = next((i for i, c in enumerate(cab) if c.startswith("EVENTOTOPO")), 2)
        itx = next((i for i, c in enumerate(cab) if c.startswith("TEXTODOEVENTOTOPO")), None)
        for n, linha in enumerate(linhas, 2):
            if not linha or len(linha) <= max(ic, inum) or not linha[ic]:
                continue
            cid = _celula_cenario(linha[ic])
            if cid not in apr_ids and cid not in hazop_ids:
                continue
            num = linha[inum]
            if num is None or str(num).strip() == "":
                if cid in apr_ids:
                    avisos.append(f"EVENTOS_TOPO, linha {n}: {cid} sem número de evento topo; usada a sugestão do site.")
                continue
            try:
                grupos[cid] = int(float(num))
                texto = str(linha[itx] or "").strip() if itx is not None and itx < len(linha) else ""
                if texto and grupos[cid] > 0:
                    grupos.setdefault(f"#TOPO{grupos[cid]}", texto)
            except ValueError:
                avisos.append(f"EVENTOS_TOPO, linha {n}: número '{num}' inválido para {cid}.")
    return {h: v for h, v in links.items()}, grupos, avisos


def ler_ameacas_consequencias(data, apr_ids, hazop_ids):
    """Lê a aba AMEACAS_CONSEQUENCIAS da planilha de relações.

    Devolve ({cenário: {"A": [ameaças com "não"], "C": [consequências com "não"],
    "+A": [ameaças com "sim"], "+C": [consequências com "sim"]}}, avisos).
    "não" retira o item; "sim" (ou célula em branco) faz o item entrar no BowTie, mesmo que a
    lista de elementos não o tenha. Sem a aba, devolve ({}, []).
    """
    ids = set(apr_ids) | set(hazop_ids)
    wb = load_workbook(BytesIO(data), data_only=True)
    if "AMEACAS_CONSEQUENCIAS" not in wb.sheetnames:
        return {}, []
    ws = wb["AMEACAS_CONSEQUENCIAS"]
    linhas = ws.iter_rows(values_only=True)
    cab = [re.sub(r"[^A-Z]", "", _key(v)) for v in next(linhas, ())]
    ic = next((i for i, c in enumerate(cab) if c.startswith("CENARIO")), 0)
    pares = [(i, i + 1) for i, c in enumerate(cab[:-1]) if c in ("AMEACA", "CONSEQUENCIA") and cab[i + 1].startswith("ENTRA")]
    excluir, avisos, vazios, invalidos = {}, [], 0, []
    for n, linha in enumerate(linhas, 2):
        if not linha or len(linha) <= ic: continue
        cen = _celula_cenario(linha[ic])
        if cen not in ids: continue
        for it, ie in pares:
            texto = str(linha[it] or "").strip() if it < len(linha) else ""
            if not texto: continue
            marca = re.sub(r"[^A-Z]", "", _key(linha[ie] if ie < len(linha) else ""))
            pref = "A" if cab[it] == "AMEACA" else "C"
            item = excluir.setdefault(cen, {"A": [], "C": [], "+A": [], "+C": []})
            if marca == "NAO":
                item[pref].append(texto)
                continue
            if marca == "":
                vazios += 1
            elif marca != "SIM":
                invalidos.append(f"linha {n} ({linha[ie]})")
            item["+" + pref].append(texto)
    if vazios:
        avisos.append(f"AMEACAS_CONSEQUENCIAS: {vazios} item(ns) sem 'sim' ou 'não'; considerados como 'sim' (entram no BowTie).")
    if invalidos:
        avisos.append("AMEACAS_CONSEQUENCIAS: valores diferentes de 'sim' ou 'não' considerados como 'sim': " + ", ".join(invalidos[:10]) + ".")
    return excluir, avisos


def cenarios_da_planilha(data, apr_ids, hazop_ids):
    """Cenários que ficaram na planilha de relações corrigida (os demais ficam sem BowTie e fora da matriz).

    APR: listada na aba EVENTOS_TOPO ou na coluna CENARIO_APR da aba RELACOES.
    HAZOP: listado na aba EVENTOS_TOPO ou ligado a uma APR na aba RELACOES.
    Devolve (apr, hazop) ou None quando a planilha não tem a aba EVENTOS_TOPO (matriz da equipe
    ou planilha só de colunas APR/HAZOP), caso em que todos os cenários IV/V continuam.
    """
    apr_ids, hazop_ids = set(apr_ids), set(hazop_ids)
    wb = load_workbook(BytesIO(data), data_only=True)
    if "EVENTOS_TOPO" not in wb.sheetnames or "RELACOES" not in wb.sheetnames:
        return None
    apr, hazop = set(), set()
    ws = wb["EVENTOS_TOPO"]
    linhas = ws.iter_rows(values_only=True)
    cab = [re.sub(r"[^A-Z]", "", _key(v)) for v in next(linhas, ())]
    ic = next((i for i, c in enumerate(cab) if c in ("CENARIO", "CENARIOAPR")), 0)
    for linha in linhas:
        cid = _celula_cenario(linha[ic]) if linha and len(linha) > ic else ""
        if cid in apr_ids: apr.add(cid)
        elif cid in hazop_ids: hazop.add(cid)
    ws = wb["RELACOES"]
    linhas = ws.iter_rows(values_only=True)
    cab = [re.sub(r"[^A-Z]", "", _key(v)) for v in next(linhas, ())]
    ia, ih = cab.index("CENARIOAPR"), cab.index("CENARIOHAZOP")
    for linha in linhas:
        a = _celula_cenario(linha[ia]) if len(linha) > ia else ""
        h = _celula_cenario(linha[ih]) if len(linha) > ih else ""
        if a in apr_ids:
            apr.add(a)
            if h in hazop_ids: hazop.add(h)
    return apr, hazop


def _sheet_cell(ws, coord, value):
    if isinstance(ws[coord], MergedCell):return
    ws[coord] = _cell(value)


COR_BARREIRA = PatternFill("solid", fgColor=Color(theme=9))
COR_TEXTO = PatternFill("solid", fgColor="E2EFD9")
SEM_COR = PatternFill(fill_type=None)


def ler_sap(data, project=""):
    """Lê a lista SAP da unidade e devolve {TAG: (DESCRIPTION, FLOC)}.

    Aceita três formatos:
    Lista de Locais SAP do TERM (aba Export: Usina, Centro, Local, Descrição do Local), filtrada
    pela usina do projeto, com a TAG na primeira palavra da descrição;
    exportação do SAP (colunas "Loc.instalação" e "Descrição"), em que a TAG é a primeira
    palavra da descrição (ex.: "PSV-90001 SAIDA FILTRO SCRUBBER /SO"), como a "locais SAP VLA";
    planilha usada no PROCV da equipe (aba com o código da unidade; cabeçalho TAG, FLOC e
    DESCRIPTION, ou sem cabeçalho com A = TAG, B = FLOC, C = DESCRIPTION).
    """
    wb = load_workbook(BytesIO(data), read_only=True, data_only=True)
    alvo = codigo_projeto(project)
    ws = next((s for s in wb.worksheets if _key(s.title).replace(" ", "-") == alvo), wb.worksheets[0])
    linhas = list(ws.iter_rows(values_only=True))
    wb.close()
    sap = {}
    for pos, linha in enumerate(linhas[:10]):
        cab = [re.sub(r"[^A-Z]", "", _key(v)) for v in (linha or ())]
        if "TAG" not in cab and "LOCAL" in cab and any(c.startswith("DESCRICAODOLOCAL") for c in cab):
            # Lista de Locais SAP do TERM (aba Export): Usina, Centro, Local, Descrição do Local.
            ifl = cab.index("LOCAL"); ide = next(i for i, c in enumerate(cab) if c.startswith("DESCRICAODOLOCAL"))
            ius = cab.index("USINA") if "USINA" in cab else None
            dados = [l for l in linhas[pos + 1:] if l and len(l) > max(ifl, ide) and l[ifl] and l[ide]]
            if ius is not None and any(_key(l[ius]).replace(" ", "-") == alvo for l in dados if len(l) > ius):
                dados = [l for l in dados if len(l) > ius and _key(l[ius]).replace(" ", "-") == alvo]
            for l in dados:
                desc = str(l[ide]).strip(); tag = _tag(desc.split(" ")[0])
                if re.search(r"\d", tag):
                    sap.setdefault(tag, (desc, str(l[ifl]).strip()))
            return sap
        if "TAG" not in cab and any(c.startswith("LOCINSTAL") for c in cab) and "DESCRICAO" in cab:
            ifl = next(i for i, c in enumerate(cab) if c.startswith("LOCINSTAL")); ide = cab.index("DESCRICAO")
            for l in linhas[pos + 1:]:
                if not l or len(l) <= max(ifl, ide) or not l[ifl] or not l[ide]:
                    continue
                desc = str(l[ide]).strip(); tag = _tag(desc.split(" ")[0])
                if re.search(r"\d", tag):
                    sap.setdefault(tag, (desc, str(l[ifl]).strip()))
            return sap
    it, ifl, ide, inicio = 0, 1, 2, 0
    for pos, linha in enumerate(linhas[:10]):
        cab = [_key(v) for v in (linha or ())]
        if "TAG" in cab and any("FLOC" in c or "LOCAL" in c for c in cab):
            it = cab.index("TAG")
            ifl = next(i for i, c in enumerate(cab) if "FLOC" in c or "LOCAL" in c)
            ide = next((i for i, c in enumerate(cab) if c.startswith("DESCRI")), 2)
            inicio = pos + 1
            break
    for linha in linhas[inicio:]:
        if not linha or len(linha) <= max(it, ifl, ide) or not linha[it]:
            continue
        sap.setdefault(_tag(linha[it]), (str(linha[ide] or "").strip(), str(linha[ifl] or "").strip()))
    return sap


def _tag(valor):
    return re.sub(r"\s+", "", _key(valor))


def _e_procedimento_ou_linha(e):
    """Procedimento (PE-, SM) ou linha/tubulação (DESCRIPTION 'LINHA' ou 'TUBULAÇÃO', ou TAG de linha
    como 12"-GNT-90001-GBD2): não precisa estar no SAP nem ter FLOC."""
    tag = _key(e.get("TAG"))
    return (_key(e.get("DESCRIPTION")) in ("LINHA", "TUBULACAO") or re.match(r"(PE-|SM\s*-?\d)", tag) is not None
            or re.match(r'^\d[\d /]*"\s*-', str(e.get("TAG") or "").strip()) is not None)


def _no_sap(e, sap, flocs_sap=None):
    """Elemento que pode entrar no BowTie quando a lista SAP foi enviada: TAG encontrada no SAP,
    FLOC da lista presente no SAP, procedimento (PE-, SM) ou item sem TAG."""
    tag = str(e.get("TAG") or "").strip()
    if not tag or sap is None:
        return True
    if _e_procedimento_ou_linha(e):
        return True
    if sap.get(_tag(tag)):
        return True
    return bool(flocs_sap and e.get("FLOC") and _key(e["FLOC"]) in flocs_sap)


def _celula_bt(ws, coord, valor, fill=None):
    if isinstance(ws[coord], MergedCell):
        return
    ws[coord] = _cell(valor) if isinstance(valor, str) else valor
    if fill is not None:
        ws[coord].fill = fill


def _texto_caso(aprs, linked_hazop, relatorio_apr, relatorio_hazop):
    def doc(rel):
        rel = str(rel or "").strip()
        if not rel or _key(rel) in ("A DEFINIR", "NAO IDENTIFICADO"):
            return ""
        rev = _revisao(rel)
        base = re.sub(r"\.?\s*REV\.?\s*[A-Z0-9]+\s*$", "", rel, flags=re.I).strip()
        return f" - {base}, REVISÃO. {rev}" if rev else f" - {rel}"
    linhas = []
    if aprs:
        linhas.append("CENÁRIOS " + ", ".join(a["ID"].lstrip("N") for a in aprs) + " - APR" + doc(relatorio_apr))
    if linked_hazop:
        linhas.append("CENÁRIOS " + ", ".join(h["ID"].lstrip("N") for h in linked_hazop) + " - HAZOP" + doc(relatorio_hazop))
    return linhas


def _evento_topo(aprs):
    """Evento topo do BowTie a partir dos perigos da APR do grupo.

    Perigos com o mesmo texto-base e trechos diferentes entre colchetes ou parênteses
    viram um só: "GRANDE VAZAMENTO DE GÁS (LINHA DE 12", LINHA DE 8")". Perigos com
    textos-base diferentes são unidos por " / ".
    """
    perigos = list(dict.fromkeys(re.sub(r"\s+", " ", str(a.get("Perigo") or "")).strip() for a in aprs if a.get("Perigo")))
    if len(perigos) <= 1:
        return perigos[0] if perigos else ""
    grupos = {}
    for p in perigos:
        m = re.match(r"^(.*?)\s*[\[(]([^\])]*)[\])]\s*$", p)
        base, trecho = (m.group(1).strip(), m.group(2).strip()) if m else (p, "")
        grupos.setdefault(_key(base), [base, []])
        if trecho:
            grupos[_key(base)][1].append(trecho)
    partes = [f"{base} ({', '.join(dict.fromkeys(tr))})" if tr else base for base, tr in grupos.values()]
    return " / ".join(partes)


def build_bowtie(aprs, linked_hazop, elements, project, issue_list, catalogo=None, nome="", numero=1,
                 sap=None, relatorio_apr="", relatorio_hazop="", topo_texto="", excluir=None):
    """Um XLSM por evento topo, no modelo atual da equipe (BT, B1 a B10 e BT - Todos).

    excluir: {cenário: {"A": [textos], "C": [textos]}} com as ameaças e consequências marcadas
    com "não" na aba AMEACAS_CONSEQUENCIAS da planilha de relações."""
    wb = load_workbook(TEMPLATE, keep_vba=True)
    bt = wb["BT"]
    ref = nome or (aprs[0]["ID"] if aprs else linked_hazop[0]["ID"])
    # Com a lista SAP enviada, equipamento ou instrumento cuja TAG não está no SAP não entra no BowTie.
    # Ficam: procedimentos (PE-, SM), itens sem TAG (dique, proteção, plano de resposta) e TAG cujo FLOC está no SAP.
    if sap is not None:
        flocs_sap = {_key(v[1]) for v in sap.values() if v and len(v) > 1 and v[1]}
        fora_sap = [e for e in elements if not _no_sap(e, sap, flocs_sap)]
        if fora_sap:
            elements = [e for e in elements if _no_sap(e, sap, flocs_sap)]
            tags_fora = list(dict.fromkeys(f"{e['TAG']} ({e['BARREIRA']})" for e in fora_sap))
            issue_list.append(f"{ref}: {len(tags_fora)} elemento(s) não entraram no BowTie porque a TAG não está na lista SAP: "
                              + ", ".join(tags_fora[:25]) + (" ..." if len(tags_fora) > 25 else "") + ".")
    sites = {_key(e["SITE CODE"]) for e in elements if e.get("SITE CODE")}
    ids = {_key(e["ID"]) for e in elements if e.get("ID")}
    if len(sites) > 1: issue_list.append(f"{ref}: a lista traz SITE CODE diferentes ({', '.join(sorted(sites))}); usado {codigo_projeto(project)}.")
    if len(ids) > 1: issue_list.append(f"{ref}: a lista traz IDs diferentes ({', '.join(sorted(ids))}); usado {int(numero)} em W4.")
    site = next(iter(sites)) if len(sites) == 1 else codigo_projeto(project)
    bowtie_id = float(numero)
    if len(ids) == 1:
        try:
            if float(next(iter(ids)).replace(",", ".")) != bowtie_id:
                issue_list.append(f"{ref}: a coluna ID da lista traz {next(iter(ids))}, mas este é o BowTie {int(numero)}; usado {int(numero)} em W4 (confira o nº do evento topo na planilha de relações).")
        except ValueError:
            issue_list.append(f"{ref}: ID '{next(iter(ids))}' da lista não é número; usado {int(numero)} em W4.")
    source = aprs[0] if aprs else linked_hazop[0]
    sistema = str(source.get("Sistema") or "").strip()
    titulo = f"NÓ {source['Nó']} - {sistema}" if source.get("Nó") is not None else sistema
    caso = [f"CASO: SISTEMA {'APR' if aprs else 'HAZOP'} - {titulo}"] + _texto_caso(aprs, linked_hazop, relatorio_apr, relatorio_hazop)
    _celula_bt(bt, "C1", "\n".join(caso))
    bt.row_dimensions[1].height = max(45.75, 15 * len(caso))
    _celula_bt(bt, "C3", titulo)
    top = (topo_texto or "").strip() or _evento_topo(aprs)
    if not top:
        top = str(linked_hazop[0].get("Desvio") or "").strip() if linked_hazop else ""
        issue_list.append(f"{ref}: BowTie sem cenário da APR e sem texto de evento topo na planilha de relações; usado o desvio do HAZOP. Conferir aba BT, célula I6.")

    ameacas_cat, consequencias_cat, mapa, origem, descartados = _montar_codigos(aprs, linked_hazop, catalogo or {}, top if aprs else "", excluir)
    for d in descartados:
        issue_list.append(f"{ref}: {d}.")
    if ameacas_cat or consequencias_cat:
        ameacas, consequencias = ameacas_cat, consequencias_cat
        elements = [_remapear_elemento(e, mapa) for e in elements]
        retirados = {k[1:] for k in mapa if k[0] == "#EXCL"}
        if excluir:
            sobra, ajustados = [], 0
            for e in elements:
                fonte_e = _fonte_tc(e)
                if e.get("_FORA") and not e.get("TC_LIST") and all((*fonte_e, c) in retirados for c in e["_FORA"]):
                    issue_list.append(f"{ref}: {e['TAG']} ({e['BARREIRA']}, linha {e['LINHA']} da lista) saiu do BowTie: só protegia {', '.join(e['_FORA'])}, retirado(s) na aba AMEACAS_CONSEQUENCIAS.")
                    continue
                if e.get("_FORA") and all((*fonte_e, c) in retirados for c in e["_FORA"]):
                    ajustados += 1
                sobra.append(e)
            elements = sobra
            if ajustados:
                issue_list.append(f"{ref}: {ajustados} elemento(s) perderam no TC_LIST os códigos das ameaças e consequências marcadas com \"não\" e continuam no BowTie pelos demais códigos.")
        for e in elements:
            fonte_e = _fonte_tc(e)
            if e.get("_FORA") and all((*fonte_e, c) in retirados for c in e["_FORA"]):
                continue
            if e.get("_FORA"):
                issue_list.append(f"{ref}: {e['TAG']} ({e['BARREIRA']}, linha {e['LINHA']} da lista) citava {', '.join(e['_FORA'])} do {fonte_e[0]} {str(fonte_e[1] or '').lstrip('N')}, item que não entra no BowTie; o código foi retirado do TC_LIST.")
    else:
        origem = {}
        textos_a = []
        for h in linked_hazop:
            textos_a += [(t, "HAZOP") for t in _causas(h.get("Causa")) if not (aprs and _parecido(t.lstrip("- "), top))
                         and not _excluido(excluir, h["ID"], "A", t.lstrip("- "))]
        for a in aprs:
            textos_a += [(t, "APR") for t in _causas(a.get("Causas")) if not _excluido(excluir, a["ID"], "A", t)]
        vistos, ameacas = set(), []
        for t, f in textos_a:
            t = t.lstrip("- ").strip()
            if _key(t) in vistos: continue
            vistos.add(_key(t)); cod = f"A{len(ameacas) + 1}"; ameacas.append((cod, t)); origem[cod] = f
        vistos, consequencias = set(), []
        # BowTie só de HAZOP: as consequências vêm da coluna Consequência do HAZOP.
        fontes_c = [(a["ID"], a.get("Possíveis efeitos")) for a in aprs] if aprs else [(h["ID"], h.get("Consequência")) for h in linked_hazop]
        for cen_c, texto_c in fontes_c:
            for t in _causas(texto_c):
                t = t.lstrip("- ").strip()
                if _key(t) in vistos or _excluido(excluir, cen_c, "C", t): continue
                vistos.add(_key(t)); consequencias.append((f"C{len(consequencias) + 1}", t))
        if catalogo:
            faltam = ", ".join(sorted({a["ID"] for a in aprs} | {h["ID"] for h in linked_hazop}))
            issue_list.append(f"{ref}: a aba TC_CENARIOS da lista não tem os cenários {faltam}; ameaças e consequências foram copiadas da APR/HAZOP e os elementos sem código correspondente não pintam a aba BT.")
        else:
            issue_list.append(f"{ref}: a lista não tem a aba TC_CENARIOS; ameaças e consequências foram copiadas da APR/HAZOP e os elementos sem código correspondente não pintam a aba BT.")
    # Itens marcados com "sim" na aba AMEACAS_CONSEQUENCIAS que o BowTie ainda não tem (a lista
    # de elementos não os trazia): entram com código novo, sem barreira, e ficam nas pendências.
    if excluir:
        ids_apr = {a["ID"] for a in aprs}
        cens_a = [a["ID"] for a in aprs] + [h["ID"] for h in linked_hazop]
        cens_c = [a["ID"] for a in aprs] if aprs else [h["ID"] for h in linked_hazop]
        for pref, cens, lista in (("A", cens_a, ameacas), ("C", cens_c, consequencias)):
            for cen in cens:
                for t in excluir.get(cen, {}).get("+" + pref, []):
                    if any(_parecido(t, d) for _, d in lista):
                        continue
                    if pref == "A" and aprs and cen not in ids_apr and top and _parecido(t, top):
                        continue
                    cod = f"{pref}{len(lista) + 1}"
                    lista.append((cod, t)); origem[cod] = "APR" if cen in ids_apr else "HAZOP"
                    issue_list.append(f"{ref}: {'ameaça' if pref == 'A' else 'consequência'} {cod} \"{t}\" ({cen}) entrou pela aba AMEACAS_CONSEQUENCIAS e não tem elemento na lista de elementos; associar as barreiras.")
    if not ameacas: issue_list.append(f"{ref}: sem ameaças; preencher a aba BT a partir da célula C6.")
    if not consequencias: issue_list.append(f"{ref}: sem consequências; preencher a aba BT a partir da célula O6.")

    if not aprs and consequencias:
        issue_list.append(f"{ref}: BowTie só de HAZOP; as consequências vieram do HAZOP. Conferir aba BT a partir da célula O6.")
    for grupo, col in ((ameacas, "C"), (consequencias, "O")):
        for i, (cod, desc) in enumerate(grupo):
            if aprs and _parecido(desc, top):
                issue_list.append(f"{ref}: aba BT, célula {col}{6 + i}: {cod} tem o mesmo texto do evento topo (I6); conferir na APR.")
            for j in range(i):
                if _repetido(desc, grupo[j][1]):
                    issue_list.append(f"{ref}: aba BT, células {col}{6 + j} e {col}{6 + i}: {grupo[j][0]} e {cod} parecem dizer a mesma coisa; conferir e juntar na lista.")
    linhas_esq = max(1, len(ameacas), len(consequencias))
    linhas_dir = len(ameacas) + len(consequencias)
    ultima = 5 + max(linhas_esq, linhas_dir)
    for r in range(7, ultima + 1):
        for c in range(1, 37):
            bt.cell(r, c)._style = copy(bt.cell(6, c)._style)
        bt.row_dimensions[r].height = bt.row_dimensions[6].height
    for r in range(6, ultima + 1):
        for c in (3, 15):
            bt.cell(r, c).fill = SEM_COR
        if r > 5 + linhas_esq:
            for c in range(1, 18):
                bt.cell(r, c).style = "Normal"
    linha_a = {cod: 6 + i for i, (cod, _) in enumerate(ameacas)}
    linha_c = {cod: 6 + i for i, (cod, _) in enumerate(consequencias)}
    for cod, desc in ameacas:
        _celula_bt(bt, f"B{linha_a[cod]}", cod); _celula_bt(bt, f"C{linha_a[cod]}", desc, COR_TEXTO)
    for cod, desc in consequencias:
        _celula_bt(bt, f"O{linha_c[cod]}", desc, COR_TEXTO); _celula_bt(bt, f"P{linha_c[cod]}", cod)
    _celula_bt(bt, "I6", top)
    if 5 + linhas_esq > 6:
        bt.merge_cells(start_row=6, start_column=9, end_row=5 + linhas_esq, end_column=9)

    # Bloco V:AJ (HAZARD, TOP EVENT, THREAT e CONSEQUENCE), como no BowTie da equipe.
    for r in (4, 5):
        _celula_bt(bt, f"V{r}", site); bt[f"W{r}"] = bowtie_id
    _celula_bt(bt, "Z4", sistema); _celula_bt(bt, "Z5", top)
    dir_a, dir_c = {}, {}
    for i, (cod, desc) in enumerate(ameacas + consequencias):
        r = 6 + i
        _celula_bt(bt, f"V{r}", site); bt[f"W{r}"] = bowtie_id
        _celula_bt(bt, f"X{r}", "THREAT:" if cod.startswith("A") else "CONSEQUENCE:")
        _celula_bt(bt, f"Y{r}", cod); _celula_bt(bt, f"Z{r}", desc)
        (dir_a if cod.startswith("A") else dir_c)[cod] = r

    # Pintura das barreiras a partir do TC_LIST de cada elemento.
    col_esq = {f"B{i}": 3 + i for i in range(1, 6)}
    col_esq.update({f"B{i}": 4 + i for i in range(6, 11)})
    col_dir = {f"B{i}": 26 + i for i in range(1, 11)}
    pintadas = set()
    # O mesmo TAG na mesma barreira (vindo da APR e do HAZOP vinculado) vira uma linha só,
    # com a união dos códigos do TC_LIST.
    unicos = {}
    for e in elements:
        chave = (e["BARREIRA"], _tag(e["TAG"]), _key(e.get("FLOC", "")), "" if e["TAG"] else _key(e.get("DESCRIPTION", "")))
        if chave not in unicos:
            unicos[chave] = dict(e)
            continue
        base = unicos[chave]
        codigos = [c for c in re.split(r"[\s,;]+", _key(base.get("TC_LIST", "")) + "," + _key(e.get("TC_LIST", ""))) if c]
        base["TC_LIST"] = ", ".join(sorted(dict.fromkeys(codigos), key=lambda c: (c[0], int(c[1:]) if c[1:].isdigit() else 0)))
        for campo in ("DESCRIPTION", "FLOC", "SYSTEM", "INSTRUMENT", "ALARM", "OBSERVACOES", "REFERENCIAS"):
            if not base.get(campo) and e.get(campo):
                base[campo] = e[campo]
    elements = list(unicos.values())
    # BowTie só de HAZOP sem nenhuma barreira mitigadora (B6 a B10) aplicada às consequências:
    # entra o SM1 (plano de resposta à emergência) na B9, com todas as consequências no TC_LIST.
    cods_c = [cod for cod, _ in consequencias]
    tem_mitigadora = any(int(e["BARREIRA"][1:]) >= 6 and set(re.split(r"[\s,;]+", _key(e.get("TC_LIST", "")))) & set(cods_c)
                         for e in elements if str(e.get("BARREIRA", "")).upper() in {f"B{i}" for i in range(6, 11)})
    if not aprs and cods_c and not tem_mitigadora:
        sm1 = {campo: "" for campo in COLUMNS}
        sm1.update({"BARREIRA": "B9", "TAG": "SM1", "DESCRIPTION": SM1_DESCRICAO, "TC_LIST": ", ".join(cods_c), "LINHA": "-",
                    "CENARIO_HAZOP": linked_hazop[0]["ID"] if linked_hazop else ""})
        elements.append(sm1)
        issue_list.append(f"{ref}: BowTie só de HAZOP sem barreira mitigadora na lista; incluído SM1 ({SM1_DESCRICAO}) na aba B9 com {', '.join(cods_c)} no TC_LIST. FLOC em branco (procedimento).")
    por_barreira = defaultdict(list)
    for e in elements:
        por_barreira[e["BARREIRA"]].append(e)
    for nome_b, itens in por_barreira.items():
        prevencao = int(nome_b[1:]) <= 5
        for pos, e in enumerate(itens, 2):
            codigos = [c for c in re.split(r"[\s,;]+", _key(e.get("TC_LIST", ""))) if c]
            if not codigos:
                issue_list.append(f"{ref}: aba {nome_b}, célula J{pos}: {e['TAG']} sem TC_LIST; não pinta a aba BT.")
            for cod in codigos:
                if prevencao and cod in linha_a:
                    bt.cell(linha_a[cod], col_esq[nome_b]).fill = COR_BARREIRA
                    bt.cell(dir_a[cod], col_dir[nome_b]).fill = COR_BARREIRA
                    pintadas.add((nome_b, cod))
                    if nome_b == "B1" and origem.get(cod) == "HAZOP":
                        issue_list.append(f"{ref}: aba B1, célula J{pos}: {e['TAG']} aplicado à ameaça {cod}, que veio do HAZOP; pelo Guia, B1 não entra em ameaça de origem HAZOP.")
                    if nome_b == "B1" and "SOBREPRESS" in _key(dict(ameacas).get(cod, "")).replace(" ", ""):
                        issue_list.append(f"{ref}: aba B1, célula J{pos}: {e['TAG']} aplicado à ameaça {cod} (sobrepressão); pelo Guia, B1 não entra em ameaça de sobrepressão.")
                elif not prevencao and cod in linha_c:
                    bt.cell(linha_c[cod], col_esq[nome_b]).fill = COR_BARREIRA
                    bt.cell(dir_c[cod], col_dir[nome_b]).fill = COR_BARREIRA
                    pintadas.add((nome_b, cod))
                    if nome_b == "B7" and "EXPLOSAO" in _key(dict(consequencias).get(cod, "")):
                        issue_list.append(f"{ref}: aba B7, célula J{pos}: {e['TAG']} aplicado à consequência {cod} (explosão); pelo contrato, explosão recebe só B6, B8, B9 ou B10.")
                else:
                    lado = "ameaças (A)" if prevencao else "consequências (C)"
                    issue_list.append(f"{ref}: aba {nome_b}, célula J{pos}: {e['TAG']} cita {cod}, mas {nome_b} só atua em {lado} existentes na aba BT.")

    # Abas B1 a B10. No modelo, a B3 não tem a linha 2 formatada (sem borda, cor e alinhamento);
    # nesse caso a linha de dados segue o formato da linha 2 da B2.
    total = 0
    ref_estilo = wb["B2"]
    estilo_ref = {c: copy(ref_estilo.cell(2, c)._style) for c in range(1, 13)}
    altura_ref = ref_estilo.row_dimensions[2].height
    for nome_b in (f"B{i}" for i in range(1, 11)):
        ws = wb[nome_b]
        itens = por_barreira.get(nome_b, [])
        sem_formato = ws.cell(2, 5).border is None or ws.cell(2, 5).border.left is None or ws.cell(2, 5).border.left.style is None
        for pos, e in enumerate(itens, 2):
            if sem_formato:
                for c in range(1, 13):
                    ws.cell(pos, c)._style = copy(estilo_ref[c])
                ws.row_dimensions[pos].height = altura_ref
            elif pos > 2:
                for c in range(1, 13):
                    ws.cell(pos, c)._style = copy(ws.cell(2, c)._style)
            descr, floc = e.get("DESCRIPTION", ""), e.get("FLOC", "")
            sem_sap = _e_procedimento_ou_linha(e)
            if sap is not None:
                achado = sap.get(_tag(e["TAG"])) if e["TAG"] else None
                if achado:
                    if floc and achado[1] and _key(floc) != _key(achado[1]):
                        issue_list.append(f"{ref}: aba {nome_b}, célula I{pos}: FLOC de {e['TAG']} na lista ({floc}) diferente do SAP ({achado[1]}); usado o do SAP.")
                    descr = achado[0] or descr; floc = achado[1] or floc
                elif not floc and not sem_sap:
                    issue_list.append(f"{ref}: aba {nome_b}, células F{pos} e I{pos}: TAG {e['TAG']} não encontrada na lista SAP e sem FLOC na lista.")
            if not floc and not sem_sap and sap is None:
                issue_list.append(f"{ref}: aba {nome_b}, célula I{pos}: FLOC de {e['TAG']} em branco.")
            if not descr:
                issue_list.append(f"{ref}: aba {nome_b}, célula F{pos}: DESCRIPTION de {e['TAG']} em branco.")
            ws.cell(pos, 1).value = "=BT!$V$4"; ws.cell(pos, 2).value = "=BT!$W$4"
            valores = {3: nome_b, 4: e.get("SYSTEM", ""), 5: e["TAG"], 6: descr, 7: e.get("INSTRUMENT", ""), 8: e.get("ALARM", ""),
                       9: floc, 10: e.get("TC_LIST", ""), 11: e.get("OBSERVACOES", ""), 12: e.get("REFERENCIAS", "")}
            for c, v in valores.items():
                ws.cell(pos, c).value = _cell(v) if v else None
        ws.auto_filter.ref = f"A1:J{max(2, len(itens) + 1)}"
        ws.freeze_panes = None
        ws.sheet_state = "visible" if itens else "hidden"
        total += len(itens)

    # BT - Todos: consolida os elementos de todas as abas por fórmula.
    todos = wb["BT - Todos"]
    for r in range(2, total + 2):
        if r > 12:
            for c in range(5, 19):
                todos.cell(r, c)._style = copy(todos.cell(2, c)._style)
        todos.cell(r, 5).value = f"=ROW(A{r - 1})"
        todos.cell(r, 6).value = f"=VLOOKUP(E{r},B:C,2,1)"
        todos.cell(r, 7).value = f"=COUNTIFS($F$2:F{r},F{r})"
        for k, c in enumerate(range(8, 19)):
            todos.cell(r, c).value = f'=OFFSET(INDIRECT(F{r}&"!A1"),G{r},{k})'
    todos.sheet_state = "hidden"
    for ws in wb.worksheets:
        ws.freeze_panes = None
        ws.legacy_drawing = None  # sem comentários no modelo; referência a VML órfão impede o Excel de abrir
    wb.active = 0
    wb.calculation.fullCalcOnLoad = True
    buf = BytesIO(); wb.save(buf)
    rot_a = [f"{c} - {d}" for c, d in ameacas]; rot_c = [f"{c} - {d}" for c, d in consequencias]
    return buf.getvalue(), rot_a, rot_c, elements



def planilha_carga(bowtie_bytes):
    """Planilha de carga de um BowTie gerado: abas DEF e DATA, no formato das planilhas de carga da equipe.

    DEF repete o bloco V:Z da aba BT (HAZARD, TOP EVENT, THREAT, CONSEQUENCE) com AREA CODE = NO AREA.
    DATA tem uma linha por elemento das abas B1 a B10 (TAG, DESCRIPTION, FLOC e TC_LIST como estão no BowTie).
    Tudo é lido do próprio BowTie, para a carga ficar igual a ele.
    """
    from openpyxl.styles import Border, Side
    wb_bt = load_workbook(BytesIO(bowtie_bytes), keep_vba=True)
    bt = wb_bt["BT"]
    linha_cab = next((r for r in range(1, 30) if str(bt.cell(r, 22).value or "").strip().upper() == "SITE_CODE"), 3)
    def_linhas = []
    for r in range(linha_cab + 1, bt.max_row + 1):
        site, ident, tipo, cod, descr = (bt.cell(r, c).value for c in range(22, 27))
        if not tipo:
            if def_linhas:
                break
            continue
        def_linhas.append((site, ident, tipo, cod, descr))
    site_bt = def_linhas[0][0] if def_linhas else ""
    id_bt = def_linhas[0][1] if def_linhas else None
    try:
        id_bt = int(float(id_bt))
    except (TypeError, ValueError):
        pass
    data_linhas = []
    for nome_b in (f"B{i}" for i in range(1, 11)):
        if nome_b not in wb_bt.sheetnames:
            continue
        ws = wb_bt[nome_b]
        cab = {str(c.value or "").strip().upper(): c.column for c in ws[1]}
        col = lambda nome, padrao: cab.get(nome, padrao)
        for r in range(2, ws.max_row + 1):
            tag, descr, floc, tc = (ws.cell(r, col(n, p)).value for n, p in (("TAG", 5), ("DESCRIPTION", 6), ("FLOC", 9), ("TC_LIST", 10)))
            if not any(v not in (None, "") for v in (tag, descr, floc)):
                continue
            data_linhas.append((site_bt, id_bt, nome_b, tag, descr, floc, tc))

    wb = Workbook()
    fino = Side(style="thin")
    borda = Border(left=fino, right=fino, top=fino, bottom=fino)
    fonte = Font(name="Calibri", size=11)
    centro = Alignment(horizontal="center", vertical="center")
    def montar(ws, cabecalho, linhas, larguras, col_id):
        ws.append(cabecalho)
        for linha in linhas:
            ws.append(list(linha))
        for row in ws.iter_rows(min_row=1, max_row=len(linhas) + 1, max_col=len(cabecalho)):
            for c in row:
                c.font, c.border, c.alignment = fonte, borda, centro
        for r in range(2, len(linhas) + 2):
            ws.cell(r, col_id).number_format = "0"
        for letra, largura in larguras.items():
            ws.column_dimensions[letra].width = largura
        ws.freeze_panes = None
    ws_def = wb.active
    ws_def.title = "DEF"
    montar(ws_def, ["SITE_CODE", "AREA CODE", "ID", "TYPE", "CODE", "DESCR"],
           [(site, "NO AREA", id_bt, tipo, cod, descr) for site, _, tipo, cod, descr in def_linhas],
           {"A": 12, "B": 12, "C": 6, "D": 15, "E": 8, "F": 120}, 3)
    ws_data = wb.create_sheet("DATA")
    montar(ws_data, ["SITE_CODE", "AREA CODE", "ID", "BARRIER_DESC", "TAG", "DESCRIPTION", "FLOC", "TC_LIST"],
           [(site, "NO AREA", ident, barreira, tag, descr, floc, tc) for site, ident, barreira, tag, descr, floc, tc in data_linhas],
           {"A": 12, "B": 12, "C": 6, "D": 15, "E": 30, "F": 66, "G": 32, "H": 22}, 3)
    out = BytesIO()
    wb.save(out)
    return out.getvalue(), len(def_linhas), len(data_linhas)

def verificar_pacote(dados):
    """Confere se todo relacionamento interno do arquivo aponta para uma parte existente."""
    import posixpath
    z = ZipFile(BytesIO(dados)); nomes = set(z.namelist()); faltando = []
    for n in nomes:
        if not n.endswith(".rels"):
            continue
        base = posixpath.dirname(posixpath.dirname(n))
        for m in re.finditer(r'Target="([^"]+)"([^>]*)', z.read(n).decode("utf-8", "ignore")):
            if "External" in m.group(2):
                continue
            alvo = m.group(1)
            caminho = alvo.lstrip("/") if alvo.startswith("/") else posixpath.normpath(posixpath.join(base, alvo))
            if caminho not in nomes:
                faltando.append(f"{n} -> {alvo}")
    return faltando


def _pdf_text(value,style):
    from xml.sax.saxutils import escape
    return Paragraph(escape(str(value or "")).replace("\n","<br/>"),style)


def build_pdf(project, source, top, threats, consequences, elements, issues):
    buf=BytesIO();doc=SimpleDocTemplate(buf,pagesize=landscape(A3),leftMargin=32,rightMargin=32,topMargin=30,bottomMargin=30)
    normal=getSampleStyleSheet()["BodyText"];normal.fontSize=8;normal.leading=10
    heading=getSampleStyleSheet()["Heading2"]
    story=[Paragraph(_cell(project)+" | "+_cell(source.get("ID")),heading),Paragraph("RASCUNHO - CONFERÊNCIA TÉCNICA NECESSÁRIA",normal),Paragraph("EVENTO TOPO: "+_cell(top or "PENDENTE DE VALIDAÇÃO"),normal),Spacer(1,10)]
    grid=[["AMEAÇAS","EVENTO TOPO","CONSEQUÊNCIAS"]]
    for i in range(max(len(threats),len(consequences),1)):
        grid.append([_pdf_text(threats[i] if i<len(threats) else "",normal),_pdf_text(top if i==0 else "",normal),_pdf_text(consequences[i] if i<len(consequences) else "",normal)])
    table=Table(grid,colWidths=[320,320,320],repeatRows=1,hAlign="LEFT")
    table.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#18335C")),("TEXTCOLOR",(0,0),(-1,0),colors.white),("GRID",(0,0),(-1,-1),.35,colors.grey),("VALIGN",(0,0),(-1,-1),"TOP")]))
    story += [table,Spacer(1,15),Paragraph("ELEMENTOS DAS BARREIRAS",heading)]
    for barrier in (f"B{i}" for i in range(1,11)):
        rows=[e for e in elements if e["BARREIRA"]==barrier]
        if not rows:continue
        story.append(Paragraph(barrier,heading))
        entries=[["SITE CODE","ID","TAG","DESCRIPTION","FLOC","AMEAÇA / CONSEQUÊNCIA"]]
        for e in rows:entries.append([_pdf_text(e.get(k,""),normal) for k in ("SITE CODE","ID","TAG","DESCRIPTION","FLOC","AMEACA_OU_CONSEQUENCIA")])
        t=Table(entries,colWidths=[100,95,120,255,155,235],repeatRows=1,hAlign="LEFT")
        t.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#18335C")),("TEXTCOLOR",(0,0),(-1,0),colors.white),("GRID",(0,0),(-1,-1),.35,colors.grey),("VALIGN",(0,0),(-1,-1),"TOP")]))
        story.append(t)
    if issues:
        story.append(Paragraph("PENDÊNCIAS DE VALIDAÇÃO",heading))
        for issue in issues:story.append(_pdf_text(issue,normal))
    doc.build(story);return buf.getvalue()


def _sem_bowtie(nome, threats, effects, cenarios):
    falta = " nem ".join(x for x, v in (("ameaças", threats), ("consequências", effects)) if not v)
    return (f"{nome}: não gerado, porque ficou sem {falta} (cenário(s) {', '.join(cenarios)}). "
            "O cenário também fica fora da matriz, como os marcados com 0.")


def ligar_pelo_evento(apr_candidates, hazop_candidates, links, grupos):
    """HAZOP sem vínculo na aba RELACOES, mas com o mesmo nº de evento topo de uma APR na aba
    EVENTOS_TOPO, entra no BowTie dessa APR: fica ligado a todas as APR desse evento.
    Devolve (links, avisos); não altera o dicionário recebido."""
    links = {k: list(v or []) for k, v in (links or {}).items()}
    eventos = _eventos(apr_candidates, grupos or {})
    avisos = []
    for h in hazop_candidates:
        hid = h["ID"]
        if links.get(hid) or hid not in (grupos or {}):
            continue
        try:
            num = int(grupos[hid] or 0)
        except (TypeError, ValueError):
            continue
        if num > 0 and num in eventos:
            links[hid] = [a["ID"] for a in eventos[num]]
            avisos.append(f"HAZOP {hid}: sem vínculo na aba RELACOES; entrou no BowTie #{num:02d} pelo nº da aba EVENTOS_TOPO "
                          f"e ficou ligado às APR desse evento ({', '.join(links[hid])}).")
    return links, avisos


def assemble(apr_candidates,hazop_candidates,links,elements,project,catalogo=None,grupos=None,relatorio_apr="",relatorio_hazop="",sap=None,excluir=None):
    """Gera um BowTie por evento topo e a matriz APR x HAZOP no formato da equipe."""
    grupos=grupos or agrupar_eventos_topo(apr_candidates)
    links,avisos_evento=ligar_pelo_evento(apr_candidates,hazop_candidates,links,grupos)
    excluir={k:v for k,v in (excluir or {}).items() if not str(k).startswith("#")}
    excluir["#USADOS"]=set()
    apr_ids={c["ID"] for c in apr_candidates};hazop_ids={c["ID"] for c in hazop_candidates}
    erro_lista,_=conferir_cenarios_lista(elements,apr_ids,hazop_ids)
    if erro_lista: raise ValueError(erro_lista)
    issues=["Os vínculos APR–HAZOP e a efetividade dos elementos nas barreiras precisam de validação técnica conforme Anexo 1D e Guia Bow Tie."]+avisos_evento;valid=[]
    for e in elements:
        ai=e.get("CENARIO_APR","").strip();hi=e.get("CENARIO_HAZOP","").strip()
        if (ai and ai not in apr_ids) or (hi and hi not in hazop_ids):
            issues.append(f"Linha {e['LINHA']}: cenário inexistente entre os lidos nos PDFs: {ai} {hi}.")
            continue
        if ai and hi and ai not in links.get(hi,[]):
            issues.append(f"Linha {e['LINHA']}: APR e HAZOP indicados não estão correlacionados na matriz.")
            continue
        valid.append(e)
    rows=matrix_rows(apr_candidates,hazop_candidates,links)
    eventos=_eventos(apr_candidates,grupos)
    fora=[e for e in valid if e.get("CENARIO_APR") and int(grupos.get(e["CENARIO_APR"]) or 0)<=0 and e["CENARIO_APR"] in grupos]
    if fora:
        issues.append(f"{len(fora)} elemento(s) da lista são de cenários APR marcados sem BowTie e não entraram: {', '.join(sorted({e['CENARIO_APR'] for e in fora}))}.")
    out=BytesIO()
    sem_ac=set(); textos_bt={}; bt_de={}
    with ZipFile(out,"w",ZIP_DEFLATED) as archive:
        for n,aprs in eventos.items():
            ids={a["ID"] for a in aprs}
            linked=[h for h in hazop_candidates if ids.intersection(links.get(h["ID"],[]))]
            hids={h["ID"] for h in linked}
            chosen=[e for e in valid if e.get("CENARIO_APR") in ids or (not e.get("CENARIO_APR") and e.get("CENARIO_HAZOP") in hids)]
            nome=nome_evento_topo(n,project)
            local=[]
            if not chosen:local.append(f"{nome}: nenhum elemento da lista foi atribuído a este BowTie; as abas B1 a B10 ficaram vazias.")
            excel, threats, effects, chosen=build_bowtie(aprs,linked,chosen,project,local,catalogo,nome,n,sap,relatorio_apr,relatorio_hazop,grupos.get(f"#TOPO{n}",""),excluir)
            if not threats or not effects:
                issues.append(_sem_bowtie(nome,threats,effects,sorted(ids)))
                sem_ac.update(ids); continue
            for c in ids|hids: textos_bt.setdefault(c,[]).extend(threats+effects); bt_de[c]=nome
            arquivo=nome.replace("Evento Topo","Evento topo")
            faltando=verificar_pacote(excel)
            if faltando: raise ValueError(f"{arquivo}: arquivo Excel com parte interna ausente ({faltando[0]}).")
            archive.writestr(f"BowTies/{arquivo}.xlsm",excel)
            carga, n_def, n_data = planilha_carga(excel)
            archive.writestr(f"Planilhas de carga/Planilha de carga - {arquivo}.xlsx", carga)
            if not n_data:
                local.append(f"{nome}: planilha de carga sem elementos na aba DATA (BowTie sem barreiras).")
            issues.extend(local)
        num_apr={a["ID"]:n for n,aprs_n in eventos.items() for a in aprs_n}
        for h in hazop_candidates:
            ligadas=links.get(h["ID"]) or []
            if not ligadas or h["ID"] not in grupos or grupos[h["ID"]] in (None,""):
                continue
            destino=sorted({num_apr[a] for a in ligadas if a in num_apr})
            if int(grupos[h["ID"]] or 0) not in destino:
                nomes=", ".join(nome_evento_topo(n,project) for n in destino) or "nenhum BowTie (APR sem BowTie)"
                issues.append(f"HAZOP {h['ID']}: está ligado à APR {', '.join(ligadas)} e segue {nomes}; o nº {int(grupos[h['ID']] or 0)} informado na aba EVENTOS_TOPO foi ignorado.")
        proximo=max(list(eventos)+[int(v) for k,v in grupos.items() if k in hazop_ids and v and not links.get(k)],default=0)
        so_hazop={}
        for h in hazop_candidates:
            if links.get(h["ID"]):continue
            if h["ID"] in grupos:
                num=int(grupos[h["ID"]] or 0)
                if num<=0:
                    issues.append(f"HAZOP {h['ID']}: marcado como sem BowTie (EVENTO_TOPO_N = 0).")
                    continue
            else:
                proximo+=1; num=proximo
                issues.append(f"HAZOP {h['ID']}: sem vínculo com a APR e sem nº de evento topo; gerado o BowTie #{num:02d} só de HAZOP para conferência.")
            so_hazop.setdefault(num,[]).append(h)
        for num,grupo_h in sorted(so_hazop.items()):
            nome=nome_evento_topo(num,project)
            hids={h["ID"] for h in grupo_h}
            chosen=[e for e in valid if e.get("CENARIO_HAZOP") in hids and not e.get("CENARIO_APR")]
            local=[]
            if not chosen:local.append(f"{nome}: nenhum elemento da lista foi atribuído a este BowTie.")
            excel, threats, effects, chosen=build_bowtie([],grupo_h,chosen,project,local,catalogo,nome,num,sap,relatorio_apr,relatorio_hazop,grupos.get(f"#TOPO{num}",""),excluir)
            if not threats or not effects:
                issues.append(_sem_bowtie(nome,threats,effects,sorted(hids)))
                sem_ac.update(hids); continue
            for c in hids: textos_bt.setdefault(c,[]).extend(threats+effects); bt_de[c]=nome
            arquivo=nome.replace("Evento Topo","Evento topo")
            faltando=verificar_pacote(excel)
            if faltando: raise ValueError(f"{arquivo}: arquivo Excel com parte interna ausente ({faltando[0]}).")
            archive.writestr(f"BowTies/{arquivo}.xlsm",excel)
            carga, n_def, n_data = planilha_carga(excel)
            archive.writestr(f"Planilhas de carga/Planilha de carga - {arquivo}.xlsx", carga)
            if not n_data:
                local.append(f"{nome}: planilha de carga sem elementos na aba DATA (BowTie sem barreiras).")
            issues.extend(local)
        for a in apr_candidates:
            if a["ID"] in grupos and int(grupos[a["ID"]] or 0)<=0:
                issues.append(f"APR {a['ID']}: marcado como sem BowTie (EVENTO_TOPO_N = 0).")
        conflitos={}
        for cen,itens in excluir.items():
            if cen.startswith("#") or (cen not in apr_ids and cen not in hazop_ids): continue
            for prefixo in ("A","C"):
                for t in itens.get(prefixo,[]):
                    if (cen,prefixo,t) in excluir["#USADOS"]: continue
                    # Item marcado com "não" que já não está no BowTie: nada a fazer. Só avisa quando
                    # há no BowTie um texto parecido.
                    parecidos=[x.split(" - ",1)[-1] for x in textos_bt.get(cen,[]) if x.startswith(prefixo) and _parecido(t,x.split(" - ",1)[-1],0.6)]
                    if not parecidos: continue
                    # Cenários juntados no mesmo BowTie com marcações diferentes: o "sim" de um deles prevalece.
                    sim=[c for c,v in excluir.items() if not c.startswith("#") and c!=cen and bt_de.get(c)==bt_de.get(cen)
                         and any(_parecido(t,y) for y in v.get("+"+prefixo,[]))]
                    if sim:
                        conflitos.setdefault((bt_de[cen],prefixo,parecidos[0]),[set(),set()]); conflitos[(bt_de[cen],prefixo,parecidos[0])][0].add(cen); conflitos[(bt_de[cen],prefixo,parecidos[0])][1].update(sim)
                        continue
                    issues.append(f"{cen}: {'ameaça' if prefixo=='A' else 'consequência'} \"{t}\" marcada com \"não\" na aba AMEACAS_CONSEQUENCIAS não saiu do BowTie, que tem o texto parecido \"{parecidos[0]}\"; conferir se é o mesmo item.")
        for (nome_bt,prefixo,t),(nao,sim) in sorted(conflitos.items()):
            sim-=nao
            issues.append(f"{nome_bt}: {'ameaça' if prefixo=='A' else 'consequência'} \"{t}\" está com \"sim\" em {', '.join(sorted(sim))} e \"não\" em {', '.join(sorted(nao))} na aba AMEACAS_CONSEQUENCIAS; como os cenários formam um só BowTie, ela entrou. Para tirar, marque \"não\" em todos.")
        grupos_matriz={**grupos,**{k:0 for k in sem_ac}}
        archive.writestr(f"MATRIZ_BT_{codigo_projeto(project)}.xlsx",excel_matriz_bt(apr_candidates,hazop_candidates,links,grupos_matriz,project,relatorio_apr,relatorio_hazop))
        archive.writestr("Pendencias_BowTies.xlsx",export_pendencias(issues))
    return out.getvalue(),issues,rows
