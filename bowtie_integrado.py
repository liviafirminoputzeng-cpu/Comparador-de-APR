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
from openpyxl.styles import Alignment, Font, PatternFill
from reportlab.lib import colors
from reportlab.lib.pagesizes import A3, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle

from hazop import severidade_iv_v
from bowtie_excel import _itens


TEMPLATE = Path(__file__).resolve().parent / "assets" / "modelo_bowtie_integrado.xlsm"
COLUMNS = ("CENARIO_APR", "CENARIO_HAZOP", "BARREIRA", "SITE CODE", "ID", "TAG", "DESCRIPTION", "FLOC", "TC_LIST", "AMEACA_OU_CONSEQUENCIA")
ALIASES = {
    "CENARIO APR": "CENARIO_APR", "CENARIO HAZOP": "CENARIO_HAZOP",
    "SITE_CODE": "SITE CODE", "BARRIER": "BARREIRA", "BARRIER_DESC": "BARREIRA",
    "DESCRICAO": "DESCRIPTION", "AMEACA OU CONSEQUENCIA": "AMEACA_OU_CONSEQUENCIA",
}


def _key(value):
    ascii_text = unicodedata.normalize("NFKD", str(value or "")).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", ascii_text.upper().strip())


def _cell(value):
    value = str(value or "").strip()
    return ("'" + value) if value.startswith("=") else value.upper()


def _lines(value):
    return [part.strip() for part in _itens(value) if part.strip()]


def empty_elements_template():
    wb = Workbook()
    ws = wb.active
    ws.title = "ELEMENTOS"
    ws.append(COLUMNS)
    ws.append(("N1.1.10", "", "B1", "", "", "", "", "", "", "A1"))
    # The demonstration row is removed; it documents only column layout here.
    ws.delete_rows(2)
    ws.freeze_panes = "D2"
    ws.auto_filter.ref = "A1:J1"
    for c in ws[1]:
        c.fill = PatternFill("solid", fgColor="18335C")
        c.font = Font(color="FFFFFF", bold=True)
    for column in "ABCDEFGHIJ":
        ws.column_dimensions[column].width = 27
    buf = BytesIO(); wb.save(buf); return buf.getvalue()


def parse_elements(data):
    if len(data) > 15 * 1024 * 1024:
        raise ValueError("A lista de elementos excede 15 MB.")
    wb = load_workbook(BytesIO(data), read_only=True, data_only=True)
    ws = wb.active
    headers = [ALIASES.get(_key(c.value), _key(c.value)) for c in ws[1]]
    required = set(COLUMNS[:8])
    missing = required.difference(headers)
    if missing:
        raise ValueError("Faltam colunas obrigatórias na lista: " + ", ".join(sorted(missing)))
    rows, issues = [], []
    for index, line in enumerate(ws.iter_rows(min_row=2, values_only=True), 2):
        if not any(v is not None and str(v).strip() for v in line):
            continue
        item = {key: str(line[headers.index(key)] or "").strip() if headers.index(key) < len(line) else "" for key in COLUMNS if key in headers}
        item["LINHA"] = index
        barrier = _key(item.get("BARREIRA", "")).replace(" ", "")
        if not re.fullmatch(r"B(?:10|[1-9])", barrier):
            issues.append(f"Linha {index}: barreira deve ser B1 a B10.")
            continue
        item["BARREIRA"] = barrier
        if not item.get("CENARIO_APR") and not item.get("CENARIO_HAZOP"):
            issues.append(f"Linha {index}: indique CENARIO_APR ou CENARIO_HAZOP.")
            continue
        if not item.get("SITE CODE") or not item.get("ID") or not item.get("TAG") or not item.get("DESCRIPTION") or not item.get("FLOC"):
            issues.append(f"Linha {index}: faltam SITE CODE, ID, TAG, DESCRIPTION ou FLOC.")
            continue
        rows.append(item)
    wb.close()
    return rows, issues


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
    ws.freeze_panes = "L2"; ws.auto_filter.ref = f"A1:W{max(2,ws.max_row)}"
    for c in ws[1]:c.fill=PatternFill("solid",fgColor="18335C");c.font=Font(color="FFFFFF",bold=True)
    for c in ws["W"][1:]:c.fill=PatternFill("solid",fgColor="FFF0B3")
    for column in ws.columns:ws.column_dimensions[column[0].column_letter].width=55 if column[0].column in (4,6,7,8,9,15,17,18,19,20) else 23
    review = wb.create_sheet("Pendências");review.append(["PENDÊNCIA"])
    for issue in issues:review.append([issue])
    review.column_dimensions["A"].width=100
    buf=BytesIO();wb.save(buf);return buf.getvalue()


def _sheet_cell(ws, coord, value):
    if isinstance(ws[coord], MergedCell):return
    ws[coord] = _cell(value)


def _write_barriers(ws, entries):
    for index,item in enumerate(entries,2):
        source = ws.cell(2,1)
        if index > 2:
            for col in range(1,13):
                ws.cell(index,col)._style=copy(ws.cell(2,col)._style)
        fields = {1:"=BT!$V$5",2:"=BT!$W$5",3:item["BARREIRA"],5:item["TAG"],6:item["DESCRIPTION"],9:item["FLOC"],10:item.get("TC_LIST", ""),11:item.get("AMEACA_OU_CONSEQUENCIA", "")}
        for col,value in fields.items():
            ws.cell(index,col).value = value if col in (1,2) else _cell(value)
    ws.freeze_panes="E2";ws.auto_filter.ref=f"A1:L{max(2,len(entries)+1)}"
    ws.print_area=f"A1:L{max(2,len(entries)+1)}"


def build_bowtie(apr, linked_hazop, elements, project, issue_list):
    """One isolated XLSM from the cleaned, macro-preserving structure."""
    wb=load_workbook(TEMPLATE,keep_vba=True)
    bt=wb["BT"]
    ids={_key(e["ID"]) for e in elements};sites={_key(e["SITE CODE"]) for e in elements}
    if len(ids)>1:issue_list.append(f"{apr.get('ID') if apr else linked_hazop[0]['ID']}: IDs divergentes nos elementos; confira a lista.")
    if len(sites)>1:issue_list.append(f"{apr.get('ID') if apr else linked_hazop[0]['ID']}: SITE CODE divergente; confira a lista.")
    bowtie_id=next(iter(ids)) if len(ids)==1 else ""
    site=next(iter(sites)) if len(sites)==1 else ""
    source=apr or linked_hazop[0]
    title=f"NÓ {source['Nó']} - {source.get('Sistema','')}" if source.get('Nó') is not None else f"SISTEMA - {source.get('Sistema','')}"
    _sheet_cell(bt,"C1",f"CASO: {project} - {title}")
    _sheet_cell(bt,"C2","RASCUNHO - CONFERIR CORRELAÇÕES, AMEAÇAS, CONSEQUÊNCIAS E EFETIVIDADE DAS BARREIRAS")
    _sheet_cell(bt,"C3",title)
    _sheet_cell(bt,"V5",site)
    _sheet_cell(bt,"W5",bowtie_id)
    top=(apr or {}).get("Perigo", "")
    if not top:issue_list.append(f"{source['ID']}: evento topo não comprovado pela APR; preencher após validação.")
    _sheet_cell(bt,"I6",top)
    _sheet_cell(bt,"Z6",top)
    threats=[]
    for h in linked_hazop:
        threats.extend(_lines(h.get("Causa")))
    if apr:
        threats.extend(_lines(apr.get("Causas")))
    threats=list(dict.fromkeys(threats))
    consequences=list(dict.fromkeys(_lines((apr or {}).get("Possíveis efeitos"))))
    if not threats:issue_list.append(f"{source['ID']}: sem ameaças extraídas; conferir HAZOP/APR.")
    if not consequences:issue_list.append(f"{source['ID']}: sem consequências APR; conferir antes de aprovar.")
    last=max(9,5+len(threats),5+len(consequences))
    for index in range(10,last+1):
        for column in range(1,37):
            bt.cell(index,column)._style=copy(bt.cell(9,column)._style)
    for index,desc in enumerate(threats,6):
        _sheet_cell(bt,f"B{index}",f"A{index-5}");_sheet_cell(bt,f"C{index}",desc)
    for index,desc in enumerate(consequences,6):
        _sheet_cell(bt,f"O{index}",desc);_sheet_cell(bt,f"P{index}",f"C{index-5}")
    for name in (f"B{i}" for i in range(1,11)):
        _write_barriers(wb[name],[e for e in elements if e["BARREIRA"]==name])
    for e in elements:
        if not e.get("AMEACA_OU_CONSEQUENCIA"):
            issue_list.append(f"Linha {e['LINHA']}: indique para qual ameaça ou consequência o elemento {e['TAG']} atua.")
    # No sample SAP records, DEF/DATA payloads, or BT - Todos data are shipped.
    wb.calculation.fullCalcOnLoad=True
    buf=BytesIO();wb.save(buf);return buf.getvalue(),threats,consequences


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


def assemble(apr_candidates,hazop_candidates,links,elements,project):
    apr_ids={c["ID"] for c in apr_candidates};hazop_ids={c["ID"] for c in hazop_candidates}
    issues=["Os vínculos APR–HAZOP e a efetividade dos elementos nas barreiras precisam de validação técnica conforme Anexo 1D e Guia Bow Tie."];valid=[]
    for e in elements:
        ai=e.get("CENARIO_APR","").strip();hi=e.get("CENARIO_HAZOP","").strip()
        if (ai and ai not in apr_ids) or (hi and hi not in hazop_ids):
            issues.append(f"Linha {e['LINHA']}: cenário inexistente entre os IV/V: {ai} {hi}.")
            continue
        if ai and hi and ai not in links.get(hi,[]):
            issues.append(f"Linha {e['LINHA']}: APR e HAZOP indicados não estão correlacionados na matriz.")
            continue
        valid.append(e)
    rows=matrix_rows(apr_candidates,hazop_candidates,links)
    out=BytesIO()
    with ZipFile(out,"w",ZIP_DEFLATED) as archive:
        for a in apr_candidates:
            linked=[h for h in hazop_candidates if a["ID"] in links.get(h["ID"],[])]
            chosen=[e for e in valid if e.get("CENARIO_APR")==a["ID"] or (e.get("CENARIO_HAZOP") in [h["ID"] for h in linked] and not e.get("CENARIO_APR"))]
            local=[]
            excel, threats, effects=build_bowtie(a,linked,chosen,project,local)
            key=re.sub(r"[^\w.-]+","_",a["ID"])
            archive.writestr(f"BowTies/{key}.xlsm",excel)
            archive.writestr(f"BowTies/{key}.pdf",build_pdf(project,a,a.get("Perigo"),threats,effects,chosen,local))
            issues.extend(local)
        for h in hazop_candidates:
            if links.get(h["ID"]):continue
            chosen=[e for e in valid if e.get("CENARIO_HAZOP")==h["ID"] and not e.get("CENARIO_APR")]
            local=[]
            excel, threats, effects=build_bowtie(None,[h],chosen,project,local)
            key="HAZOP_"+re.sub(r"[^\w.-]+","_",h["ID"])
            archive.writestr(f"BowTies/{key}.xlsm",excel)
            archive.writestr(f"BowTies/{key}.pdf",build_pdf(project,h,"",threats,effects,chosen,local))
            issues.extend(local)
        archive.writestr("Matriz_APR_HAZOP.xlsx",export_matrix(rows,issues))
    return out.getvalue(),issues,rows
