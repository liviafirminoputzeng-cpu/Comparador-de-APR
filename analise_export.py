"""Duas exportações independentes: HAZOP IV/V e matriz APR sem correlação."""

from copy import copy
from io import BytesIO
from pathlib import Path
import re

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from hazop import severidade_iv_v


CAMPOS_HAZOP = [
    "ID", "Nó", "Sistema", "Descrição do nó", "Fluxogramas", "Cenário",
    "Desvio", "Causa", "Consequência", "Detecção e salvaguardas", "R", "F",
    "Sev S", "Sev P", "Sev M", "Sev I", "Risco S", "Risco P", "Risco M",
    "Risco I", "Observações / Recomendações", "Página PDF", "Relatório",
]


def _ordenar(cenarios):
    return sorted(cenarios, key=lambda c: (
        0 if c.get("Nó") is not None else 1,
        tuple(int(n) for n in re.findall(r"\d+", str(c.get("Nó") or ""))),
        str(c.get("Sistema") or "").casefold(),
        int(c.get("Cenário") or 0),
    ))


def excel_hazop(cenarios):
    selecionados = _ordenar(c for c in cenarios if severidade_iv_v(c))
    livro = Workbook()
    folha = livro.active
    folha.title = "HAZOP IV e V"
    folha.append(CAMPOS_HAZOP)
    cabecalho = PatternFill("solid", fgColor="18335C")
    fonte_cabecalho = Font(color="FFFFFF", bold=True)
    verde = PatternFill("solid", fgColor="EAF4ED")
    amarelo = PatternFill("solid", fgColor="FFF0B3")
    for celula in folha[1]:
        celula.fill = cabecalho
        celula.font = fonte_cabecalho
        celula.alignment = Alignment(wrap_text=True, vertical="center")
    for indice, cenario in enumerate(selecionados, start=2):
        for col, campo in enumerate(CAMPOS_HAZOP, start=1):
            valor = cenario.get(campo, "")
            if isinstance(valor, str) and valor.startswith("="):
                valor = "'" + valor  # Texto do PDF, nunca fórmula do Excel.
            celula = folha.cell(indice, col, valor)
            celula.alignment = Alignment(wrap_text=True, vertical="top")
            if indice % 2 == 0:
                celula.fill = verde
            if campo.startswith("Sev ") and re.search(r"\b(?:IV|V)\b", str(valor).upper()):
                celula.fill = amarelo
        folha.row_dimensions[indice].height = 55
    for col, campo in enumerate(CAMPOS_HAZOP, start=1):
        folha.column_dimensions[get_column_letter(col)].width = (
            60 if campo in {"Descrição do nó", "Fluxogramas", "Causa", "Consequência", "Detecção e salvaguardas", "Observações / Recomendações"}
            else 35 if campo in {"Sistema", "Desvio", "Relatório"}
            else 16
        )
    folha.row_dimensions[1].height = 35
    folha.freeze_panes = "G2"
    folha.auto_filter.ref = f"A1:W{max(2, folha.max_row)}"
    memoria = BytesIO()
    livro.save(memoria)
    return memoria.getvalue(), len(selecionados)


def _copiar_estilo(origem, destino):
    destino._style = copy(origem._style)
    destino.alignment = copy(origem.alignment)
    destino.protection = copy(origem.protection)


def excel_matriz_apr(cenarios_apr, relatorio, modelo):
    """Preenche o bloco APR de um modelo limpo; A:H permanece sem cenários HAZOP."""
    livro = load_workbook(BytesIO(modelo) if isinstance(modelo, bytes) else Path(modelo))
    candidatos = [c for c in cenarios_apr if severidade_iv_v(c)]
    candidatos = _ordenar(candidatos)
    abas = [s for s in livro if any("Sistema na APR" in str(s.cell(1, i).value or "") for i in range(1, 12))]
    if len(abas) != 1:
        raise ValueError("O modelo deve ter uma única aba com 'Sistema na APR' na linha 1.")
    folha = abas[0]
    folha.title = "APR X HAZOP"
    estilo_apr = [copy(folha.cell(r, 9)._style) for r in range(1, 10)]
    for faixa in list(folha.merged_cells.ranges):
        if faixa.min_col >= 9:
            folha.unmerge_cells(str(faixa))
    # Remove os dados de exemplo, inclusive suas colunas extras.
    if folha.max_column >= 9:
        folha.delete_cols(9, folha.max_column - 8)
    if folha.max_row >= 12:
        folha.delete_rows(12, folha.max_row - 11)
    for pos, cenario in enumerate(candidatos, start=9):
        valores = [
            cenario.get("Sistema", ""), cenario.get("Documentos de referência", ""),
            cenario.get("Trecho de análise", ""), cenario.get("Cenário", ""),
            cenario.get("Perigo", ""), cenario.get("Causas", ""),
            cenario.get("Possíveis efeitos", ""),
            cenario.get("Proteções (texto original)", ""),
            "",  # Nº do Evento Topo/BT: não é inferido da severidade.
        ]
        for linha, valor in enumerate(valores, start=1):
            celula = folha.cell(linha, pos)
            celula._style = copy(estilo_apr[linha - 1])
            celula.alignment = Alignment(wrap_text=True, vertical="top")
            if isinstance(valor, str) and valor.startswith("="):
                valor = "'" + valor
            celula.value = valor
        folha.column_dimensions[get_column_letter(pos)].width = 59
    if "Capa" in livro.sheetnames:
        capa = livro["Capa"]
        capa["B2"] = relatorio or "APR atualizada (identificação não extraída)"
        capa["C2"] = None
    if "Documentação" in livro.sheetnames:
        doc = livro["Documentação"]
        for row in doc.iter_rows(min_row=4):
            for celula in row:
                if not isinstance(celula, MergedCell):
                    celula.value = None
    memoria = BytesIO()
    livro.save(memoria)
    return memoria.getvalue(), len(candidatos)
