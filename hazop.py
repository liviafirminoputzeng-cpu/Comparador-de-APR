"""Leitura conservadora dos cenários HAZOP no relatório tabular JasperReports."""

import io
import re

import pdfplumber

from extracao import (
    _ajustar_mapa_spmi, _cabecalho_apr, _juntar, _limpar, _linha_valida, _mapa_cabecalho, _paginas, _valor_linha,
)


def severidade_iv_v(cenario):
    """IV ou V em pelo menos uma das dimensões S, P, M, I."""
    return any(
        re.search(r"\b(?:IV|V)\b", str(cenario.get(campo, "")).upper())
        for campo in ("Sev S", "Sev P", "Sev M", "Sev I")
    )


def _metadados_linha(linha, metadados):
    for celula in linha:
        valor = _limpar(celula)
        # Só "Nó 19 - Sistema ..." (N maiúsculo, separador com espaço ou dois-pontos);
        # "no 1-SB-PT-149, seguido de" é continuação de salvaguarda, não nó.
        no = re.match(r"^N[oOóÓ]\s+(\d+(?:[.,]\d+)*)(?:\s+[-–]\s*|\s*[-–]\s+|\s*:\s*)([^\n]+)", valor)
        if no:
            numero_texto = no.group(1).replace(",", ".")
            numero = int(numero_texto) if numero_texto.isdigit() else numero_texto
            sistema = re.split(r"\bSitua[cç][aã]o\s+do\s+Estudo\s*:", no.group(2), maxsplit=1, flags=re.I)[0].strip()
            if (numero, sistema) != (metadados.get("Nó"), metadados.get("Sistema")):
                metadados["novo_no"] = True
                metadados["Descrição do nó"] = ""
                metadados["Fluxogramas"] = ""
            metadados["Nó"] = numero
            metadados["Sistema"] = sistema
        if re.match(r"^N[oó]:", valor, re.I):
            metadados["Descrição do nó"] = re.sub(r"^N[oó]:\s*", "", valor, flags=re.I)
            if metadados.get("Nó") is None and not metadados.get("Sistema"):
                metadados["Sistema"] = metadados["Descrição do nó"]
        if re.match(r"^Documentos de Refer[eê]ncia:", valor, re.I):
            metadados["Fluxogramas"] = re.sub(
                r"^Documentos de Refer[eê]ncia:\s*", "", valor, flags=re.I
            )
        relatorio = re.search(r"Relat[oó]rio:\s*([^\n]+)", valor, re.I)
        if relatorio:
            metadados["Relatório"] = relatorio.group(1).strip()


def extrair_hazop(arquivo):
    if isinstance(arquivo, bytes):
        arquivo = io.BytesIO(arquivo)
    cenarios = []
    atual = None
    meta = {"Nó": None, "Sistema": "", "Descrição do nó": "", "Fluxogramas": "", "Relatório": ""}
    with pdfplumber.open(arquivo) as pdf:
        for pagina_num, pagina in _paginas(pdf):
            no_pagina, titulo_pagina = _cabecalho_apr(pagina.extract_text() or "")
            if titulo_pagina:
                if (no_pagina, titulo_pagina) != (meta["Nó"], meta["Sistema"]):
                    atual = None
                    meta["Descrição do nó"] = ""
                    meta["Fluxogramas"] = ""
                meta["Nó"], meta["Sistema"] = no_pagina, titulo_pagina
            for tabela in pagina.find_tables():
                mapa = None
                for linha in tabela.extract():
                    _metadados_linha(linha, meta)
                    if meta.pop("novo_no", False):
                        atual = None
                    novo_mapa = _mapa_cabecalho(linha)
                    if novo_mapa:
                        mapa = novo_mapa
                        continue
                    if _ajustar_mapa_spmi(linha, mapa):
                        continue
                    if not _linha_valida(linha, mapa):
                        continue
                    texto = " ".join(_limpar(c).replace("\n", " ") for c in linha if _limpar(c))
                    if any(x in texto.casefold() for x in (
                        "segurança, meio ambiente e saúde", "atividade:", "processo:",
                        "documentos de referência:", "situação do estudo:",
                        "categoria de severidade", "categoria de risco", "data de ",
                    )) or _valor_linha(linha, "perigo", mapa).casefold() == "desvio":
                        continue
                    numero = _valor_linha(linha, "cenario", mapa)
                    if numero.isdigit():
                        identificador = (
                            f"N{meta['Nó']}.{numero}" if meta["Nó"] is not None
                            else f"SEM-NÓ-P{pagina_num}-C{numero}-E{len(cenarios) + 1}"
                        )
                        atual = {
                            "ID": identificador,
                            "Nó": meta["Nó"], "Sistema": meta["Sistema"],
                            "Descrição do nó": meta["Descrição do nó"],
                            "Fluxogramas": meta["Fluxogramas"],
                            "Cenário": int(numero),
                            "Desvio": _valor_linha(linha, "perigo", mapa),
                            "Causa": _valor_linha(linha, "causas", mapa),
                            "Consequência": _valor_linha(linha, "efeitos", mapa),
                            "Detecção e salvaguardas": _valor_linha(linha, "protecao", mapa),
                            "R": _valor_linha(linha, "r", mapa),
                            "F": _valor_linha(linha, "frequencia", mapa),
                            **{f"Sev {k}": _valor_linha(linha, f"sev_{k.lower()}", mapa) for k in "SPMI"},
                            **{f"Risco {k}": _valor_linha(linha, f"risco_{k.lower()}", mapa) for k in "SPMI"},
                            "Observações / Recomendações": _valor_linha(linha, "observacoes", mapa),
                            "Página PDF": pagina_num, "Relatório": meta["Relatório"],
                        }
                        cenarios.append(atual)
                        continue
                    if atual is None or _valor_linha(linha, "r", mapa).upper() in {"S", "C"}:
                        continue
                    for destino, origem in (
                        ("Desvio", "perigo"), ("Causa", "causas"),
                        ("Consequência", "efeitos"),
                        ("Detecção e salvaguardas", "protecao"),
                        ("Observações / Recomendações", "observacoes"),
                    ):
                        atual[destino] = _juntar(atual[destino], _valor_linha(linha, origem, mapa))
        if not cenarios:
            raise ValueError("Não foram identificados cenários nas tabelas do HAZOP.")
        ids = [c["ID"] for c in cenarios]
        repetidos = sorted(x for x in set(ids) if ids.count(x) > 1)
        if repetidos:
            raise ValueError(
                "Cenários HAZOP com IDs repetidos: " + ", ".join(repetidos[:10])
            )
        return {"cenarios": cenarios, "filtrados": [c for c in cenarios if severidade_iv_v(c)],
                "total_paginas": len(pdf.pages), "relatorio": meta["Relatório"]}
