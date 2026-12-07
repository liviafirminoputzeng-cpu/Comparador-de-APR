"""Leitura conservadora dos cenários HAZOP no relatório tabular JasperReports."""

import io
import re

import pdfplumber

from extracao import _juntar, _limpar, _valor_linha


def severidade_iv_v(cenario):
    """IV ou V em pelo menos uma das dimensões S, P, M, I."""
    return any(
        re.search(r"\b(?:IV|V)\b", str(cenario.get(campo, "")).upper())
        for campo in ("Sev S", "Sev P", "Sev M", "Sev I")
    )


def _metadados_linha(linha, metadados):
    for celula in linha:
        valor = _limpar(celula)
        no = re.match(r"^N[oó]\s+(\d+)\s*-\s*([^\n]+)", valor, re.I)
        if no:
            numero = int(no.group(1))
            if numero != metadados.get("Nó"):
                metadados["novo_no"] = True
                metadados["Descrição do nó"] = ""
                metadados["Fluxogramas"] = ""
            metadados["Nó"] = numero
            metadados["Sistema"] = no.group(2).strip()
        if re.match(r"^N[oó]:", valor, re.I):
            metadados["Descrição do nó"] = re.sub(r"^N[oó]:\s*", "", valor, flags=re.I)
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
        for pagina_num, pagina in enumerate(pdf.pages, 1):
            for tabela in pagina.find_tables():
                for linha in tabela.extract():
                    _metadados_linha(linha, meta)
                    if meta.pop("novo_no", False):
                        atual = None
                    if len(linha) not in (17, 18):
                        continue
                    texto = " ".join(_limpar(c).replace("\n", " ") for c in linha if _limpar(c))
                    if any(x in texto.casefold() for x in (
                        "segurança, meio ambiente e saúde", "atividade:", "processo:",
                        "documentos de referência:", "situação do estudo:",
                        "categoria de severidade", "categoria de risco", "data de ",
                    )) or _valor_linha(linha, "perigo").casefold() == "desvio":
                        continue
                    numero = _valor_linha(linha, "cenario")
                    if numero.isdigit():
                        if meta["Nó"] is None:
                            raise ValueError(f"Cenário sem nó identificado na página {pagina_num}.")
                        atual = {
                            "ID": f"N{meta['Nó']}.{numero}",
                            "Nó": meta["Nó"], "Sistema": meta["Sistema"],
                            "Descrição do nó": meta["Descrição do nó"],
                            "Fluxogramas": meta["Fluxogramas"],
                            "Cenário": int(numero),
                            "Desvio": _valor_linha(linha, "perigo"),
                            "Causa": _valor_linha(linha, "causas"),
                            "Consequência": _valor_linha(linha, "efeitos"),
                            "Detecção e salvaguardas": _valor_linha(linha, "protecao"),
                            "R": _valor_linha(linha, "r"),
                            "F": _valor_linha(linha, "frequencia"),
                            **{f"Sev {k}": _valor_linha(linha, f"sev_{k.lower()}") for k in "SPMI"},
                            **{f"Risco {k}": _valor_linha(linha, f"risco_{k.lower()}") for k in "SPMI"},
                            "Observações / Recomendações": _valor_linha(linha, "observacoes"),
                            "Página PDF": pagina_num, "Relatório": meta["Relatório"],
                        }
                        cenarios.append(atual)
                        continue
                    if atual is None or _valor_linha(linha, "r").upper() in {"S", "C"}:
                        continue
                    for destino, origem in (
                        ("Desvio", "perigo"), ("Causa", "causas"),
                        ("Consequência", "efeitos"),
                        ("Detecção e salvaguardas", "protecao"),
                        ("Observações / Recomendações", "observacoes"),
                    ):
                        atual[destino] = _juntar(atual[destino], _valor_linha(linha, origem))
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
