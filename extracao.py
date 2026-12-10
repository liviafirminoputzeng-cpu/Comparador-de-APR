import io
import re
from typing import BinaryIO

import pdfplumber


def _limpar(valor):
    if valor is None:
        return ""
    texto = str(valor).replace("\r", "\n")
    texto = re.sub(r"[ \t]+", " ", texto)
    texto = re.sub(r" *\n *", "\n", texto)
    texto = re.sub(r"\n{3,}", "\n\n", texto)
    return texto.strip()


def _juntar(anterior, novo):
    anterior = _limpar(anterior)
    novo = _limpar(novo)
    if not novo:
        return anterior
    if not anterior:
        return novo
    return f"{anterior}\n{novo}"


def _normalizar_rotulo(valor):
    """Texto de cabeçalho sem acento, espaço ou quebra de linha (ex.: 'Cenár\nio' -> 'CENARIO')."""
    import unicodedata
    texto = unicodedata.normalize("NFKD", str(valor or "")).encode("ascii", "ignore").decode()
    return re.sub(r"[^A-Z]", "", texto.upper())


def _mapa_cabecalho(linha):
    """Reconhece a linha de títulos da planilha e devolve a posição de cada coluna.

    Funciona para qualquer quantidade de colunas que o PDF produza (16, 17, 18...),
    porque a posição é lida pelo nome da coluna e não pela contagem.
    """
    rotulos = [_normalizar_rotulo(c) for c in linha]
    def achar(*opcoes, inicio=False):
        for i, r in enumerate(rotulos):
            if not r:
                continue
            for o in opcoes:
                if (r.startswith(o) if inicio else r == o):
                    return i
        return None
    mapa = {
        "perigo": achar("PERIGO", "DESVIO"),
        "causas": achar("CAUSA", "CAUSAS"),
        "efeitos": achar("POSSIVEISEFEITOS", "CONSEQUENCIA", "CONSEQUENCIAS", "EFEITOS"),
        "protecao": achar("DETECCAO", inicio=True),
        "r": achar("R"),
        "frequencia": achar("F"),
        "observacoes": achar("OBSERVACOES", inicio=True),
        "cenario": achar("CENARIO"),
    }
    if mapa["perigo"] is None or mapa["cenario"] is None or mapa["causas"] is None:
        return None
    sev = achar("CATEGORIADESEVERIDADE")
    risco = achar("CATEGORIADERISCO")
    if sev is not None:
        for k, letra in enumerate("spmi"):
            mapa[f"sev_{letra}"] = sev + k
    if risco is not None:
        for k, letra in enumerate("spmi"):
            mapa[f"risco_{letra}"] = risco + k
    mapa["_n"] = len(linha)
    return mapa


def _ajustar_mapa_spmi(linha, mapa):
    """Usa a segunda linha de títulos (S P M I S P M I) para fixar as colunas exatas."""
    if not mapa or len(linha) != mapa.get("_n"):
        return False
    letras = [(i, _normalizar_rotulo(c)) for i, c in enumerate(linha) if _normalizar_rotulo(c)]
    sequencia = [l for _, l in letras]
    if sequencia != list("SPMISPMI"):
        return False
    posicoes = [i for i, _ in letras]
    for k, letra in enumerate("spmi"):
        mapa[f"sev_{letra}"] = posicoes[k]
        mapa[f"risco_{letra}"] = posicoes[4 + k]
    return True


def _valor_linha(linha, campo, mapa=None):
    """Converte a linha da tabela em campos.

    Com mapa (lido do cabeçalho da própria tabela), aceita qualquer layout.
    Sem mapa, mantém os dois formatos de grade observados nas APRs do SERP.
    """
    if mapa and len(linha) == mapa.get("_n"):
        indice = mapa.get(campo)
        if indice is None or indice >= len(linha):
            return ""
        return _limpar(linha[indice])
    if len(linha) == 18:
        indices = {
            "perigo": 0,
            "causas": 1,
            "efeitos": 2,
            "protecao": 4,
            "r": 5,
            "frequencia": 6,
            "sev_s": 7,
            "sev_p": 8,
            "sev_m": 9,
            "sev_i": 10,
            "risco_s": 12,
            "risco_p": 13,
            "risco_m": 14,
            "risco_i": 15,
            "observacoes": 16,
            "cenario": 17,
        }
    elif len(linha) == 17:
        indices = {
            "perigo": 0,
            "causas": 1,
            "efeitos": 2,
            "protecao": 3,
            "r": 5,
            "frequencia": 6,
            "sev_s": 7,
            "sev_p": 8,
            "sev_m": 9,
            "sev_i": 10,
            "risco_s": 11,
            "risco_p": 12,
            "risco_m": 13,
            "risco_i": 14,
            "observacoes": 15,
            "cenario": 16,
        }
    else:
        return ""

    return _limpar(linha[indices[campo]])


def _linha_valida(linha, mapa):
    """A linha pertence à planilha se tem o layout do cabeçalho lido ou um dos layouts SERP."""
    return (mapa is not None and len(linha) == mapa.get("_n")) or len(linha) in (17, 18)


def _separar_protecoes(texto):
    texto = _limpar(texto)
    if not texto:
        return "", "", "", ""

    # Alguns PDFs trazem aspas soltas antes do código da salvaguarda
    # (por exemplo: 'SP61). Elas não fazem parte do conteúdo e impedem
    # a identificação correta do início do item.
    texto = re.sub(
        r"(?im)^\s*['\"“”‘’]+\s*(?=(?:SP|SM)\s*\d+\b)",
        "",
        texto,
    )

    padrao = re.compile(
        r"(?im)^\s*(MODO\s+DE\s+DETEC[CÇ][AÃ]O|"
        r"SALVAGUARDAS?\s+PREVENTIVAS?|"
        r"SALVAGUARDAS?\s+MITIGADORAS?|"
        r"SALVAGUARDAS?)\s*$"
    )
    marcadores = list(padrao.finditer(texto))

    if not marcadores:
        return "", "", "", texto

    secoes = {
        "deteccao": "",
        "preventivas": "",
        "mitigadoras": "",
        "sem_tipo": _limpar(texto[: marcadores[0].start()]),
    }

    for posicao, marcador in enumerate(marcadores):
        inicio = marcador.end()
        fim = (
            marcadores[posicao + 1].start()
            if posicao + 1 < len(marcadores)
            else len(texto)
        )
        conteudo = _limpar(texto[inicio:fim])
        titulo = marcador.group(1).upper()

        if "DETEC" in titulo:
            chave = "deteccao"
        elif "PREVENTIVA" in titulo:
            chave = "preventivas"
        elif "MITIGADORA" in titulo:
            chave = "mitigadoras"
        else:
            # Há cenários, como N6.1 e N6.2 da Rev. K, em que a APR usa
            # apenas o título genérico "SALVAGUARDA". Não é seguro
            # presumir que o item seja preventivo ou mitigador.
            chave = "sem_tipo"

        secoes[chave] = _juntar(secoes[chave], conteudo)

    return (
        secoes["deteccao"],
        secoes["preventivas"],
        secoes["mitigadoras"],
        secoes["sem_tipo"],
    )


def _cabecalho_apr(texto):
    """Lê o título da seção sem presumir que toda APR enumere os nós."""
    linhas = [_limpar(linha) for linha in texto.splitlines()]
    # "Nó 19 - Sistema ..." com N maiúsculo. Uma linha de texto quebrada como
    # "no 1-SB-PT-149, seguido de" (salvaguarda) não é cabeçalho de nó: o hífen
    # colado ao número e à TAG não separa número e título.
    padrao_no = re.compile(
        r"^N[oOóÓº°]\s*(?:[nN][.º°]\s*)?(\d+(?:[.,]\d+)*)(?:\s+[-–]\s*|\s*[-–]\s+|\s*:\s*)(.+)$"
    )
    padrao_titulo = re.compile(
        r"^(?:t[ií]tulo(?:\s+do\s+cen[aá]rio)?|sistema|"
        r"n[oóº°](?!\s*\d)|planilha\s*(?:n[.º°]?\s*)?\d+)\s*[-–:]\s*(.+)$",
        re.I,
    )
    for linha in linhas:
        tem_situacao = bool(re.search(r"\bSitua[cç][aã]o\s+do\s+Estudo\s*:", linha, re.I))
        linha = re.split(r"\bSitua[cç][aã]o\s+do\s+Estudo\s*:", linha, maxsplit=1, flags=re.I)[0].strip()
        achado = padrao_no.match(linha)
        if achado:
            numero = achado.group(1).replace(",", ".")
            return (int(numero) if numero.isdigit() else numero), achado.group(2).strip()
        achado = padrao_titulo.match(linha)
        if achado and achado.group(1).strip():
            return None, achado.group(1).strip()
        # Em alguns relatórios só o título aparece no lugar onde ficaria
        # "Nó 01 - ...", imediatamente antes de "Situação do Estudo".
        if tem_situacao and len(linha) >= 8 and not re.match(
            r"^(?:atividade|processo|relat[oó]rio|aprova[cç][aã]o|data|trecho)", linha, re.I
        ):
            # Formato "1.2 - Gás natural para o TGG  Situação do Estudo" (rótulo "Nó:" na
            # linha seguinte), como no HAZOP da UTE-CBT: o número antes do hífen é o nó.
            # Também "NÓ 4.1 Turbina a Gás ..." e "4.2 Turbina gás e vapor ..." (HAZOP da UTE-TBA).
            numerado = re.match(r"^(N[OÓoó]\s+)?(\d+(?:\.\d+)*)\s+([-–]\s+)?(\S.+)$", linha)
            if numerado and not (numerado.group(1) or numerado.group(3) or "." in numerado.group(2)):
                numerado = None
            if numerado:
                numero, titulo = numerado.group(2), numerado.group(4).strip()
                return (int(numero) if numero.isdigit() else numero), titulo
            return None, linha
    return None, ""



def _paginas(pdf):
    """Percorre as páginas liberando a memória de cada uma depois de lida.

    Sem isso o pdfplumber guarda o layout de todas as páginas até o fim e um
    relatório grande (ex.: HAZOP de 438 páginas) passa de 1,7 GB, acima do
    limite do Streamlit Community Cloud.
    """
    for numero, pagina in enumerate(pdf.pages, start=1):
        try:
            yield numero, pagina
        finally:
            pagina.close()

def extrair_cenarios_pdf(arquivo: bytes | BinaryIO):
    if isinstance(arquivo, bytes):
        arquivo = io.BytesIO(arquivo)

    cenarios = []
    atual = None
    no_atual = None
    sistema_atual = ""
    grupo_sem_no = 0
    trecho_atual = ""
    documentos_atual = ""
    relatorio = ""
    aprovacao = ""

    with pdfplumber.open(arquivo) as pdf:
        total_paginas = len(pdf.pages)

        for numero_pagina, pagina in _paginas(pdf):
            texto_pagina = pagina.extract_text() or ""

            novo_no, novo_titulo = _cabecalho_apr(texto_pagina)
            if novo_titulo:
                if (novo_no, novo_titulo.casefold()) != (no_atual, sistema_atual.casefold()):
                    documentos_atual = ""
                    trecho_atual = ""
                    atual = None
                    if novo_no is None:
                        grupo_sem_no += 1
                no_atual = novo_no
                sistema_atual = novo_titulo

            tabelas = pagina.find_tables()
            for tabela in tabelas:
                dados = tabela.extract()
                mapa = None

                for linha in dados:
                    novo_mapa = _mapa_cabecalho(linha)
                    if novo_mapa:
                        mapa = novo_mapa
                        continue
                    if _ajustar_mapa_spmi(linha, mapa):
                        continue
                    texto_linha = " ".join(
                        _limpar(celula).replace("\n", " ")
                        for celula in linha
                        if _limpar(celula)
                    )

                    if "Relatório:" in texto_linha:
                        achado = re.search(
                            r"Relat[oó]rio:\s*(.*?)(?:Aprova[cç][aã]o:|$)",
                            texto_linha,
                            flags=re.IGNORECASE,
                        )
                        if achado:
                            relatorio = _limpar(achado.group(1))

                    if "Aprovação:" in texto_linha:
                        achado = re.search(
                            r"Aprova[cç][aã]o:\s*(\d{2}/\d{2}/\d{4})",
                            texto_linha,
                            flags=re.IGNORECASE,
                        )
                        if achado:
                            aprovacao = achado.group(1)

                    if "Trecho de Análise:" in texto_linha:
                        trecho_atual = re.sub(
                            r"^.*?Trecho\s+de\s+An[aá]lise:\s*",
                            "",
                            texto_linha,
                            flags=re.IGNORECASE,
                        )
                        trecho_atual = re.split(
                            r"Documentos\s+de\s+Refer[eê]ncia:",
                            trecho_atual,
                            maxsplit=1,
                            flags=re.IGNORECASE,
                        )[0].strip()
                        if no_atual is None and not sistema_atual and trecho_atual:
                            grupo_sem_no += 1
                            sistema_atual = trecho_atual

                    if re.search(r"Documentos\s+de\s+Refer[eê]ncia:", texto_linha, re.I):
                        documentos_atual = re.split(
                            r"Documentos\s+de\s+Refer[eê]ncia:\s*",
                            texto_linha, maxsplit=1, flags=re.I,
                        )[-1].strip()

                    if not _linha_valida(linha, mapa):
                        continue

                    texto_cabecalho = texto_linha.casefold()
                    marcadores_cabecalho = (
                        "segurança, meio ambiente e saúde",
                        "data de ",
                        "atividade:",
                        "processo:",
                        "análise preliminar de riscos",
                        "situação do estudo:",
                        "trecho de análise:",
                        "documentos de referência:",
                        "categoria de severidade",
                        "categoria de risco",
                    )
                    if (
                        _valor_linha(linha, "perigo", mapa).casefold() == "perigo"
                        or any(
                            marcador in texto_cabecalho
                            for marcador in marcadores_cabecalho
                        )
                    ):
                        continue

                    numero_cenario = _valor_linha(linha, "cenario", mapa)
                    inicia_cenario = numero_cenario.isdigit()

                    if inicia_cenario:
                        # O identificador SEM-NÓ é interno e jamais vira um nó
                        # inventado. O índice de extração evita colisões quando
                        # o PDF reinicia a numeração de cenários em outro título.
                        identificador = (
                            f"N{no_atual}.{numero_cenario}" if no_atual is not None
                            else f"SEM-NÓ-{max(1, grupo_sem_no)}.{numero_cenario}.{len(cenarios) + 1}"
                        )
                        atual = {
                            "ID": identificador,
                            "Nó": no_atual,
                            "Sistema": sistema_atual,
                            "Trecho de análise": trecho_atual,
                            "Documentos de referência": documentos_atual,
                            "Cenário": int(numero_cenario),
                            "Perigo": _valor_linha(linha, "perigo", mapa),
                            "Causas": _valor_linha(linha, "causas", mapa),
                            "Possíveis efeitos": _valor_linha(linha, "efeitos", mapa),
                            "Proteções (texto original)": _valor_linha(linha, "protecao", mapa),
                            "F": _valor_linha(linha, "frequencia", mapa),
                            "Sev S": _valor_linha(linha, "sev_s", mapa),
                            "Sev P": _valor_linha(linha, "sev_p", mapa),
                            "Sev M": _valor_linha(linha, "sev_m", mapa),
                            "Sev I": _valor_linha(linha, "sev_i", mapa),
                            "Risco S": _valor_linha(linha, "risco_s", mapa),
                            "Risco P": _valor_linha(linha, "risco_p", mapa),
                            "Risco M": _valor_linha(linha, "risco_m", mapa),
                            "Risco I": _valor_linha(linha, "risco_i", mapa),
                            "Observações / Recomendações": _valor_linha(linha, "observacoes", mapa),
                            "Página PDF": numero_pagina,
                            "Relatório": relatorio,
                            "Aprovação": aprovacao,
                        }
                        cenarios.append(atual)
                        continue

                    if atual is None:
                        continue

                    r = _valor_linha(linha, "r", mapa).upper()
                    if r in {"S", "C"}:
                        continue

                    campos_continuacao = {
                        "Perigo": "perigo",
                        "Causas": "causas",
                        "Possíveis efeitos": "efeitos",
                        "Proteções (texto original)": "protecao",
                        "Observações / Recomendações": "observacoes",
                    }
                    for destino, origem in campos_continuacao.items():
                        atual[destino] = _juntar(
                            atual[destino], _valor_linha(linha, origem, mapa)
                        )

    for cenario in cenarios:
        deteccao, preventivas, mitigadoras, sem_tipo = _separar_protecoes(
            cenario["Proteções (texto original)"]
        )
        cenario["Modo de detecção"] = deteccao
        cenario["Salvaguardas preventivas (SP)"] = preventivas
        cenario["Salvaguardas mitigadoras (SM)"] = mitigadoras
        cenario["Salvaguardas sem tipo"] = sem_tipo

    return {
        "cenarios": cenarios,
        "total_paginas": total_paginas,
        "relatorio": relatorio,
        "aprovacao": aprovacao,
    }
