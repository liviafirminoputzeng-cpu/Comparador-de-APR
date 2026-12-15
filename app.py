import base64
import hashlib
import io
import json
import re
import zipfile
from pathlib import Path

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

from bowtie_preview import altura_previa_bowtie, montar_html_bowtie
from bowtie_excel import gerar_bowtie, nome_bowtie
from comparacao import (
    candidato_bowtie,
    comparar_revisoes,
    inventariar_salvaguardas_bowtie,
)
from extracao import extrair_cenarios_pdf
from exportacao import gerar_excel, nome_arquivo_excel
from hazop import extrair_hazop, severidade_iv_v
from analise_export import excel_hazop, excel_matriz_apr
from bowtie_integrado import (
    agrupar_eventos_topo, assemble, empty_elements_template, excel_matriz_bt, ler_planilha_relacoes, nome_evento_topo, parse_catalogo, parse_elements,
    PlanilhaDeOutroEstudo, cenarios_da_planilha, conferir_cenarios_lista, ler_ameacas_consequencias, ler_sap, planilha_relacoes,
    abas_planilha, elementos_pid, ligar_pelo_evento,
)


def _itens_curto(valor, limite=2):
    partes = [p.strip(" -") for p in re.split(r"\n\s*-\s*|^\s*-\s*", str(valor or "")) if p.strip(" -")]
    return [re.sub(r"\s+", " ", p)[:70] for p in partes[:limite]]



st.set_page_config(
    page_title="Comparador de APR",
    page_icon="📋",
    layout="wide",
)

CAMINHO_CAPA = Path(__file__).resolve().parent / "assets" / "putz_identidade.webp"
capa = (
    f"data:image/webp;base64,{base64.b64encode(CAMINHO_CAPA.read_bytes()).decode('ascii')}"
    if CAMINHO_CAPA.exists() else ""
)
st.markdown(
    """
    <style>
    .stApp {background: #f3f5fc; color: #101632;}
    .block-container {max-width: 1500px; padding-top: 1.4rem;}
    .putz-hero {
        height: 260px; border-radius: 18px; overflow: hidden;
        background-color: #0a0a22;
        background-image: linear-gradient(90deg, rgba(7,8,30,.94) 0%,
          rgba(7,8,30,.85) 32%, rgba(7,8,30,.03) 63%), url('""" + capa + """');
        background-size: cover; background-position: center 52%;
        padding: 2.3rem 3rem; display: flex; flex-direction: column;
        justify-content: center; box-shadow: 0 8px 28px #151a3d22;
    }
    .putz-hero h1 {color: #fff; font-size: clamp(1.6rem, 3vw, 2.65rem);
        max-width: 520px; margin: .4rem 0; line-height: 1.15;}
    .putz-hero p {color: #e0eaff; max-width: 440px; margin: .45rem 0;
        font-size: 1.02rem;}
    .putz-eyebrow {color: #48c8ff; font-weight: 750; letter-spacing: .16em;
        font-size: .78rem;}
    .area-titulo {border-radius: 12px; padding: .9rem 1.2rem; margin: 1.2rem 0;
        color: white; font-size: 1.17rem; font-weight: 700;}
    .area-titulo.comparacao {background: linear-gradient(90deg,#065b98,#0b9ce6);}
    .area-titulo.bowtie {background: linear-gradient(90deg,#301367,#6738d2);}
    .stTabs [data-baseweb="tab-list"] {gap: .45rem;}
    .stTabs [data-baseweb="tab"] {border-radius: 9px 9px 0 0;
        background: #e9edf9; padding: .35rem .9rem;}
    .stTabs [aria-selected="true"] {color: #2133a0; font-weight: 700;
        background: #fff;}
    div[data-testid="stMetric"] {background: #fff; padding: .9rem;
        border: 1px solid #e0e6f5; border-radius: 12px;}
    @media(max-width: 700px) {
        .putz-hero {height: 220px; padding: 1.2rem;
            background-position: 66% 50%;}
        .putz-hero h1 {max-width: 270px;}
        .putz-hero p {max-width: 230px; font-size: .9rem;}
    }
    </style>
    <div class="putz-hero">
      <span class="putz-eyebrow">PUTZ TECNOLOGIA</span>
      <h1>Estudos de riscos e BowTies</h1>
      <p>Compare APRs, filtre cenários IV/V e prepare BowTies a partir da APR, HAZOP e elementos dos P&IDs.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

area = st.radio(
    "Escolha uma função",
    ["Comparador de APR", "HAZOP IV/V", "Matriz APR IV/V", "BowTies APR + HAZOP"],
    horizontal=True,
    key="area_site",
)

if area == "BowTies APR + HAZOP":
    st.subheader("Criar BowTies a partir de APR, HAZOP e planilha de relações e barreiras")
    nome_projeto = st.text_input("Identificação do projeto", placeholder="UTE-TCE", key="bt_project_name")
    generation = st.session_state.get("bt_upload_generation", 0)
    col_apr, col_hazop, col_rel = st.columns(3)
    with col_apr:
        pdf_apr = st.file_uploader("APR atual (PDF)", type=["pdf"], key=f"bt_apr_pdf_{generation}")
    with col_hazop:
        pdf_hazop = st.file_uploader("HAZOP atual (PDF)", type=["pdf"], key=f"bt_hazop_pdf_{generation}")
    with col_rel:
        arquivo_rel = st.file_uploader("Planilha de relações e barreiras (XLSX)", type=["xlsx"], key=f"bt_rel_upload_{generation}",
            help="Uma planilha só, com as relações e as barreiras: RELACOES, EVENTOS_TOPO e AMEACAS_CONSEQUENCIAS (cenários, vínculos APR x HAZOP, eventos topo e sim/não das ameaças e consequências) e ELEMENTOS, TC_CENARIOS e ELEMENTOS_PID (barreiras da APR/HAZOP e marcações 'sim' dos P&IDs). Só os cenários que ficaram na planilha entram; os apagados ficam sem BowTie e fora da matriz. Também aceita a matriz no formato da equipe ou uma planilha com as colunas Cenário HAZOP e Cenário APR; sem as abas de barreiras, os BowTies saem sem elementos.")
    lista_sap = st.file_uploader("Lista SAP da unidade (XLSX, opcional): preenche DESCRIPTION e FLOC pela TAG", type=["xlsx"], key=f"bt_sap_{generation}",
        help="A mesma planilha usada no PROCV dos BowTies (aba com o código da unidade, ex.: UTE-CBT; colunas TAG, FLOC e DESCRIPTION, ou A = TAG, B = FLOC, C = DESCRIPTION).")


    def recarregar_mantendo_arquivos():
        # Apaga o que foi lido e gerado antes (cenários, relações, quadros de edição e ZIP), mas não os campos de envio:
        # na próxima execução o site lê de novo os arquivos que estão nos campos.
        manter = {"bt_project_name", "bt_upload_generation", "bt_recarregar"} | {f"{k}_{generation}" for k in ("bt_apr_pdf", "bt_hazop_pdf", "bt_rel_upload", "bt_sap")}
        for chave in [k for k in st.session_state.keys() if str(k).startswith("bt_") and k not in manter]:
            del st.session_state[chave]
        st.session_state["bt_recarregado"] = True

    st.button("Recarregar mantendo os arquivos", key="bt_recarregar", on_click=recarregar_mantendo_arquivos,
              help="Use depois de trocar um arquivo (por exemplo, a planilha de relações e barreiras): o site lê de novo a APR, o HAZOP, "
                   "a planilha e a lista SAP que estão nos campos, sem precisar enviá-los outra vez. Depois clique em Gerar.")
    if st.session_state.pop("bt_recarregado", False):
        st.success("Arquivos lidos de novo. Confira os números abaixo e clique em Gerar.")
    pdf_apr_bytes = pdf_apr.getvalue() if pdf_apr else None
    pdf_hazop_bytes = pdf_hazop.getvalue() if pdf_hazop else None
    lista_bytes = None
    pendencias = []
    if pdf_apr_bytes and pdf_hazop_bytes:
        if hashlib.sha256(pdf_apr_bytes).digest() == hashlib.sha256(pdf_hazop_bytes).digest():
            st.error("Documento repetido. Por favor, verifique os documentos.")
            st.stop()
        signature = hashlib.sha256(pdf_apr_bytes + pdf_hazop_bytes).hexdigest()
        if st.session_state.get("bt_source_signature") != signature:
            for name in ("bt_apr", "bt_hazop", "bt_hazop_todos", "bt_links", "bt_output", "bt_issues", "bt_matrix"):
                st.session_state.pop(name, None)
            try:
                with st.spinner("Lendo todas as páginas da APR e do HAZOP..."):
                    apr_data = extrair_cenarios_pdf(pdf_apr_bytes)
                    hazop_data = extrair_hazop(pdf_hazop_bytes)
                st.session_state["bt_apr"] = [dict(c, **{"Relatório": apr_data.get("relatorio", "")}) for c in apr_data["cenarios"] if severidade_iv_v(c)]
                st.session_state["bt_hazop"] = hazop_data["filtrados"]
                st.session_state["bt_hazop_todos"] = hazop_data["cenarios"]
                st.session_state["bt_rel_apr"] = apr_data.get("relatorio", "")
                st.session_state["bt_rel_hazop"] = hazop_data.get("relatorio", "")
                st.session_state["bt_source_signature"] = signature
            except Exception as erro:
                st.error("Não foi possível ler os estudos. Confira os PDFs e a mensagem abaixo.")
                st.code(str(erro))
        if st.session_state.get("bt_source_signature") == signature:
            candidatos_apr = st.session_state["bt_apr"]
            candidatos_hazop = st.session_state["bt_hazop"]
            hazop_todos = st.session_state.get("bt_hazop_todos") or candidatos_hazop
            st.write(f"**{len(candidatos_apr)}** cenários APR IV/V e **{len(candidatos_hazop)}** cenários HAZOP IV/V encontrados.")
            if not candidatos_apr and not candidatos_hazop:
                st.warning("Nenhum cenário IV/V foi encontrado. Confira o PDF e a severidade no estudo.")
                st.stop()
            with st.expander("Conferir os cenários e copiar os IDs para a planilha de relações e barreiras", expanded=True):
                st.dataframe(pd.DataFrame([
                    {"Origem": origem, "ID": c["ID"], "Nó": str(c.get("Nó") if c.get("Nó") is not None else ""), "Sistema": c.get("Sistema"),
                     "Cenário": c.get("Cenário"), "Perigo/Desvio": c.get("Perigo", c.get("Desvio", "")),
                     "Efeito/Consequência": c.get("Possíveis efeitos", c.get("Consequência", "")),
                     "Página": c.get("Página PDF")}
                    for origem, conjunto in (("APR", candidatos_apr), ("HAZOP", candidatos_hazop)) for c in conjunto
                ]), width="stretch", hide_index=True)
            st.markdown("#### Cenários IV/V e relações")
            ids_apr = {c["ID"]: c for c in candidatos_apr}
            try:
                catalogo_dl = parse_catalogo(arquivo_rel.getvalue()) if arquivo_rel is not None else None
            except Exception:
                catalogo_dl = None
            st.download_button("Baixar planilha de cenários IV/V (.xlsx)",
                data=planilha_relacoes(candidatos_apr, candidatos_hazop, None, None, nome_projeto or "PROJETO", hazop_todos, catalogo_dl),
                file_name=f"Relacoes_APR_HAZOP_{(nome_projeto or 'PROJETO').strip().replace(' ', '_')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                help="Traz todos os cenários IV/V da APR e do HAZOP no formato da planilha de relações. Apague os que não terão BowTie, ligue os HAZOP às APR, numere os eventos topo e marque com 'sim' ou 'não' cada ameaça e consequência; depois envie a planilha corrigida, com as abas de barreiras, no campo 'Planilha de relações e barreiras', no alto da página.")
            rel_grupos = None
            rel_sig = ""
            fora_apr, fora_hz = [], []
            excluir = {}
            if arquivo_rel is None:
                st.info("Envie a planilha de relações e barreiras no campo do alto da página para gerar a matriz e os BowTies.")
                st.stop()
            if arquivo_rel is not None:
                rel_sig = hashlib.sha256(arquivo_rel.getvalue()).hexdigest()
                try:
                    rel_links, rel_grupos, avisos_rel = ler_planilha_relacoes(arquivo_rel.getvalue(), list(ids_apr), [h["ID"] for h in hazop_todos], candidatos_apr)
                except PlanilhaDeOutroEstudo as erro:
                    st.error(f"Planilha de relações não aplicada. {erro}")
                    rel_links, avisos_rel, rel_sig = None, [], ""
                except Exception as erro:
                    st.error("Não foi possível ler a planilha de relações. Confira se as abas e os cabeçalhos são os da planilha baixada.")
                    st.code(str(erro))
                    rel_links, avisos_rel, rel_sig = None, [], ""
                if rel_links is None:
                    st.stop()
                excluir, avisos_ac = ler_ameacas_consequencias(arquivo_rel.getvalue(), list(ids_apr), [h["ID"] for h in hazop_todos])
                pendencias += avisos_ac
                mantidos = cenarios_da_planilha(arquivo_rel.getvalue(), list(ids_apr), [h["ID"] for h in hazop_todos])
                if mantidos is not None:
                    apr_ok, hazop_ok = mantidos
                    fora_apr = [c["ID"] for c in candidatos_apr if c["ID"] not in apr_ok]
                    fora_hz = [h["ID"] for h in candidatos_hazop if h["ID"] not in hazop_ok and not rel_links.get(h["ID"])]
                    candidatos_apr = [c for c in candidatos_apr if c["ID"] in apr_ok]
                    candidatos_hazop = [h for h in candidatos_hazop if h["ID"] not in set(fora_hz)]
                    if fora_apr or fora_hz:
                        pendencias.append("Cenários IV/V fora da planilha corrigida (sem BowTie e fora da matriz): "
                                          + "; ".join(x for x in (f"APR {', '.join(fora_apr)}" if fora_apr else "", f"HAZOP {', '.join(fora_hz)}" if fora_hz else "") if x) + ".")
                    if not candidatos_apr and not candidatos_hazop:
                        st.error("Nenhum cenário ficou na planilha corrigida.")
                        st.stop()
                if rel_links is not None:
                    # HAZOP ligado à APR entra mesmo sem severidade IV/V (como na matriz da equipe).
                    ids_iv = {h["ID"] for h in candidatos_hazop}
                    extras = [h for h in hazop_todos if h["ID"] not in ids_iv and rel_links.get(h["ID"])]
                    if extras:
                        candidatos_hazop = candidatos_hazop + extras
                        pendencias.append("Cenários do HAZOP ligados à APR sem severidade IV/V, incluídos pela planilha: " + ", ".join(h["ID"] for h in extras) + ".")
                    if st.session_state.get("bt_rel_sig") != rel_sig + signature:
                        ids_hz_todos = {h["ID"] for h in hazop_todos}
                        for c in candidatos_apr:
                            st.session_state[f"bt_linkapr_{signature[:8]}_{c['ID']}"] = [
                                hid for hid, aprs in rel_links.items() if c["ID"] in (aprs or []) and hid in ids_hz_todos]
                        st.session_state["bt_rel_sig"] = rel_sig + signature
                    total_rel = sum(len(v) for v in rel_links.values())
                    st.success(f"Planilha aplicada: {total_rel} relação(ões) em {sum(1 for v in rel_links.values() if v)} cenário(s) HAZOP"
                               + (f" e {len({v for k, v in rel_grupos.items() if not str(k).startswith('#') and v and v > 0})} evento(s) topo." if rel_grupos else "."))
                    pendencias += list(avisos_rel)
            # A planilha de relações pode trazer os elementos (ELEMENTOS, TC_CENARIOS e ELEMENTOS_PID).
            abas_rel = abas_planilha(arquivo_rel.getvalue()) if arquivo_rel is not None and rel_sig else []
            if rel_sig:
                lista_bytes = arquivo_rel.getvalue()
                if {"ELEMENTOS", "ELEMENTOS_PID"} & set(abas_rel):
                    st.caption("Barreiras lidas das abas " + ", ".join(a for a in ("ELEMENTOS", "TC_CENARIOS", "ELEMENTOS_PID") if a in abas_rel) + ".")
                else:
                    st.warning("A planilha não tem as abas ELEMENTOS e ELEMENTOS_PID: a matriz sai normalmente, mas os BowTies saem sem barreiras.")
            # Relações na tela: parte-se do evento topo (cenário IV/V da APR) e escolhem-se os HAZOP ligados a ele.
            hz_por_id = {h["ID"]: h for h in hazop_todos}
            for h in candidatos_hazop:
                hz_por_id.setdefault(h["ID"], h)
            ids_iv_hz = [h["ID"] for h in candidatos_hazop]
            opcoes_hz = ids_iv_hz + [hid for hid in hz_por_id if hid not in set(ids_iv_hz)]

            def _rotulo_hazop(id_):
                h = hz_por_id[id_]
                sev = "/".join(str(h.get(k) or "-") for k in ("Sev S", "Sev P", "Sev M", "Sev I"))
                return f"{id_} | {h.get('Desvio','')} | S/P/M/I {sev} | {' / '.join(_itens_curto(h.get('Consequência')))}"

            links_por_hazop = {}
            with st.expander("Conferir ou ajustar as relações na tela", expanded=arquivo_rel is None):
                for c in candidatos_apr:
                    widget_key = f"bt_linkapr_{signature[:8]}_{c['ID']}"
                    escolhidos = st.multiselect(f"APR {c['ID']} | {c.get('Sistema','')} | {c.get('Perigo','')}", opcoes_hz,
                        format_func=_rotulo_hazop, key=widget_key,
                        help="Escolha os cenários do HAZOP do mesmo nó e trecho cujo desvio leva a este evento topo. Os HAZOP IV/V aparecem primeiro; um HAZOP pode se ligar a mais de uma APR. Sem comprovação, deixe sem vínculo.")
                    for hid in escolhidos:
                        links_por_hazop.setdefault(hid, []).append(c["ID"])
            ids_cand_hz = set(ids_iv_hz)
            extras_tela = [hz_por_id[hid] for hid in links_por_hazop if hid not in ids_cand_hz]
            if extras_tela:
                candidatos_hazop = candidatos_hazop + extras_tela
            links = {h["ID"]: links_por_hazop.get(h["ID"], []) for h in candidatos_hazop}
            st.session_state["bt_links"] = links
            st.markdown("#### Eventos topo (um BowTie por número)", help="Cenários da APR com o mesmo número formam um único BowTie e ficam agrupados na linha 'Nº do Evento Topo/BT' da matriz. A sugestão inicial junta o mesmo nó e o mesmo perigo; 0 = sem BowTie.")
            sugestao = agrupar_eventos_topo(candidatos_apr)
            if rel_grupos:
                sugestao = {k: rel_grupos.get(k, v) for k, v in sugestao.items()}
            tabela_eventos = st.data_editor(
                pd.DataFrame([{"ID APR": c["ID"], "Nó": str(c.get("Nó") if c.get("Nó") is not None else ""), "Perigo": c.get("Perigo", ""), "Evento Topo nº": sugestao[c["ID"]]} for c in candidatos_apr]),
                key=f"bt_eventos_{signature[:8]}_{rel_sig[:8]}", hide_index=True, width="stretch",
                disabled=["ID APR", "Nó", "Perigo"],
                column_config={"Evento Topo nº": st.column_config.NumberColumn(min_value=0, max_value=999, step=1, required=True, help="0 = cenário sem BowTie")},
            )
            grupos = {linha["ID APR"]: (sugestao[linha["ID APR"]] if pd.isna(linha["Evento Topo nº"]) else int(linha["Evento Topo nº"])) for _, linha in tabela_eventos.iterrows()}
            if rel_grupos:
                grupos.update({k: v for k, v in rel_grupos.items() if k not in grupos})
            numeros = {k: n for k, n in grupos.items() if not str(k).startswith("#")}
            st.caption("Nomes: " + "; ".join(sorted({nome_evento_topo(n, nome_projeto or "PROJETO") for n in numeros.values() if n and n > 0}))
                       + (f". Sem BowTie: {', '.join(sorted(k for k, n in numeros.items() if not n))}" if any(not n for n in numeros.values()) else ""))
            # HAZOP com o mesmo nº de evento topo de uma APR (aba EVENTOS_TOPO) entra no BowTie dessa APR.
            links, avisos_evento = ligar_pelo_evento(candidatos_apr, candidatos_hazop, links, grupos)
            pendencias += avisos_evento
            rel_apr = st.session_state.get("bt_rel_apr", ""); rel_hazop = st.session_state.get("bt_rel_hazop", "")
            st.markdown("#### Matriz APR x HAZOP")
            st.download_button("Baixar matriz APR x HAZOP no formato da equipe (.xlsx)", type="primary" if arquivo_rel is not None else "secondary",
                data=excel_matriz_bt(candidatos_apr, candidatos_hazop, links, grupos, nome_projeto or "PROJETO", rel_apr, rel_hazop),
                file_name=f"MATRIZ_BT_{(nome_projeto or 'PROJETO').strip().replace(' ', '_')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            current_sig = hashlib.sha256((signature + hashlib.sha256(lista_bytes or b"").hexdigest() + hashlib.sha256(lista_sap.getvalue() if lista_sap is not None else b"").hexdigest() + json.dumps(links,sort_keys=True) + json.dumps(grupos,sort_keys=True) + nome_projeto + rel_sig).encode()).hexdigest()
            if lista_bytes is not None:
                try:
                    abas_lista = abas_rel
                    if "ELEMENTOS" in abas_lista:
                        elements, problems = parse_elements(lista_bytes)
                    else:
                        elements, problems = [], []
                    catalogo = parse_catalogo(lista_bytes)
                    # Marcações 'sim' da aba ELEMENTOS_PID.
                    fonte_pid = lista_bytes if "ELEMENTOS_PID" in abas_lista else None
                    if fonte_pid is not None:
                        novos_pid, avisos_pid = elementos_pid(fonte_pid, candidatos_apr, hazop_todos + [h for h in candidatos_hazop if h["ID"] not in {x["ID"] for x in hazop_todos}],
                                                              links, catalogo, elements)
                        elements = elements + novos_pid
                        pendencias += avisos_pid
                    sap = ler_sap(lista_sap.getvalue(), nome_projeto or "") if lista_sap is not None else None
                except Exception as erro:
                    st.error("As abas de barreiras (ELEMENTOS, TC_CENARIOS, ELEMENTOS_PID) não puderam ser lidas.")
                    st.code(str(erro))
                    st.stop()
                if fora_apr or fora_hz:
                    sem_bt = [e for e in elements if e.get("CENARIO_APR") in fora_apr or (not e.get("CENARIO_APR") and e.get("CENARIO_HAZOP") in fora_hz)]
                    if sem_bt:
                        ids_sem = {id(e) for e in sem_bt}
                        elements = [e for e in elements if id(e) not in ids_sem]
                        pendencias.append(f"{len(sem_bt)} elemento(s) da lista são de cenários fora da planilha corrigida e não entraram nos BowTies.")
                st.write(f"**{len(elements)}** elementos lidos da planilha de relações e barreiras.")
                erro_lista, aviso_lista = conferir_cenarios_lista(elements, [c["ID"] for c in candidatos_apr], [h["ID"] for h in candidatos_hazop])
                if erro_lista:
                    st.error(erro_lista)
                    st.stop()
                if aviso_lista:
                    pendencias.append(aviso_lista)
                if st.button("Gerar matriz, BowTies e planilhas de carga em Excel", type="primary"):
                    try:
                        with st.spinner("Preparando os BowTies e registrando as pendências..."):
                            pack, issues, _ = assemble(candidatos_apr,candidatos_hazop,links,elements,nome_projeto or "PROJETO",catalogo,grupos,rel_apr,rel_hazop,sap,excluir)
                        st.session_state["bt_output"] = pack
                        st.session_state["bt_issues"] = problems + issues
                        st.session_state["bt_output_signature"] = current_sig
                    except Exception as erro:
                        st.error("Não foi possível gerar os arquivos. Confira os dados informados.")
                        st.code(str(erro))
                if st.session_state.get("bt_output_signature") == current_sig:
                    st.download_button("Baixar matriz, BowTies e planilhas de carga (ZIP)", data=st.session_state["bt_output"],
                        file_name="BowTies_APR_HAZOP.zip", mime="application/zip", type="primary")
                    with zipfile.ZipFile(io.BytesIO(st.session_state["bt_output"])) as archive:
                        options = [x for x in archive.namelist() if x.startswith("BowTies/") and x.endswith(".xlsm")]
                        if options:
                            selected=st.selectbox("Baixar um BowTie individual",options)
                            c1,c2=st.columns(2)
                            with c1:st.download_button("Baixar BowTie (.xlsm)",data=archive.read(selected),
                                file_name=Path(selected).name,mime="application/vnd.ms-excel.sheet.macroEnabled.12")
                            carga_nome=f"Planilhas de carga/Planilha de carga - {Path(selected).stem}.xlsx"
                            if carga_nome in archive.namelist():
                                with c2:st.download_button("Baixar planilha de carga (.xlsx)",data=archive.read(carga_nome),
                                    file_name=Path(carga_nome).name,mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                    pendencias += st.session_state["bt_issues"]
                else:
                    pendencias += problems
            if pendencias:
                with st.expander(f"Pendências para conferência ({len(pendencias)})"):
                    for item in pendencias:
                        st.write(item)
    st.stop()

if area == "HAZOP IV/V":
    st.subheader("Filtrar cenários de severidade IV ou V no HAZOP")
    st.caption("Critério: IV ou V em pelo menos uma das dimensões S, P, M ou I.")
    arquivo_hazop = st.file_uploader("Envie o relatório HAZOP em PDF", type=["pdf"], key="hazop_pdf")
    if arquivo_hazop is not None:
        assinatura = hashlib.sha256(arquivo_hazop.getvalue()).hexdigest()
        if st.session_state.get("assinatura_hazop_excel") != assinatura:
            st.session_state.pop("hazop_excel", None)
            try:
                with st.spinner("Lendo todas as páginas e conferindo os cenários do HAZOP..."):
                    dados_hazop = extrair_hazop(arquivo_hazop.getvalue())
                    arquivo_excel_hazop, quantidade = excel_hazop(dados_hazop["cenarios"])
                st.session_state["hazop_excel"] = arquivo_excel_hazop
                st.session_state["hazop_quantidade"] = quantidade
                st.session_state["hazop_total"] = len(dados_hazop["cenarios"])
                st.session_state["hazop_sem_no"] = sum(
                    c.get("Nó") is None for c in dados_hazop["cenarios"]
                )
                st.session_state["assinatura_hazop_excel"] = assinatura
            except Exception as erro:
                st.error("Não foi possível gerar a planilha HAZOP. Confira o PDF enviado.")
                st.code(str(erro))
        if st.session_state.get("hazop_excel") is not None and st.session_state.get("assinatura_hazop_excel") == assinatura:
            st.write(f"**{st.session_state['hazop_quantidade']}** cenários IV/V em **{st.session_state['hazop_total']}** cenários encontrados.")
            st.caption("Os nós numerados são ordenados pelo número informado no HAZOP; se não houver número, o título fica ao final da planilha sem criar um nó fictício.")
            if st.session_state.get("hazop_sem_no", 0):
                st.warning(
                    f"{st.session_state['hazop_sem_no']} cenário(s) do relatório "
                    "não têm nó numerado. Confira o título e o identificador "
                    "SEM-NÓ na planilha gerada."
                )
            st.download_button(
                "Baixar cenários HAZOP IV/V em Excel",
                data=st.session_state["hazop_excel"],
                file_name="HAZOP_Cenarios_IV_V.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
            )
    st.stop()

if area == "Matriz APR IV/V":
    st.subheader("Matriz APR IV/V")
    st.write("Envie somente a APR mais atual. O bloco HAZOP da matriz ficará vazio para a correlação posterior.")
    arquivo_matriz = st.file_uploader("APR atualizada em PDF", type=["pdf"], key="apr_matriz_pdf")
    if arquivo_matriz is not None:
        assinatura = hashlib.sha256(arquivo_matriz.getvalue()).hexdigest()
        if st.session_state.get("assinatura_matriz_excel") != assinatura:
            st.session_state.pop("matriz_excel", None)
            try:
                with st.spinner("Extraindo a APR e preenchendo o modelo da matriz..."):
                    dados_apr = extrair_cenarios_pdf(arquivo_matriz.getvalue())
                    modelo = Path(__file__).resolve().parent / "assets" / "modelo_matriz_apr_hazop.xlsx"
                    arquivo_excel_matriz, quantidade = excel_matriz_apr(
                        dados_apr["cenarios"], dados_apr["relatorio"], modelo
                    )
                st.session_state["matriz_excel"] = arquivo_excel_matriz
                st.session_state["matriz_quantidade"] = quantidade
                st.session_state["matriz_total"] = len(dados_apr["cenarios"])
                st.session_state["assinatura_matriz_excel"] = assinatura
            except Exception as erro:
                st.error("Não foi possível gerar a matriz. Confira o PDF e o modelo.")
                st.code(str(erro))
        if st.session_state.get("matriz_excel") is not None and st.session_state.get("assinatura_matriz_excel") == assinatura:
            st.write(f"**{st.session_state['matriz_quantidade']}** cenários APR IV/V em **{st.session_state['matriz_total']}** cenários encontrados.")
            st.download_button(
                "Baixar matriz APR IV/V em Excel",
                data=st.session_state["matriz_excel"],
                file_name="Matriz_APR_IV_V.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
            )
    st.stop()

st.caption("Envie as duas APRs em PDF para começar. A comparação e os BowTies ficam em áreas separadas.")

coluna_antiga, coluna_atualizada = st.columns(2)

with coluna_antiga:
    apr_antiga = st.file_uploader(
        "1. Selecione a APR antiga",
        type=["pdf"],
        key="apr_antiga",
    )

with coluna_atualizada:
    apr_atualizada = st.file_uploader(
        "2. Selecione a APR atualizada",
        type=["pdf"],
        key="apr_atualizada",
    )


def extrair_documento(arquivo):
    resultado = extrair_cenarios_pdf(arquivo.getvalue())
    resultado["nome_arquivo"] = arquivo.name
    return resultado


def assinatura_pdf(arquivo):
    return hashlib.sha256(arquivo.getvalue()).hexdigest()


def _texto_assinatura(valor):
    return re.sub(r"\s+", " ", str(valor or "")).strip().casefold()


def assinatura_conteudo(resultado):
    campos = (
        "Sistema",
        "Trecho de análise",
        "Perigo",
        "Causas",
        "Possíveis efeitos",
        "Modo de detecção",
        "Salvaguardas preventivas (SP)",
        "Salvaguardas mitigadoras (SM)",
        "F",
        "Sev S",
        "Sev P",
        "Sev M",
        "Sev I",
        "Risco S",
        "Risco P",
        "Risco M",
        "Risco I",
    )
    conteudo = [
        [_texto_assinatura(cenario.get(campo, "")) for campo in campos]
        for cenario in resultado["cenarios"]
    ]
    serializado = json.dumps(conteudo, ensure_ascii=False, sort_keys=True)
    return hashlib.sha256(serializado.encode("utf-8")).hexdigest()


def documentos_extraidos_identicos(antiga, atualizada):
    return assinatura_conteudo(antiga) == assinatura_conteudo(atualizada)


def _numero(valor):
    achado = re.search(r"\d+", str(valor or ""))
    return int(achado.group()) if achado else 10**9


def _ordenar_cenarios(cenarios):
    return sorted(
        cenarios,
        key=lambda cenario: (
            _numero(cenario.get("Nó")),
            _numero(cenario.get("Cenário")),
            str(cenario.get("ID", "")),
        ),
    )


def _cor_linha_alteracao(linha):
    tipo = str(linha.get("Tipo de alteração", "") or "").casefold()
    if "incluíd" in tipo or "novo" in tipo:
        cor = "#C6EFCE"
    elif "excluíd" in tipo or "removido" in tipo:
        cor = "#FFC7CE"
    else:
        cor = "#FFEB9C"
    return [f"background-color: {cor}"] * len(linha)


STATUS_EXIBICAO = {
    "MANTIDO / ALTERADO": "NOME DO DESVIO MANTIDO",
    "RENOMEADO / ALTERADO": "NOME DO DESVIO ALTERADO",
    "REMOVIDO": "DESVIO REMOVIDO",
    "NOVO": "DESVIO NOVO",
}


arquivos_enviados = apr_antiga is not None and apr_atualizada is not None
pdfs_identicos = (
    arquivos_enviados
    and assinatura_pdf(apr_antiga) == assinatura_pdf(apr_atualizada)
)

if pdfs_identicos:
    st.error("Documento repetido. Por favor, verifique os documentos.")
    for chave in (
        "resultado_antiga",
        "resultado_atualizada",
        "resultado_comparacao",
        "arquivo_excel",
        "nome_excel",
        "assinatura_excel",
        "arquivo_bowtie_individual",
        "arquivo_bowtie_zip",
        "assinatura_bowtie_individual",
        "assinatura_bowtie_zip",
    ):
        st.session_state.pop(chave, None)

if st.button(
    "Extrair cenários das duas APRs",
    type="primary",
    disabled=not arquivos_enviados or pdfs_identicos,
):
    try:
        with st.spinner(
            "Extraindo as tabelas. Em documentos grandes isso pode levar alguns minutos..."
        ):
            resultado_antiga = extrair_documento(apr_antiga)
            resultado_atualizada = extrair_documento(apr_atualizada)

        if documentos_extraidos_identicos(resultado_antiga, resultado_atualizada):
            st.error("Documento repetido. Por favor, verifique os documentos.")
            st.stop()

        st.session_state["resultado_antiga"] = resultado_antiga
        st.session_state["resultado_atualizada"] = resultado_atualizada
        st.session_state.pop("resultado_comparacao", None)
        st.session_state.pop("arquivo_excel", None)
        st.session_state.pop("nome_excel", None)
        st.session_state.pop("assinatura_excel", None)
        st.session_state.pop("arquivo_bowtie_individual", None)
        st.session_state.pop("arquivo_bowtie_zip", None)
        st.session_state.pop("assinatura_bowtie_individual", None)
        st.session_state.pop("assinatura_bowtie_zip", None)
        st.session_state["assinaturas_apr_extraidas"] = (
            assinatura_pdf(apr_antiga), assinatura_pdf(apr_atualizada)
        )
        st.success("Extração concluída.")

    except Exception as erro:
        st.error("Não foi possível extrair os cenários dos documentos.")
        st.code(str(erro))


if (
    "resultado_antiga" in st.session_state
    and "resultado_atualizada" in st.session_state
    and arquivos_enviados
    and st.session_state.get("assinaturas_apr_extraidas")
    == (assinatura_pdf(apr_antiga), assinatura_pdf(apr_atualizada))
):
    antiga = st.session_state["resultado_antiga"]
    atualizada = st.session_state["resultado_atualizada"]

    st.divider()
    st.subheader("Resultado da extração")

    metrica_1, metrica_2, metrica_3, metrica_4 = st.columns(4)
    metrica_1.metric("Cenários da APR antiga", len(antiga["cenarios"]))
    metrica_2.metric("Cenários da APR atualizada", len(atualizada["cenarios"]))
    metrica_3.metric("Páginas da APR antiga", antiga["total_paginas"])
    metrica_4.metric("Páginas da APR atualizada", atualizada["total_paginas"])

    dados_antiga, dados_atualizada = st.columns(2)

    with dados_antiga:
        st.write(f"**Relatório antigo:** {antiga['relatorio'] or 'Não identificado'}")
        st.write(f"**Aprovação:** {antiga['aprovacao'] or 'Não identificada'}")

    with dados_atualizada:
        st.write(
            f"**Relatório atualizado:** "
            f"{atualizada['relatorio'] or 'Não identificado'}"
        )
        st.write(
            f"**Aprovação:** "
            f"{atualizada['aprovacao'] or 'Não identificada'}"
        )

    sem_no = [
        (rotulo, c)
        for rotulo, documento in (("antiga", antiga), ("atualizada", atualizada))
        for c in documento["cenarios"] if c.get("Nó") is None
    ]
    if sem_no:
        st.warning(
            f"{len(sem_no)} cenário(s) sem nó numerado. O título do sistema/"
            "cenário foi usado como referência. Confira as correspondências "
            "marcadas REVISAR no Excel; nenhum número de nó foi criado."
        )

    colunas_visualizacao = [
        "ID",
        "Nó",
        "Sistema",
        "Cenário",
        "Perigo",
        "Causas",
        "Possíveis efeitos",
        "Modo de detecção",
        "Salvaguardas preventivas (SP)",
        "Salvaguardas mitigadoras (SM)",
        "F",
        "Sev S",
        "Sev P",
        "Sev M",
        "Sev I",
        "Risco S",
        "Risco P",
        "Risco M",
        "Risco I",
        "Observações / Recomendações",
        "Página PDF",
    ]

    tabela_antiga = pd.DataFrame(_ordenar_cenarios(antiga["cenarios"]))[
        colunas_visualizacao
    ]
    tabela_atualizada = pd.DataFrame(_ordenar_cenarios(atualizada["cenarios"]))[
        colunas_visualizacao
    ]

    with st.expander("Conferir cenários extraídos dos PDFs", expanded=False):
        aba_antiga, aba_atualizada = st.tabs(
            ["Cenários da APR antiga", "Cenários da APR atualizada"]
        )

        with aba_antiga:
            st.dataframe(
                tabela_antiga,
                width="stretch",
                hide_index=True,
                height=500,
            )

        with aba_atualizada:
            st.dataframe(
                tabela_atualizada,
                width="stretch",
                hide_index=True,
                height=500,
            )

    ids_antiga = [cenario["ID"] for cenario in antiga["cenarios"]]
    ids_atualizada = [cenario["ID"] for cenario in atualizada["cenarios"]]

    if len(ids_antiga) != len(set(ids_antiga)):
        st.warning("A APR antiga possui IDs de cenário repetidos.")

    if len(ids_atualizada) != len(set(ids_atualizada)):
        st.warning("A APR atualizada possui IDs de cenário repetidos.")

    st.divider()
    st.subheader("Comparação entre as revisões")
    st.write(
        "O sistema prioriza o nome do desvio/perigo para relacionar os cenários. "
        "Sistema, trecho, causas, efeitos e equipamentos são usados como apoio. "
        "O número do nó ou do cenário não determina a correspondência."
    )

    if st.button("Comparar os cenários", type="primary"):
        try:
            with st.spinner("Comparando os cenários e identificando alterações..."):
                resultado_comparacao = comparar_revisoes(
                    antiga["cenarios"], atualizada["cenarios"]
                )
            st.session_state["resultado_comparacao"] = resultado_comparacao
            st.session_state.pop("arquivo_excel", None)
            st.session_state.pop("nome_excel", None)
            st.session_state.pop("assinatura_excel", None)
            st.session_state.pop("arquivo_bowtie_individual", None)
            st.session_state.pop("arquivo_bowtie_zip", None)
            st.session_state.pop("assinatura_bowtie_individual", None)
            st.session_state.pop("assinatura_bowtie_zip", None)
            st.success("Comparação concluída.")
        except Exception as erro:
            st.error("Não foi possível comparar os cenários.")
            st.code(str(erro))

    if "resultado_comparacao" in st.session_state:
        comparacao = st.session_state["resultado_comparacao"]
        resumo = comparacao["resumo"]

        aba_comparacao, aba_bowties = st.tabs(
            ["📊 Planilha de comparação", "🟣 BowTies por cenário"]
        )

        with aba_comparacao:
            st.markdown('<div class="area-titulo comparacao">Comparação entre as APRs</div>', unsafe_allow_html=True)
            resumo_1, resumo_2, resumo_3, resumo_4 = st.columns(4)
            resumo_1.metric(
                "Nome do desvio mantido",
                resumo.get("MANTIDO / ALTERADO", 0),
                help=(
                    "Quantidade de cenários encontrados nas duas APRs com o mesmo "
                    "nome de desvio. Outros campos podem ter sido alterados."
                ),
            )
            resumo_2.metric(
                "Nome do desvio alterado",
                resumo.get("RENOMEADO / ALTERADO", 0),
                help=(
                    "Quantidade de cenários correspondentes cujo nome do desvio "
                    "foi modificado entre as revisões."
                ),
            )
            resumo_3.metric(
                "Desvios removidos da APR atual",
                resumo.get("REMOVIDO", 0),
            )
            resumo_4.metric(
                "Desvios novos na APR atual",
                resumo.get("NOVO", 0),
            )

            st.caption(
                "“Nome do desvio mantido” significa que o cenário foi localizado nas "
                "duas APRs com o mesmo nome; causas, efeitos, frequência, risco ou "
                "salvaguardas ainda podem ter mudado. “Nome do desvio alterado” "
                "significa que o cenário foi relacionado pelo conteúdo, mas recebeu "
                "outro nome na revisão atual."
            )

            aba_correspondencias, aba_comparativo, aba_alteracoes = st.tabs(
                ["Correspondências", "Comparativo", "Alterações detectadas"]
            )

            with aba_correspondencias:
                tabela_correspondencias = pd.DataFrame(
                    comparacao["correspondencias"]
                )
                tabela_correspondencias["Status"] = tabela_correspondencias[
                    "Status"
                ].replace(STATUS_EXIBICAO)
                status_disponiveis = tabela_correspondencias["Status"].unique().tolist()
                status_selecionados = st.multiselect(
                    "Filtrar por status",
                    status_disponiveis,
                    default=status_disponiveis,
                )
                tabela_filtrada = tabela_correspondencias[
                    tabela_correspondencias["Status"].isin(status_selecionados)
                ]
                st.dataframe(
                    tabela_filtrada,
                    width="stretch",
                    hide_index=True,
                    height=520,
                )

            with aba_comparativo:
                tabela_comparativo = pd.DataFrame(comparacao["comparativo"])
                tabela_comparativo["Status"] = tabela_comparativo["Status"].replace(
                    STATUS_EXIBICAO
                )
                st.dataframe(
                    tabela_comparativo,
                    width="stretch",
                    hide_index=True,
                    height=520,
                )

            with aba_alteracoes:
                tabela_alteracoes = pd.DataFrame(comparacao["alteracoes"])
                tipos_disponiveis = sorted(
                    tabela_alteracoes["Tipo de alteração"].unique().tolist()
                )
                tipos_selecionados = st.multiselect(
                    "Filtrar por tipo de alteração",
                    tipos_disponiveis,
                    default=tipos_disponiveis,
                )
                alteracoes_filtradas = tabela_alteracoes[
                    tabela_alteracoes["Tipo de alteração"].isin(tipos_selecionados)
                ]
                st.dataframe(
                    alteracoes_filtradas.style.apply(_cor_linha_alteracao, axis=1),
                    width="stretch",
                    hide_index=True,
                    height=520,
                )

            st.divider()
            st.subheader("Gerar arquivo Excel")
            st.write(
                "O arquivo reúne o resumo, as duas APRs estruturadas, o comparativo, "
                "as alterações e as abas de enquadramento dos candidatos Bow Tie, "
                "seguindo o modelo oficial. Todas as planilhas são entregues no "
                "formato Excel (.xlsx)."
            )

            assinatura_excel = (
                assinatura_pdf(apr_antiga), assinatura_pdf(apr_atualizada)
            )
            if st.session_state.get("assinatura_excel") != assinatura_excel:
                try:
                    with st.spinner("Montando e formatando o arquivo Excel..."):
                        arquivo_excel = gerar_excel(antiga, atualizada, comparacao)
                    st.session_state["arquivo_excel"] = arquivo_excel
                    st.session_state["nome_excel"] = nome_arquivo_excel(
                        antiga, atualizada
                    )
                    st.session_state["assinatura_excel"] = assinatura_excel
                except Exception as erro:
                    st.session_state.pop("arquivo_excel", None)
                    st.error("Não foi possível montar o arquivo Excel.")
                    st.code(str(erro))

            if ("arquivo_excel" in st.session_state
                    and st.session_state.get("assinatura_excel") == assinatura_excel):
                st.download_button(
                    "Gerar e baixar comparação em Excel (.xlsx)",
                    data=st.session_state["arquivo_excel"],
                    file_name=st.session_state["nome_excel"],
                    mime=(
                        "application/vnd.openxmlformats-officedocument."
                        "spreadsheetml.sheet"
                    ),
                    type="primary",
                )


        with aba_bowties:
            st.markdown('<div class="area-titulo bowtie">BowTies por cenário</div>', unsafe_allow_html=True)
            bowtie_1, bowtie_2, bowtie_3, bowtie_4 = st.columns(4)
            bowtie_1.metric(
                "Candidatos Bow Tie na APR antiga",
                resumo.get("CANDIDATOS BOW TIE ANTIGA", 0),
            )
            bowtie_2.metric(
                "Candidatos Bow Tie na APR atualizada",
                resumo.get("CANDIDATOS BOW TIE ATUALIZADA", 0),
            )
            bowtie_3.metric(
                "Novos candidatos",
                resumo.get("NOVOS CANDIDATOS BOW TIE", 0),
            )
            bowtie_4.metric(
                "Deixaram de ser candidatos",
                resumo.get("DEIXARAM DE SER CANDIDATOS BOW TIE", 0),
            )

            st.caption(
                "Critério aplicado: cenário com severidade IV ou V em Segurança, "
                "Patrimônio ou Meio Ambiente. Para Gestão Dinâmica de Barreiras, "
                "o Guia Bow Tie rev.7 também inclui Imagem IV/V."
            )

            st.info(
                f"Resultados marcados como REVISAR: "
                f"{resumo.get('CORRESPONDÊNCIAS A REVISAR', 0)}. "
                "Eles serão mantidos no Excel, com o motivo da revisão indicado."
            )

            aba_bowtie, aba_previa_bowtie = st.tabs(
                ["Candidatos BowTie", "Prévia BowTie"]
            )
            with aba_bowtie:
                tabela_bowtie = pd.DataFrame(comparacao["evolucao_bowtie"])
                situacoes_disponiveis = tabela_bowtie[
                    "Situação Bow Tie"
                ].unique().tolist()
                situacoes_padrao = [
                    situacao
                    for situacao in situacoes_disponiveis
                    if situacao != "NÃO CANDIDATO"
                ]
                situacoes_selecionadas = st.multiselect(
                    "Filtrar por situação Bow Tie",
                    situacoes_disponiveis,
                    default=situacoes_padrao,
                )
                bowtie_filtrado = tabela_bowtie[
                    tabela_bowtie["Situação Bow Tie"].isin(situacoes_selecionadas)
                ]
                st.dataframe(
                    bowtie_filtrado,
                    width="stretch",
                    hide_index=True,
                    height=520,
                )

            with aba_previa_bowtie:
                st.write("Selecione o nó ou o título do sistema e depois o desvio da prévia.")
                mostrar_todos = st.checkbox(
                    "Mostrar também desvios não candidatos",
                    value=False,
                    key="mostrar_todos_previa_bowtie",
                    help=(
                        "Desmarcado: apresenta apenas cenários com severidade IV ou V "
                        "em Segurança, Patrimônio ou Meio Ambiente."
                    ),
                )

                cenarios_previa = _ordenar_cenarios(atualizada["cenarios"])
                if not mostrar_todos:
                    cenarios_previa = [
                        cenario
                        for cenario in cenarios_previa
                        if candidato_bowtie(cenario)
                    ]

                if not cenarios_previa:
                    st.warning(
                        "Nenhum cenário atende ao critério de candidato a Bow Tie "
                        "na APR atualizada."
                    )
                else:
                    nos_disponiveis = list(dict.fromkeys(
                        (cenario["Nó"], cenario.get("Sistema", "") if cenario["Nó"] is None else "")
                        for cenario in cenarios_previa
                    ))
                    sistemas_por_no = {}
                    for no in nos_disponiveis:
                        sistemas = list(
                            dict.fromkeys(
                                str(cenario.get("Sistema", "") or "")
                                for cenario in cenarios_previa
                                if (cenario["Nó"], cenario.get("Sistema", "") if cenario["Nó"] is None else "") == no
                            )
                        )
                        sistemas_por_no[no] = " / ".join(
                            sistema for sistema in sistemas if sistema
                        )

                    coluna_no, coluna_desvio = st.columns([1, 2])
                    with coluna_no:
                        if st.session_state.get("no_previa_bowtie") not in nos_disponiveis:
                            st.session_state.pop("no_previa_bowtie", None)
                        no_selecionado = st.selectbox(
                            "Nó / título",
                            nos_disponiveis,
                            format_func=lambda no: (
                                f"Nó {no[0]} — {sistemas_por_no.get(no, '')}"
                                if no[0] is not None else
                                f"Sem nó numerado — {sistemas_por_no.get(no, '') or 'Título não identificado'}"
                            ),
                            key="no_previa_bowtie",
                        )

                    cenarios_do_no = [
                        cenario
                        for cenario in cenarios_previa
                        if (cenario["Nó"], cenario.get("Sistema", "") if cenario["Nó"] is None else "") == no_selecionado
                    ]
                    cenarios_por_id = {
                        cenario["ID"]: cenario for cenario in cenarios_do_no
                    }

                    with coluna_desvio:
                        id_selecionado = st.selectbox(
                            "Desvio / evento topo",
                            list(cenarios_por_id),
                            format_func=lambda identificador: (
                                f"{identificador} — "
                                f"{str(cenarios_por_id[identificador].get('Perigo', '')).replace(chr(10), ' ')}"
                            ),
                            key=f"desvio_previa_bowtie_{no_selecionado}",
                        )

                    cenario_selecionado = cenarios_por_id[id_selecionado]
                    inventario_cenario = inventariar_salvaguardas_bowtie(
                        [cenario_selecionado],
                        "APR atualizada",
                    )
                    html_previa = montar_html_bowtie(
                        cenario_selecionado,
                        inventario_cenario,
                    )
                    altura_previa = altura_previa_bowtie(
                        cenario_selecionado,
                        inventario_cenario,
                    )
                    components.html(
                        html_previa,
                        height=altura_previa,
                        scrolling=True,
                    )

            st.divider()
            st.subheader("Gerar ou atualizar BowTies por cenário")
            st.write(
                "Cada cenário da APR atualizada gera um arquivo .xlsx no layout "
                "do modelo NÓ_1. Ao atualizar um BowTie .xlsm existente, o arquivo "
                "gerado continua .xlsm e conserva suas macros."
            )
            incluir_todos = st.checkbox(
                "Incluir também cenários que não são candidatos a BowTie",
                value=False,
                key="incluir_todos_bowties",
            )
            cenarios_bowtie = [
                c for c in _ordenar_cenarios(atualizada["cenarios"])
                if incluir_todos or candidato_bowtie(c)
            ]
            if not cenarios_bowtie:
                st.warning("A APR atualizada não contém cenários para esta seleção.")
            else:
                opcoes = list(range(len(cenarios_bowtie)))
                indice = st.selectbox(
                    "Escolha o cenário para baixar ou atualizar",
                    opcoes,
                    format_func=lambda i: (
                        f"{('Nó ' + str(cenarios_bowtie[i]['Nó'])) if cenarios_bowtie[i].get('Nó') is not None else ('Sem nó — ' + str(cenarios_bowtie[i].get('Sistema') or 'título não identificado'))} | "
                        f"{cenarios_bowtie[i].get('ID', '')} | "
                        f"{str(cenarios_bowtie[i].get('Perigo', '')).replace(chr(10), ' ')}"
                    ),
                    key="cenario_para_excel_bowtie",
                )
                cenario_escolhido = cenarios_bowtie[indice]
                st.caption(
                    f"{len(cenarios_bowtie)} cenário(s) disponíveis. "
                    "Modos de detecção não entram no BowTie. "
                    "Os códigos SM2, SM7, SM8 e SM10 vão para TAG. "
                    "Dados técnicos que não aparecem nas APRs permanecem em branco. "
                    "Confira a classificação automática das barreiras antes de usar o arquivo."
                )
                bowtie_existente = st.file_uploader(
                    "Atualizar um BowTie com macros (opcional): envie o .xlsm do cenário selecionado",
                    type=["xlsm"],
                    key="bowtie_existente",
                    help="Ao enviar um arquivo, os dados preenchidos anteriormente são preservados. "
                         "O evento topo e o sistema devem corresponder ao cenário nas APRs.",
                )

                antigo_por_id = {c["ID"]: c for c in antiga["cenarios"]}
                pares = [
                    p for p in comparacao["correspondencias"]
                    if p.get("ID atualizada") == cenario_escolhido["ID"]
                    and p.get("ID antiga") in antigo_por_id
                ]
                par = pares[0] if len(pares) == 1 else None
                if bowtie_existente is not None:
                    if not par:
                        st.warning(
                            "Não foi localizado um único cenário correspondente na APR antiga. "
                            "A atualização deste BowTie precisa de conferência humana."
                        )
                    elif par.get("Validação") == "REVISAR":
                        st.warning(
                            "Correspondência marcada como REVISAR: "
                            + str(par.get("Motivo da revisão") or "confira o par de cenários")
                        )

                dados_existentes = bowtie_existente.getvalue() if bowtie_existente else None
                assinatura_selecao = (
                    assinatura_pdf(apr_antiga), assinatura_pdf(apr_atualizada),
                    cenario_escolhido["ID"],
                    hashlib.sha256(dados_existentes).hexdigest() if dados_existentes else "",
                )
                if st.session_state.get("assinatura_bowtie_individual") != assinatura_selecao:
                    try:
                        with st.spinner("Preenchendo o modelo Excel com a APR atualizada..."):
                            arquivo, alertas = gerar_bowtie(
                                cenario_escolhido,
                                atualizada,
                                modelo=dados_existentes,
                                cenario_antigo=antigo_por_id[par["ID antiga"]]
                                if bowtie_existente is not None and par else None,
                            )
                        st.session_state["arquivo_bowtie_individual"] = arquivo
                        st.session_state["nome_bowtie_individual"] = nome_bowtie(
                            cenario_escolhido, atualizado=bowtie_existente is not None
                        )
                        st.session_state["alertas_bowtie_individual"] = alertas
                        st.session_state.pop("erro_bowtie_individual", None)
                    except (ValueError, OSError, zipfile.BadZipFile) as erro:
                        st.session_state.pop("arquivo_bowtie_individual", None)
                        st.session_state["erro_bowtie_individual"] = str(erro)
                    st.session_state["assinatura_bowtie_individual"] = assinatura_selecao

                if st.session_state.get("erro_bowtie_individual"):
                    st.error(st.session_state["erro_bowtie_individual"])
                if (st.session_state.get("arquivo_bowtie_individual") is not None
                        and st.session_state.get("assinatura_bowtie_individual") == assinatura_selecao):
                    for aviso in st.session_state.get("alertas_bowtie_individual", []):
                        st.warning(aviso)
                    st.download_button(
                        "Gerar e baixar este BowTie (Excel)",
                        data=st.session_state["arquivo_bowtie_individual"],
                        file_name=st.session_state["nome_bowtie_individual"],
                        mime=("application/vnd.ms-excel.sheet.macroEnabled.12"
                              if bowtie_existente is not None
                              else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
                        key="download_bowtie_individual",
                    )

                st.caption(
                    "O download de todos gera novos BowTies .xlsx a partir da APR atualizada. "
                    "Para atualizar um BowTie já preenchido, use o envio individual acima."
                )
                assinatura_zip = (assinatura_pdf(apr_atualizada), incluir_todos)
                if st.session_state.get("assinatura_bowtie_zip") != assinatura_zip:
                    try:
                        with st.spinner("Gerando um arquivo Excel para cada cenário..."):
                            memoria = io.BytesIO()
                            revisoes = []
                            with zipfile.ZipFile(memoria, "w", compression=zipfile.ZIP_DEFLATED) as pacote:
                                nomes_usados = set()
                                for c in cenarios_bowtie:
                                    arquivo, avisos = gerar_bowtie(c, atualizada)
                                    nome = nome_bowtie(c)
                                    if nome in nomes_usados:
                                        raise ValueError(
                                            f"Há mais de um cenário com o nome {nome}. "
                                            "Confira os identificadores antes de baixar todos."
                                        )
                                    nomes_usados.add(nome)
                                    pacote.writestr(nome, arquivo)
                                    if avisos:
                                        revisoes.append(f"{nome}: " + " | ".join(avisos))
                            st.session_state["arquivo_bowtie_zip"] = memoria.getvalue()
                            st.session_state["revisoes_bowtie_zip"] = revisoes
                        st.session_state.pop("erro_bowtie_zip", None)
                    except (ValueError, OSError, zipfile.BadZipFile) as erro:
                        st.session_state.pop("arquivo_bowtie_zip", None)
                        st.session_state["erro_bowtie_zip"] = str(erro)
                    st.session_state["assinatura_bowtie_zip"] = assinatura_zip

                if st.session_state.get("erro_bowtie_zip"):
                    st.error(st.session_state["erro_bowtie_zip"])
                if (st.session_state.get("arquivo_bowtie_zip") is not None
                        and st.session_state.get("assinatura_bowtie_zip")
                        == assinatura_zip):
                    st.download_button(
                        "Gerar e baixar todos os BowTies (.zip)",
                        data=st.session_state["arquivo_bowtie_zip"],
                        file_name="BowTies_APR_atualizada.zip",
                        mime="application/zip",
                        key="download_bowties_zip",
                    )
                    with st.expander("Avisos para conferência dos BowTies gerados"):
                        for aviso in st.session_state.get("revisoes_bowtie_zip", []):
                            st.write(aviso)
