from datetime import datetime
from pathlib import Path
import pandas as pd
import streamlit as st

from leitor_fotos import ler_foto_separacao
from motor_omie import (
    LIMIAR_SIMILARIDADE_NOME,
    carregar_base_consolidada,
    gerar_omie_de_fotos,
    montar_pacote_zip,
    processar_lote_pedidos,
)
st.set_page_config(
    page_title="Gerador de Pedidos Omie | Eurobrasil & Eurofoods",
    page_icon="📦",
    layout="wide",
)

PASTA_BASE = Path(__file__).parent / "base"
PASTA_BASE.mkdir(exist_ok=True)
CAMINHO_BASE = PASTA_BASE / "BASE_OMIE_RMR_ATUALIZADA_FINAL.xlsx"
CAMINHO_TEMPLATE = PASTA_BASE / "Omie_Pedido_Venda_v1_3_9.xlsx"

# Estilo visual limpo e corporativo
st.markdown(
    """
    <style>
    .stApp { background-color: #F1F5F9; }
    .top-banner {
        background: #0F172A;
        padding: 1.1rem 1.5rem;
        border-radius: 12px;
        margin-bottom: 1.2rem;
        color: #FFFFFF;
    }
    .top-banner h1 { font-size: 1.35rem; margin: 0; font-weight: 700; color: #FFFFFF; }
    .top-banner p { font-size: 0.88rem; margin: 0.25rem 0 0 0; color: #94A3B8; }
    .kpi-card {
        background: #FFFFFF;
        border: 1px solid #CBD5E1;
        border-radius: 10px;
        padding: 0.9rem 1.1rem;
    }
    .kpi-label { font-size: 0.8rem; color: #64748B; margin-bottom: 0.2rem; }
    .kpi-val { font-size: 1.35rem; font-weight: 700; color: #0F172A; }
    .kpi-sub { font-size: 0.78rem; color: #475569; margin-top: 0.15rem; }
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown(
    """
    <div class="top-banner">
        <h1>EUROBRASIL & EUROFOODS  |  Gerador de Pedidos Omie</h1>
        <p>Automação semanal de pedidos • Base consolidada integrada • Pronto para importação</p>
    </div>
    """,
    unsafe_allow_html=True,
)


@st.cache_resource
def obter_base_em_memoria(mtime_base: float):
    return carregar_base_consolidada(CAMINHO_BASE)


if not CAMINHO_BASE.exists() or not CAMINHO_TEMPLATE.exists():
    st.error(
        "Arquivos obrigatórios não encontrados na pasta `base/`. "
        "Verifique se `BASE_OMIE_RMR_ATUALIZADA_FINAL.xlsx` e `Omie_Pedido_Venda_v1_3_9.xlsx` estão lá."
    )
    st.stop()

base_dados = obter_base_em_memoria(CAMINHO_BASE.stat().st_mtime)

aba_pedidos, aba_fotos, aba_base = st.tabs([
    "1. Pedidos (.xlsx)",
    "2. Fotos (Secos - Estoque)",
    "Base & Regras",
])

# ==============================================================================
# ABA 1: PEDIDOS SEMANAIS (.XLSX)
# ==============================================================================
with aba_pedidos:
    with st.container(border=True):
        st.subheader("Passo 1 — Importar planilhas semanais das lojas")
        st.caption(
            "Arraste os arquivos .xlsx das lojas (incluindo pedidos de boleria como SETUBAL). "
            "A base de produtos, lojas e o template Omie já estão carregados no sistema."
        )

        col_up, col_cfg = st.columns([3, 1])
        with col_up:
            arquivos_upload = st.file_uploader(
                "Selecione as planilhas de pedido (.xlsx)",
                type=["xlsx"],
                accept_multiple_files=True,
                label_visibility="collapsed",
            )
        with col_cfg:
            data_fat = st.date_input(
                "Previsão de Faturamento",
                value=datetime.now(),
                format="DD/MM/YYYY",
            )
            btn_processar = st.button(
                "Gerar Planilhas Omie",
                type="primary",
                use_container_width=True,
                disabled=not arquivos_upload,
            )

    if btn_processar and arquivos_upload:
        with st.spinner("Processando pedidos, cruzando códigos e aplicando regras..."):
            gerados, pends = processar_lote_pedidos(
                arquivos_enviados=arquivos_upload,
                base_dados=base_dados,
                caminho_template=CAMINHO_TEMPLATE,
                data_faturamento=data_fat.strftime("%d/%m/%Y"),
                limiar_similaridade=LIMIAR_SIMILARIDADE_NOME,
            )
            st.session_state["gerados"] = gerados
            st.session_state["pendencias"] = pends

    if "gerados" in st.session_state:
        gerados = st.session_state["gerados"]
        pendencias = st.session_state["pendencias"]

        total_valor = sum(g["total"] for g in gerados)
        qtd_eurofoods = sum(1 for g in gerados if g["empresa"] == "EUROFOODS")
        qtd_eurobrasil = sum(1 for g in gerados if g["empresa"] == "EUROBRASIL")

        # KPIs
        k1, k2, k3, k4 = st.columns(4)
        with k1:
            st.markdown(
                f'<div class="kpi-card"><div class="kpi-label">Arquivos Omie Gerados</div>'
                f'<div class="kpi-val">{len(gerados)} planilhas</div>'
                f'<div class="kpi-sub">{qtd_eurobrasil} Eurobrasil • {qtd_eurofoods} Eurofoods</div></div>',
                unsafe_allow_html=True,
            )
        with k2:
            st.markdown(
                f'<div class="kpi-card"><div class="kpi-label">Valor Total Processado</div>'
                f'<div class="kpi-val" style="color:#15803D;">R$ {total_valor:,.2f}</div>'
                f'<div class="kpi-sub">Parcelas 21/28 e faixas aplicadas</div></div>',
                unsafe_allow_html=True,
            )
        with k3:
            st.markdown(
                '<div class="kpi-card"><div class="kpi-label">Locais de Estoque</div>'
                '<div class="kpi-val" style="color:#0369A1;">03 / 04 / PADRAO</div>'
                '<div class="kpi-sub">Eurofoods CXS vs. UNID • Secos Padrão</div></div>',
                unsafe_allow_html=True,
            )
        with k4:
            cor_pend = "#B45309" if pendencias else "#15803D"
            st.markdown(
                f'<div class="kpi-card"><div class="kpi-label">Pendências / Atenção</div>'
                f'<div class="kpi-val" style="color:{cor_pend};">{len(pendencias)} itens</div>'
                f'<div class="kpi-sub">Bloqueados para conferência segura</div></div>',
                unsafe_allow_html=True,
            )

        st.write("")
        col_lista, col_dir = st.columns([2.2, 1])

        with col_lista:
            with st.container(border=True):
                st.subheader("Arquivos Prontos para Importar no Omie")
                st.caption("Use os menus suspensos abaixo para filtrar por rota, empresa ou tipo de carga.")

                rotas_disponiveis = sorted({g["rota"] for g in gerados})
                f1, f2, f3 = st.columns(3)
                with f1:
                    filtro_rota = st.selectbox(
                        "Rota",
                        options=["Todas as rotas"] + rotas_disponiveis,
                    )
                with f2:
                    filtro_empresa = st.selectbox(
                        "Empresa",
                        options=["Todas as empresas", "EUROBRASIL", "EUROFOODS"],
                    )
                with f3:
                    filtro_carga = st.selectbox(
                        "Carga",
                        options=["Secos e Gelados", "SECOS", "GELADOS"],
                    )

                filtrados = [
                    g for g in gerados
                    if (filtro_rota == "Todas as rotas" or g["rota"] == filtro_rota)
                    and (filtro_empresa == "Todas as empresas" or g["empresa"] == filtro_empresa)
                    and (filtro_carga == "Secos e Gelados" or g["carga"] == filtro_carga)
                ]

                if filtrados:
                    df_exib = pd.DataFrame([
                        {
                            "Arquivo Gerado": g["arquivo"],
                            "Rota": g["rota"],
                            "Empresa": g["empresa"],
                            "Carga": g["carga"],
                            "Parcela": g["parcela"],
                            "Itens": g["itens"],
                            "Total (R$)": f"R$ {g['total']:,.2f}",
                        }
                        for g in filtrados
                    ])

                    def destacar_empresa(val):
                        if val == "EUROFOODS":
                            return "background-color: #FCE7F3; color: #9D174D; font-weight: 600;"
                        if val == "EUROBRASIL":
                            return "background-color: #E0F2FE; color: #075985; font-weight: 600;"
                        return ""

                    st.dataframe(
                        df_exib.style.map(destacar_empresa, subset=["Empresa"]),
                        use_container_width=True,
                        hide_index=True,
                    )
                else:
                    st.info("Nenhum arquivo corresponde aos filtros selecionados.")

        with col_dir:
            with st.container(border=True):
                st.subheader("Baixar Planilhas Filtradas")
                st.caption(
                    f"Exporta os {len(filtrados)} arquivo(s) visíveis no filtro atual "
                    "em um único pacote .ZIP."
                )
                if filtrados:
                    pacote_zip = montar_pacote_zip(filtrados, pendencias)
                    sufixo_rota = (
                        f"_{filtro_rota.replace(' ', '_')}"
                        if filtro_rota != "Todas as rotas"
                        else ""
                    )
                    st.download_button(
                        label=f"Baixar Selecionadas (.ZIP) — {len(filtrados)} Arquivo(s)",
                        data=pacote_zip,
                        file_name=f"Pedidos_Omie{sufixo_rota}_{datetime.now().strftime('%d%m_%H%M')}.zip",
                        mime="application/zip",
                        type="primary",
                        use_container_width=True,
                    )

            with st.container(border=True):
                st.subheader(f"Pendências ({len(pendencias)})")
                if pendencias:
                    st.warning("Itens abaixo foram bloqueados para evitar erro no Omie:")
                    df_p = pd.DataFrame(pendencias)
                    st.dataframe(df_p, use_container_width=True, hide_index=True)
                else:
                    st.success("Nenhum item bloqueado neste lote!")

# ==============================================================================
# ABA 2: FOTOS DOS SECOS (PRÓXIMA ETAPA)
# ==============================================================================
# ==============================================================================
# ABA 2: FOTOS DOS SECOS (ESTOQUE EUROBRASIL)
# ==============================================================================
with aba_fotos:
    with st.container(border=True):
        st.subheader("Passo 1 — Enviar fotos das folhas de separação (Secos)")
        st.caption(
            "O sistema lê cada foto, identifica traço/OK (SEPARADO) vs. F (FALTA) e cruza "
            "automaticamente com a base consolidada e o template Omie."
        )

        c_api, c_data = st.columns([2.5, 1])
        with c_api:
            api_key = st.text_input(
                "Chave da API do Gemini (GEMINI_API_KEY)",
                type="password",
                help="Crie gratuitamente no Google AI Studio (aistudio.google.com). Pode ser salva depois em variável de ambiente.",
            )
        with c_data:
            data_fat_foto = st.date_input(
                "Previsão de Faturamento (Secos)",
                value=datetime.now(),
                format="DD/MM/YYYY",
                key="data_fat_foto",
            )

        fotos_upload = st.file_uploader(
            "Arraste as fotos (.jpg, .jpeg, .png) das folhas marcadas pelo estoque",
            type=["jpg", "jpeg", "png"],
            accept_multiple_files=True,
            key="upload_fotos_secos",
        )

        btn_ler_fotos = st.button(
            "Ler Fotos e Conferir Itens",
            type="primary",
            disabled=not (fotos_upload and api_key),
        )

    if btn_ler_fotos and fotos_upload and api_key:
        linhas_lidas = []
        progresso = st.progress(0, text="Iniciando leitura das fotos...")
        for idx, foto in enumerate(fotos_upload):
            progresso.progress(
                (idx) / len(fotos_upload),
                text=f"Lendo foto {idx + 1} de {len(fotos_upload)}: {foto.name}...",
            )
            resultado = ler_foto_separacao(
                imagem_bytes=foto.getvalue(),
                mime_type=foto.type or "image/jpeg",
                api_key=api_key,
            )
            loja_nome = resultado.get("loja", foto.name)
            rota_nome = resultado.get("rota", "")
            for it in resultado.get("itens", []):
                linhas_lidas.append({
                    "loja": loja_nome,
                    "rota": rota_nome,
                    "cod_euro": it["cod_euro"],
                    "produto": it["produto"],
                    "quantidade": it["quantidade"],
                    "status": it["status"],
                })
        progresso.progress(1.0, text="Leitura concluída!")
        st.session_state["df_fotos_lidas"] = pd.DataFrame(linhas_lidas)

    if "df_fotos_lidas" in st.session_state and not st.session_state["df_fotos_lidas"].empty:
        with st.container(border=True):
            st.subheader("Passo 2 — Conferir leitura antes de gerar as planilhas Omie")
            st.caption(
                "Você pode corrigir qualquer status ('SEPARADO', 'FALTA' ou 'DUVIDOSO') ou quantidade "
                "diretamente na tabela abaixo."
            )
            df_editado = st.data_editor(
                st.session_state["df_fotos_lidas"],
                use_container_width=True,
                hide_index=True,
                num_rows="dynamic",
                column_config={
                    "status": st.column_config.SelectboxColumn(
                        "Status",
                        options=["SEPARADO", "FALTA", "DUVIDOSO"],
                        required=True,
                    ),
                },
            )

            if st.button("Gerar Planilhas Omie dos Itens SEPARADOS", type="primary"):
                with st.spinner("Cruzando itens separados com a BASE_OMIE_RMR e gerando planilhas..."):
                    gerados_f, pends_f = gerar_omie_de_fotos(
                        df_itens_confirmados=df_editado,
                        base_dados=base_dados,
                        caminho_template=CAMINHO_TEMPLATE,
                        data_faturamento=data_fat_foto.strftime("%d/%m/%Y"),
                    )
                    st.session_state["gerados_fotos"] = gerados_f
                    st.session_state["pendencias_fotos"] = pends_f

    if "gerados_fotos" in st.session_state:
        gerados_f = st.session_state["gerados_fotos"]
        pends_f = st.session_state["pendencias_fotos"]

        with st.container(border=True):
            st.subheader(f"Arquivos Prontos para Importar no Omie ({len(gerados_f)})")
            if gerados_f:
                df_res_f = pd.DataFrame([
                    {
                        "Arquivo Gerado": g["arquivo"],
                        "Rota": g["rota"],
                        "Empresa": g["empresa"],
                        "Parcela": g["parcela"],
                        "Itens": g["itens"],
                        "Total (R$)": f"R$ {g['total']:,.2f}",
                    }
                    for g in gerados_f
                ])
                st.dataframe(df_res_f, use_container_width=True, hide_index=True)

                pacote_zip_f = montar_pacote_zip(gerados_f, pends_f)
                st.download_button(
                    label=f"Baixar Planilhas de Secos (.ZIP) — {len(gerados_f)} Arquivo(s)",
                    data=pacote_zip_f,
                    file_name=f"Pedidos_Omie_SECOS_FOTOS_{datetime.now().strftime('%d%m_%H%M')}.zip",
                    mime="application/zip",
                    type="primary",
                    use_container_width=True,
                )
            else:
                st.warning("Nenhum arquivo foi gerado — confira as pendências abaixo.")

            if pends_f:
                st.divider()
                st.markdown(f"**Faltas (`F`) e Pendências registradas ({len(pends_f)})**")
                st.dataframe(pd.DataFrame(pends_f), use_container_width=True, hide_index=True)
# ==============================================================================
# ABA 3: MANUTENÇÃO DA BASE E REGRAS
# ==============================================================================
with aba_base:
    with st.container(border=True):
        st.subheader("Status da Base Consolidada Ativa")
        c1, c2, c3 = st.columns(3)
        c1.metric("Lojas Ativas", len(base_dados["lojas"]))
        c2.metric("Produtos Ativos", base_dados["total_produtos_ativos"])
        c3.metric("Chaves Boleria Indexadas", len(base_dados["indice_boleria"]))

        st.divider()
        st.markdown("**Atualizar Base Consolidada (uso administrativo)**")
        nova_base = st.file_uploader(
            "Subir nova versão de BASE_OMIE_RMR_ATUALIZADA_FINAL.xlsx",
            type=["xlsx"],
            key="upload_nova_base",
        )
        if nova_base and st.button("Salvar Nova Base no Sistema"):
            CAMINHO_BASE.write_bytes(nova_base.getvalue())
            st.cache_resource.clear()
            st.success("Base atualizada com sucesso! Recarregando regras...")
            st.rerun()