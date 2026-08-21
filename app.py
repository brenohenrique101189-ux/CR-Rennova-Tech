"""
app.py — Contas a Receber Rennova Tech: gerador de apresentação

Interface web (Streamlit) para:
  1. Enviar a planilha de Contas a Receber (.xlsx)
  2. Baixar a apresentação executiva atualizada (.pptx)
  3. Baixar o relatório de inconsistências a corrigir (.pptx)

Como rodar localmente:
    pip install -r requirements.txt
    streamlit run app.py
"""
import traceback
from datetime import datetime

import streamlit as st

from data_processing import process
from pptx_builder import build_main_pptx, build_errors_pptx

st.set_page_config(
    page_title="Contas a Receber — Rennova Tech",
    page_icon="📊",
    layout="centered",
)

# ------------------------------------------------------------------ estilo
st.markdown(
    """
    <style>
    .main .block-container { max-width: 780px; }
    .stDownloadButton button { width: 100%; }
    </style>
    """,
    unsafe_allow_html=True,
)

st.title("📊 Contas a Receber — Rennova Tech")
st.caption("Envie a planilha atualizada e gere os dois PowerPoints em segundos.")

st.divider()

uploaded_file = st.file_uploader(
    "Planilha de Contas a Receber (.xlsx)",
    type=["xlsx"],
    help="A mesma base padrão, com cabeçalho na 3ª linha e as 26 colunas usuais "
         "(Código, Nome da conta, ..., OBS.).",
)

if uploaded_file is None:
    st.info("Envie um arquivo .xlsx para começar.")
    st.stop()

# ------------------------------------------------------------------ processamento
with st.spinner("Lendo e processando a planilha..."):
    try:
        metrics, issues = process(uploaded_file)
    except Exception as e:
        st.error(f"Não foi possível processar o arquivo: {e}")
        with st.expander("Detalhes técnicos"):
            st.code(traceback.format_exc())
        st.stop()

st.success("Planilha processada com sucesso!")

# ------------------------------------------------------------------ resumo em tela
st.subheader("Resumo rápido")

c1, c2, c3 = st.columns(3)
c1.metric("Contratos (AR)", f"{metrics['total_ar_contratos']:,}".replace(",", "."))
c2.metric("Saldo em aberto", f"R$ {metrics['saldo_aberto']:,.2f}".replace(",", "§").replace(".", ",").replace("§", "."))
c3.metric("% Inadimplência", f"{metrics['pct_inadimplencia']:.2f}%".replace(".", ","))

c4, c5, c6 = st.columns(3)
c4.metric("Saldo a vencer", f"R$ {metrics['saldo_a_vencer']:,.0f}".replace(",", "."))
c5.metric("Saldo vencido", f"R$ {metrics['saldo_vencido']:,.0f}".replace(",", "."))
c6.metric("Data-base", metrics["data_base"])

n_issues = (
    len(issues["duplicados"]["contratos"])
    + len(issues["buracos_parcela"]["contratos"])
    + (1 if issues["pago_sem_baixa"]["linhas"] else 0)
    + len(issues["cobranca_incompleta"]["contratos"])
    + len(set(issues["contrato_multi_cliente"]["por_nome"] + issues["contrato_multi_cliente"]["por_codigo"]))
    + len(issues["valor_texto"]["linhas"])
)
if n_issues:
    st.warning(f"Foram identificados pontos de atenção na base — veja o relatório de erros para o detalhamento.")
else:
    st.success("Nenhuma inconsistência relevante identificada nesta base.")

st.divider()

# ------------------------------------------------------------------ geração dos pptx
with st.spinner("Montando as apresentações..."):
    main_pptx = build_main_pptx(metrics)
    errors_pptx = build_errors_pptx(issues, metrics)

timestamp = datetime.now().strftime("%Y%m%d")

st.subheader("Downloads")

col_a, col_b = st.columns(2)
with col_a:
    st.download_button(
        label="⬇️ Apresentação atualizada (.pptx)",
        data=main_pptx,
        file_name=f"Apresentacao_AR_RennovaTech_{timestamp}.pptx",
        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        use_container_width=True,
    )
with col_b:
    st.download_button(
        label="⬇️ Relatório de erros (.pptx)",
        data=errors_pptx,
        file_name=f"Relatorio_Erros_AR_RennovaTech_{timestamp}.pptx",
        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        use_container_width=True,
    )

st.caption(
    "A apresentação principal cobre apenas o Contas a Receber (contratos Ativo, Bloqueado e Distrato) — "
    "Projeto Hitech e Equipamento Não Faturado ficam de fora, conforme definido. "
    "O relatório de erros lista as inconsistências encontradas na base enviada, com sugestão de correção."
)
