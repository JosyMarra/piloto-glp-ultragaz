# ==============================================================================
# DASHBOARD INTERATIVO: PILOTO ROTEIRIZAÇÃO B2B & CARTEIRA FARMER (ULTRAGAZ)
# Autora: Joselina de Almeida Marra
# Regional: Base Araçatuba & Carteira São José do Rio Preto
# ==============================================================================

import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go

# 1. Configuração da Página (Layout Wide e Identidade Visual Ultragaz)
st.set_page_config(
    page_title="Piloto Roteirização & Carteira Farmer | Ultragaz",
    page_icon="🔥",
    layout="wide"
)

# Estilo CSS customizado para cartões e cabeçalho
st.markdown("""
<style>
    .main-header {
        background: linear-gradient(90deg, #00338D 0%, #0052CC 100%);
        padding: 20px 25px;
        border-radius: 10px;
        border-bottom: 5px solid #00A859;
        color: white;
        margin-bottom: 20px;
    }
    .main-header h1 {
        margin: 0;
        font-size: 26px;
        font-weight: 700;
    }
    .main-header p {
        margin: 5px 0 0 0;
        font-size: 14px;
        color: #E0E7FF;
    }
    div[data-testid="stMetric"] {
        background-color: #F8FAFC;
        border: 1px solid #E2E8F0;
        border-left: 5px solid #00338D;
        padding: 15px;
        border-radius: 8px;
    }
</style>
""", unsafe_allow_html=True)

# 2. Carregamento dos Dados com Cache
@st.cache_data
def carregar_dados():
    arquivo = "Base_Dados_Simulacao_Piloto_GLP_Aracatuba.xlsx"
    df_pedidos = pd.read_excel(arquivo, sheet_name="2_Fato_Pedidos_Simulados")
    df_clientes = pd.read_excel(arquivo, sheet_name="3_Dim_Clientes_Corredores")
    df_frota = pd.read_excel(arquivo, sheet_name="4_Dim_Frota_Base")
    df_ocorrencias = pd.read_excel(arquivo, sheet_name="5_Log_Ocorrencias_Farmer")
    return df_pedidos, df_clientes, df_frota, df_ocorrencias

try:
    df_pedidos, df_clientes, df_frota, df_ocorrencias = carregar_dados()
except Exception as e:
    st.error(f"Erro ao carregar a planilha 'Base_Dados_Simulacao_Piloto_GLP_Aracatuba.xlsx'. Verifique se ela está na mesma pasta. Detalhe: {e}")
    st.stop()

# 3. Cabeçalho Executivo
st.markdown("""
<div class="main-header">
    <h1>PILOTO ROTEIRIZAÇÃO B2B & GESTÃO DE CARTEIRA FARMER</h1>
    <p>Integração Comercial–Logística | Base Operacional Araçatuba ↔ Carteira Regional São José do Rio Preto | Autora: Joselina de Almeida Marra</p>
</div>
""", unsafe_allow_html=True)

# 4. Barra Lateral (Filtros Interativos)
st.sidebar.header("Filtros do Projeto Piloto")
semanas_disp = ["Todas"] + sorted(df_pedidos["Semana_Piloto"].unique().tolist())
semana_sel = st.sidebar.selectbox("Semana do Piloto:", semanas_disp)

corredores_disp = ["Todos"] + sorted(df_pedidos["Corredor"].unique().tolist())
corredor_sel = st.sidebar.selectbox("Corredor Rodoviário:", corredores_disp)

municipios_disp = ["Todos"] + sorted(df_pedidos["Municipio"].unique().tolist())
municipio_sel = st.sidebar.selectbox("Município Atendimento:", municipios_disp)

st.sidebar.markdown("---")
st.sidebar.info(
    "**Como funciona:**\n"
    "Este painel lê automaticamente a planilha Excel do piloto. "
    "Ao atualizar novos pedidos na base, os gráficos e indicadores são recalculados em tempo real."
)

# Aplicar Filtros
df_filtrado = df_pedidos.copy()
if semana_sel != "Todas":
    df_filtrado = df_filtrado[df_filtrado["Semana_Piloto"] == semana_sel]
if corredor_sel != "Todos":
    df_filtrado = df_filtrado[df_filtrado["Corredor"] == corredor_sel]
if municipio_sel != "Todos":
    df_filtrado = df_filtrado[df_filtrado["Municipio"] == municipio_sel]

# 5. Cálculo dos KPIs Principais
total_entregas = len(df_filtrado)
vol_total_kg = df_filtrado["Volume_kg"].sum()
km_base = df_filtrado["Km_Cenario_Base"].sum()
km_otim = df_filtrado["Km_Cenario_Otimizado"].sum()
km_econ = df_filtrado["Km_Economizado"].sum()
pct_km = (km_econ / km_base * 100) if km_base > 0 else 0

otif_base = (df_filtrado["OTIF_Base"] == "Sim").mean() * 100 if total_entregas > 0 else 0
otif_otim = (df_filtrado["OTIF_Otimizado"] == "Sim").mean() * 100 if total_entregas > 0 else 0
delta_otif = otif_otim - otif_base

econ_brl = df_filtrado["Economia_Bruta_BRL"].sum()

# Linha de Cartões (KPIs)
col1, col2, col3, col4 = st.columns(4)
with col1:
    st.metric(
        label="Volume GLP Distribuído",
        value=f"{vol_total_kg:,.0f} kg".replace(",", "."),
        delta=f"{total_entregas} entregas realizadas"
    )
with col2:
    st.metric(
        label="Quilometragem Economizada",
        value=f"{km_econ:,.1f} km".replace(".", ","),
        delta=f"-{pct_km:.1f}% vs. Cenário Atual".replace(".", ",")
    )
with col3:
    st.metric(
        label="Nível de Serviço (OTIF)",
        value=f"{otif_otim:.1f}%".replace(".", ","),
        delta=f"+{delta_otif:.1f} p.p. (Antes: {otif_base:.1f}%)".replace(".", ",")
    )
with col4:
    st.metric(
        label="Economia Direta de Rodagem",
        value=f"R$ {econ_brl:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."),
        delta="Custo variável R$ 2,80/km"
    )

st.markdown("---")

# 6. Abas de Navegação do Dashboard
aba1, aba2, aba3 = st.tabs([
    "📊 Visão Executiva & Rotas",
    "🏢 Carteira B2B & Normas Técnicas",
    "📋 Gestão de Exceções (CRM Farmer)"
])

with aba1:
    g1, g2 = st.columns(2)

    with g1:
        st.subheader("Comparativo de Quilometragem por Corredor")
        df_corr = df_filtrado.groupby("Corredor")[["Km_Cenario_Base", "Km_Cenario_Otimizado"]].sum().reset_index()
        fig_corr = go.Figure(data=[
            go.Bar(name="Cenário Atual (Base)", x=df_corr["Corredor"], y=df_corr["Km_Cenario_Base"], marker_color="#00338D"),
            go.Bar(name="Cenário Otimizado (Piloto)", x=df_corr["Corredor"], y=df_corr["Km_Cenario_Otimizado"], marker_color="#00A859")
        ])
        fig_corr.update_layout(
            barmode="group",
            xaxis_title="Corredor Logístico",
            yaxis_title="Quilometragem Total (km)",
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
            margin=dict(l=20, r=20, t=40, b=20),
            height=360
        )
        st.plotly_chart(fig_corr, use_container_width=True)

    with g2:
        st.subheader("Evolução Semanal da Economia (R$)")
        df_sem = df_filtrado.groupby("Semana_Piloto")["Economia_Bruta_BRL"].sum().reset_index()
        fig_sem = px.area(
            df_sem,
            x="Semana_Piloto",
            y="Economia_Bruta_BRL",
            markers=True,
            color_discrete_sequence=["#00A859"]
        )
        fig_sem.update_layout(
            xaxis_title="Período do Piloto",
            yaxis_title="Economia Gerada (R$)",
            margin=dict(l=20, r=20, t=40, b=20),
            height=360
        )
        st.plotly_chart(fig_sem, use_container_width=True)

    st.subheader("Tempo Improdutivo de Espera em Clientes (Minutos)")
    df_esp = df_filtrado.groupby("Municipio")[["Espera_Base_Min", "Espera_Otimizada_Min"]].sum().reset_index()
    fig_esp = go.Figure(data=[
        go.Bar(name="Espera Antes (Sem Integração)", x=df_esp["Municipio"], y=df_esp["Espera_Base_Min"], marker_color="#EF4444"),
        go.Bar(name="Espera Depois (Com Janela CRM)", x=df_esp["Municipio"], y=df_esp["Espera_Otimizada_Min"], marker_color="#10B981")
    ])
    fig_esp.update_layout(
        barmode="group",
        xaxis_title="Município da Carteira",
        yaxis_title="Minutos Parados em Portaria",
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        margin=dict(l=20, r=20, t=30, b=20),
        height=320
    )
    st.plotly_chart(fig_esp, use_container_width=True)

with aba2:
    st.subheader("Contas Estratégicas da Carteira & Conformidade Técnica (NBR 13523 / IT-28)")
    st.write("Visão consolidada dos clientes atendidos no piloto a partir da Base de Araçatuba:")
    st.dataframe(df_clientes, use_container_width=True, hide_index=True)

    st.subheader("Frota Alocada na Base de Araçatuba (Bobtail Granel)")
    st.dataframe(df_frota, use_container_width=True, hide_index=True)

with aba3:
    st.subheader("Registro Auditável de Ocorrências (Atuação Preventiva do Farmer)")
    st.write("Exemplos de tratativas comerciais registradas no CRM antes do fechamento da rota:")
    st.dataframe(df_ocorrencias, use_container_width=True, hide_index=True)

    st.subheader("Base Detalhada de Entregas Filtradas")
    st.dataframe(df_filtrado, use_container_width=True, hide_index=True)
