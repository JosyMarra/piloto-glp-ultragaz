# -------------------------------------------------------------------------
# DASHBOARD INTERATIVO: PILOTO ROTEIRIZAÇÃO B2B & CARTEIRA FARMER (ULTRAGAZ)
# Autora: Joselina de Almeida Marra
# Regional: Base Araçatuba & Carteira São José do Rio Preto
# -------------------------------------------------------------------------

import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import unicodedata

# 1. Configuração da Página (Layout Wide e Identidade Visual Ultragaz)
st.set_page_config(
    page_title="Piloto Roteirização & Carteira Farmer | Ultragaz",
    page_icon="🔥",
    layout="wide"
)

# 2. Estilo Visual Customizado (Contraste garantido para Tema Claro e Escuro)
st.markdown("""
    <style>
    .header-box {
        background: linear-gradient(90deg, #00338D 0%, #0057B8 100%);
        padding: 22px 26px;
        border-radius: 10px;
        color: #FFFFFF;
        margin-bottom: 18px;
        box-shadow: 0 4px 10px rgba(0, 0, 0, 0.25);
    }
    .header-box h1 {
        color: #FFFFFF !important;
        font-size: 26px;
        margin: 0 0 6px 0;
        font-weight: 700;
    }
    .header-box p {
        color: #E2E8F0 !important;
        font-size: 14px;
        margin: 0 0 10px 0;
    }
    .sim-badge {
        display: inline-block;
        background-color: rgba(255, 255, 255, 0.16);
        border: 1px solid rgba(255, 255, 255, 0.35);
        color: #FFFFFF !important;
        padding: 4px 12px;
        border-radius: 20px;
        font-size: 12px;
        font-weight: 600;
    }
    div[data-testid="stMetric"] {
        background-color: #162136 !important;
        border: 1px solid #2A3F66 !important;
        border-left: 5px solid #00A859 !important;
        padding: 16px 18px !important;
        border-radius: 8px !important;
        box-shadow: 0 2px 6px rgba(0,0,0,0.2) !important;
    }
    div[data-testid="stMetricLabel"] p,
    div[data-testid="stMetricLabel"] label {
        color: #CBD5E1 !important;
        font-weight: 600 !important;
        font-size: 14px !important;
    }
    div[data-testid="stMetricValue"] div {
        color: #FFFFFF !important;
        font-weight: 700 !important;
    }
    </style>
""", unsafe_allow_html=True)

def limpar_texto(texto):
    t = unicodedata.normalize("NFKD", str(texto)).encode("ASCII", "ignore").decode("utf-8")
    return t.strip().lower().replace(" ", "_")

# 3. Carregamento dos Dados da Planilha Excel com Mapeamento Inteligente
@st.cache_data
def carregar_dados():
    arquivo = "Base_Dados_Simulacao_Piloto_GLP_Aracatuba.xlsx"
    df_pedidos = pd.read_excel(arquivo, sheet_name="2_Fato_Pedidos_Simulados")
    df_clientes = pd.read_excel(arquivo, sheet_name="3_Dim_Clientes_Corredores")
    df_frota = pd.read_excel(arquivo, sheet_name="4_Dim_Frota_Base")
    df_crm = pd.read_excel(arquivo, sheet_name="5_Log_Ocorrencias_Farmer")

    # Identifica automaticamente cada coluna mesmo se houver acento, espaço ou nome diferente
    mapa = {}
    for col in df_pedidos.columns:
        cl = limpar_texto(col)
        if "semana" in cl:
            mapa[col] = "Semana_Piloto"
        elif "corredor" in cl or "rodovia" in cl:
            mapa[col] = "Corredor"
        elif "municip" in cl or "cidade" in cl:
            mapa[col] = "Municipio"
        elif "vol" in cl or "kg" in cl or "qtd" in cl:
            mapa[col] = "Volume_kg"
        elif "km" in cl and ("base" in cl or "atual" in cl or "antes" in cl or "orig" in cl):
            mapa[col] = "Km_Base_Atual"
        elif "km" in cl and ("otim" in cl or "depois" in cl or "piloto" in cl or "novo" in cl):
            mapa[col] = "Km_Otimizado"
        elif "otif" in cl and ("antes" in cl or "atual" in cl or "base" in cl):
            mapa[col] = "OTIF_Antes"
        elif "otif" in cl and ("depois" in cl or "otim" in cl or "piloto" in cl):
            mapa[col] = "OTIF_Depois"
        elif "espera" in cl and ("antes" in cl or "atual" in cl):
            mapa[col] = "Espera_Antes_min"
        elif "espera" in cl and ("depois" in cl or "otim" in cl):
            mapa[col] = "Espera_Depois_min"
        elif "econom" in cl or "ganho" in cl or "brl" in cl or "r$" in cl:
            mapa[col] = "Economia_BRL"

    df_pedidos = df_pedidos.rename(columns=mapa)

    # Fallback de segurança por posição caso alguma coluna numérica tenha nome totalmente diferente
    cols_numericas = df_pedidos.select_dtypes(include="number").columns.tolist()
    if "Km_Base_Atual" not in df_pedidos.columns and len(cols_numericas) >= 2:
        df_pedidos["Km_Base_Atual"] = df_pedidos[cols_numericas[1]]
    if "Km_Otimizado" not in df_pedidos.columns and len(cols_numericas) >= 3:
        df_pedidos["Km_Otimizado"] = df_pedidos[cols_numericas[2]]
    if "Economia_BRL" not in df_pedidos.columns:
        df_pedidos["Economia_BRL"] = (df_pedidos["Km_Base_Atual"] - df_pedidos["Km_Otimizado"]) * 2.80
    if "Espera_Antes_min" not in df_pedidos.columns:
        df_pedidos["Espera_Antes_min"] = 35
    if "Espera_Depois_min" not in df_pedidos.columns:
        df_pedidos["Espera_Depois_min"] = 5

    return df_pedidos, df_clientes, df_frota, df_crm

try:
    df_pedidos, df_clientes, df_frota, df_crm = carregar_dados()
except Exception as e:
    st.error(f"Erro ao carregar a planilha Excel: {e}")
    st.stop()

# 4. Barra Lateral (Filtros Interativos)
st.sidebar.header("Filtros do Projeto Piloto")

semanas = ["Todas"] + sorted(df_pedidos["Semana_Piloto"].astype(str).unique().tolist())
semana_sel = st.sidebar.selectbox("Semana do Piloto:", semanas)

corredores = ["Todos"] + sorted(df_pedidos["Corredor"].astype(str).unique().tolist())
corredor_sel = st.sidebar.selectbox("Corredor Rodoviário:", corredores)

municipios = ["Todos"] + sorted(df_pedidos["Municipio"].astype(str).unique().tolist())
municipio_sel = st.sidebar.selectbox("Município Atendimento:", municipios)

st.sidebar.markdown("---")
st.sidebar.info(
    "**Como funciona:** Este painel lê automaticamente a planilha Excel do piloto. "
    "Ao atualizar novos pedidos na base, os gráficos e indicadores são recalculados em tempo real."
)

# Aplicação dos Filtros
df_filtrado = df_pedidos.copy()
if semana_sel != "Todas":
    df_filtrado = df_filtrado[df_filtrado["Semana_Piloto"].astype(str) == semana_sel]
if corredor_sel != "Todos":
    df_filtrado = df_filtrado[df_filtrado["Corredor"].astype(str) == corredor_sel]
if municipio_sel != "Todos":
    df_filtrado = df_filtrado[df_filtrado["Municipio"].astype(str) == municipio_sel]

# 5. Cabeçalho Executivo
st.markdown("""
    <div class="header-box">
        <h1>PILOTO ROTEIRIZAÇÃO B2B & GESTÃO DE CARTEIRA FARMER</h1>
        <p>Integração Comercial-Logística | Base Operacional Araçatuba ↔ Carteira Regional São José do Rio Preto | Autora: Joselina de Almeida Marra</p>
        <span class="sim-badge">📊 Estudo de Caso Demonstrativo • Dados Fictícios Simulados</span>
    </div>
""", unsafe_allow_html=True)

# 6. Cartões de KPIs Principais
total_vol = df_filtrado["Volume_kg"].sum()
km_base = df_filtrado["Km_Base_Atual"].sum()
km_otim = df_filtrado["Km_Otimizado"].sum()
km_econ = km_base - km_otim
pct_km = (km_econ / km_base * 100) if km_base > 0 else 0

otif_antes = (df_filtrado["OTIF_Antes"].astype(str).str.lower() == "sim").mean() * 100 if len(df_filtrado) > 0 else 0
otif_depois = (df_filtrado["OTIF_Depois"].astype(str).str.lower() == "sim").mean() * 100 if len(df_filtrado) > 0 else 0
ganho_otif = otif_depois - otif_antes

economia_brl = df_filtrado["Economia_BRL"].sum()

col1, col2, col3, col4 = st.columns(4)
col1.metric("Volume GLP Distribuído", f"{total_vol:,.0f} kg".replace(",", "."), f"{len(df_filtrado)} entregas realizadas")
col2.metric("Quilometragem Economizada", f"{km_econ:,.1f} km".replace(".", ","), f"-{pct_km:.1f}% vs. Cenário Atual".replace(".", ","))
col3.metric("Nível de Serviço (OTIF)", f"{otif_depois:.1f}%".replace(".", ","), f"+{ganho_otif:.1f} p.p. (Antes: {otif_antes:.1f}%)".replace(".", ","))
col4.metric("Economia Direta de Rodagem", f"R$ {economia_brl:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."), "Custo variável R$ 2,80/km")

st.markdown("<br>", unsafe_allow_html=True)

# 7. Abas de Navegação
aba1, aba2, aba3 = st.tabs([
    "📊 Visão Executiva & Rotas",
    "🏢 Carteira B2B & Normas Técnicas",
    "📋 Gestão de Exceções (CRM Farmer)"
])

with aba1:
    g1, g2 = st.columns(2)

    with g1:
        st.subheader("Comparativo de Quilometragem por Corredor")
        df_corr = df_filtrado.groupby("Corredor")[["Km_Base_Atual", "Km_Otimizado"]].sum().reset_index()
        fig_km = go.Figure()
        fig_km.add_trace(go.Bar(
            x=df_corr["Corredor"],
            y=df_corr["Km_Base_Atual"],
            name="Cenário Atual (Base)",
            marker_color="#0057B8"
        ))
        fig_km.add_trace(go.Bar(
            x=df_corr["Corredor"],
            y=df_corr["Km_Otimizado"],
            name="Cenário Otimizado (Piloto)",
            marker_color="#00A859"
        ))
        fig_km.update_layout(
            barmode="group",
            height=360,
            margin=dict(l=20, r=20, t=30, b=20),
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
            xaxis_title="Corredor Logístico",
            yaxis_title="Quilometragem Total (km)"
        )
        st.plotly_chart(fig_km, use_container_width=True)

    with g2:
        st.subheader("Evolução Semanal da Economia (R$)")
        df_sem = df_filtrado.groupby("Semana_Piloto")["Economia_BRL"].sum().reset_index()
        fig_econ = px.area(
            df_sem,
            x="Semana_Piloto",
            y="Economia_BRL",
            markers=True,
            color_discrete_sequence=["#00A859"]
        )
        fig_econ.update_layout(
            height=360,
            margin=dict(l=20, r=20, t=30, b=20),
            xaxis_title="Período do Piloto",
            yaxis_title="Economia Gerada (R$)"
        )
        st.plotly_chart(fig_econ, use_container_width=True)

    st.subheader("Tempo Improdutivo de Espera em Clientes (Minutos)")
    df_esp = df_filtrado.groupby("Municipio")[["Espera_Antes_min", "Espera_Depois_min"]].sum().reset_index()
    fig_esp = go.Figure()
    fig_esp.add_trace(go.Bar(
        x=df_esp["Municipio"],
        y=df_esp["Espera_Antes_min"],
        name="Espera Antes (Sem Integração)",
        marker_color="#E53E3E"
    ))
    fig_esp.add_trace(go.Bar(
        x=df_esp["Municipio"],
        y=df_esp["Espera_Depois_min"],
        name="Espera Depois (Com Janela CRM)",
        marker_color="#00A859"
    ))
    fig_esp.update_layout(
        barmode="group",
        height=320,
        margin=dict(l=20, r=20, t=30, b=20),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        xaxis_title="Município da Carteira",
        yaxis_title="Minutos Parados em Portaria"
    )
    st.plotly_chart(fig_esp, use_container_width=True)

with aba2:
    st.subheader("Contas Estratégicas da Carteira & Conformidade Técnica (NBR 13523 / IT-28)")
    st.markdown("Visão consolidada dos clientes atendidos no piloto a partir da Base de Araçatuba:")
    st.dataframe(df_clientes, use_container_width=True, hide_index=True)

    st.subheader("Frota Alocada na Base de Araçatuba (Bobtail Granel)")
    st.dataframe(df_frota, use_container_width=True, hide_index=True)

with aba3:
    st.subheader("Registro Auditável de Ocorrências (Atuação Preventiva do Farmer)")
    st.markdown("Exemplos de tratativas comerciais registradas no CRM antes do fechamento da rota:")
    st.dataframe(df_crm, use_container_width=True, hide_index=True)

    st.subheader("Base Detalhada de Entregas Filtradas")
    st.dataframe(df_filtrado, use_container_width=True, hide_index=True)
