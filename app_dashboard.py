# -------------------------------------------------------------------------
# DASHBOARD INTERATIVO: PILOTO ROTEIRIZAÇÃO B2B & CARTEIRA FARMER (ULTRAGAZ)
# Autora: Joselina de Almeida Marra
# Regional: Base Araçatuba & Carteira São José do Rio Preto
# -------------------------------------------------------------------------

import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from html import escape
from pathlib import Path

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
    .farmer-kpi {
        box-sizing: border-box;
        min-height: 140px;
        height: 100%;
        padding: 15px 16px;
        border: 1px solid #36527D;
        border-left: 5px solid #27C784;
        border-radius: 10px;
        background: #162136;
        box-shadow: 0 2px 6px rgba(0, 0, 0, 0.24);
        overflow-wrap: anywhere;
    }
    .farmer-kpi .farmer-kpi-label {
        color: #D5E1F2;
        font-size: 0.86rem;
        font-weight: 600;
        line-height: 1.3;
    }
    .farmer-kpi .farmer-kpi-value {
        color: #FFFFFF;
        font-size: clamp(1.3rem, 2.4vw, 2rem);
        line-height: 1.15;
        font-weight: 750;
        margin: 9px 0 8px;
    }
    .farmer-kpi .farmer-kpi-detail {
        color: #CAD7E8;
        font-size: 0.78rem;
        line-height: 1.35;
    }
    .farmer-kpi .farmer-kpi-detail.ganho { color: #8BF0BA; }
    .farmer-kpi .farmer-kpi-detail.perda { color: #FFB4AB; }
    </style>
""", unsafe_allow_html=True)

# 3. Leitura da planilha e compatibilidade com os cabeçalhos do Excel
ARQUIVO_EXCEL = Path(__file__).with_name("Base_Dados_Simulacao_Piloto_GLP_Aracatuba.xlsx")
COLUNAS_PEDIDOS = (
    "Semana_Piloto", "Corredor", "Municipio", "Volume_kg",
    "Km_Base_Atual", "Km_Otimizado", "OTIF_Antes", "OTIF_Depois",
    "Espera_Antes_min", "Espera_Depois_min", "Economia_BRL",
)

# Cabeçalhos da planilha atual e os nomes usados pelos gráficos.
COLUNAS_EXCEL = {
    "Km_Cenario_Base": "Km_Base_Atual",
    "Km_Cenario_Otimizado": "Km_Otimizado",
    "OTIF_Base": "OTIF_Antes",
    "OTIF_Otimizado": "OTIF_Depois",
    "Espera_Base_Min": "Espera_Antes_min",
    "Espera_Otimizada_Min": "Espera_Depois_min",
    "Economia_Bruta_BRL": "Economia_BRL",
}


@st.cache_data
def carregar_dados(arquivo: str, versao_arquivo: int):
    # A data de modificação faz parte da chave do cache.
    with pd.ExcelFile(arquivo) as excel:
        pedidos = excel.parse("2_Fato_Pedidos_Simulados")
        clientes = excel.parse("3_Dim_Clientes_Corredores")
        frota = excel.parse("4_Dim_Frota_Base")
        ocorrencias = excel.parse("5_Log_Ocorrencias_Farmer")

    pedidos.columns = pedidos.columns.str.strip()
    pedidos = pedidos.rename(columns={
        nome_excel: nome_painel
        for nome_excel, nome_painel in COLUNAS_EXCEL.items()
        if nome_painel not in pedidos.columns
    })

    faltantes = [coluna for coluna in COLUNAS_PEDIDOS if coluna not in pedidos.columns]
    if faltantes:
        raise ValueError("Colunas ausentes na aba 2_Fato_Pedidos_Simulados: " + ", ".join(faltantes))
    return pedidos, clientes, frota, ocorrencias


try:
    df_pedidos, df_clientes, df_frota, df_crm = carregar_dados(
        str(ARQUIVO_EXCEL), ARQUIVO_EXCEL.stat().st_mtime_ns
    )
except FileNotFoundError:
    st.error(f"Coloque {ARQUIVO_EXCEL.name} na mesma pasta do arquivo Python no repositório.")
    st.stop()
except (ValueError, ImportError, OSError) as erro:
    st.error(f"Erro ao carregar a planilha Excel: {erro}")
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
    "Quando o aplicativo é executado novamente, os filtros e indicadores usam a versão disponível da planilha."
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

# 6. Cartões de KPIs com fundo e texto próprios
def numero_br(valor, casas=0):
    return f"{valor:,.{casas}f}".translate(str.maketrans(",.", ".,"))


def exibir_cartao(coluna, titulo, valor, detalhe, tom=""):
    coluna.markdown(
        f"""
        <div class="farmer-kpi">
            <div class="farmer-kpi-label">{escape(titulo)}</div>
            <div class="farmer-kpi-value">{escape(valor)}</div>
            <div class="farmer-kpi-detail {tom}">{escape(detalhe)}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def percentual_otif(coluna):
    return coluna.astype(str).str.strip().str.casefold().eq("sim").mean() * 100


def tom_variacao(variacao):
    if variacao > 0:
        return "ganho"
    if variacao < 0:
        return "perda"
    return ""


col1, col2, col3, col4 = st.columns(4)

if df_filtrado.empty:
    exibir_cartao(col1, "Volume GLP Distribuído", "—", "Sem registros")
    exibir_cartao(col2, "Quilometragem Economizada", "—", "Sem registros")
    exibir_cartao(col3, "Nível de Serviço (OTIF)", "—", "Sem registros")
    exibir_cartao(col4, "Economia Direta de Rodagem", "—", "Sem registros")
else:
    total_vol = df_filtrado["Volume_kg"].sum()
    km_base = df_filtrado["Km_Base_Atual"].sum()
    km_otim = df_filtrado["Km_Otimizado"].sum()
    km_econ = km_base - km_otim
    otif_antes = percentual_otif(df_filtrado["OTIF_Antes"])
    otif_depois = percentual_otif(df_filtrado["OTIF_Depois"])
    ganho_otif = otif_depois - otif_antes
    economia_brl = df_filtrado["Economia_BRL"].sum()

    variacao_km = (km_otim - km_base) / km_base * 100 if km_base > 0 else None
    detalhe_km = (
        f"{'+' if variacao_km > 0 else ''}{numero_br(variacao_km, 1)}% vs. cenário atual"
        if variacao_km is not None
        else "Cenário atual sem quilometragem"
    )
    sinal_otif = "+" if ganho_otif > 0 else ""

    exibir_cartao(col1, "Volume GLP Distribuído",
                  f"{numero_br(total_vol)} kg", f"{len(df_filtrado)} registros de entregas")
    exibir_cartao(col2, "Quilometragem Economizada",
                  f"{numero_br(km_econ, 1)} km", detalhe_km, tom_variacao(km_econ))
    exibir_cartao(col3, "Nível de Serviço (OTIF)",
                  f"{numero_br(otif_depois, 1)}%",
                  f"{sinal_otif}{numero_br(ganho_otif, 1)} p.p. (antes: {numero_br(otif_antes, 1)}%)",
                  tom_variacao(ganho_otif))
    exibir_cartao(col4, "Economia Direta de Rodagem",
                  f"R$ {numero_br(economia_brl, 2)}", "Custo variável de referência: R$ 2,80/km")

# 7. Abas de Navegação
aba1, aba2, aba3 = st.tabs([
    "📊 Visão Executiva & Rotas",
    "🏢 Carteira B2B & Normas Técnicas",
    "📋 Gestão de Exceções (CRM Farmer)"
])

with aba1:
    if df_filtrado.empty:
        st.info("Nenhuma entrega encontrada para a combinação de filtros.")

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
