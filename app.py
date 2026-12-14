import streamlit as st
import pandas as pd
import plotly.express as px
from datetime import datetime

st.set_page_config(page_title="Controle de Contas", layout="wide")

ARQUIVO = "Pasta1.xlsm"
ABA = 0  # Altere para 1 ou para o nome exato da aba (ex: "Base") se necessario


def limpar_valor(serie):
    """Converte coluna monetaria para float mesmo se vier formatada como texto."""
    if pd.api.types.is_numeric_dtype(serie):
        return serie.fillna(0.0)
    return (
        serie.astype(str)
        .str.replace("R$", "", regex=False)
        .str.replace(".", "", regex=False)
        .str.replace(",", ".", regex=False)
        .str.strip()
        .pipe(pd.to_numeric, errors="coerce")
        .fillna(0.0)
    )


def formatar_brl(valor):
    return f"R$ {valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


@st.cache_data(ttl=600)  # Atualiza o cache automaticamente a cada 10 minutos
def carregar_dados():
    df = pd.read_excel(ARQUIVO, sheet_name=ABA, engine="openpyxl")

    # Mapeamento por indice (A=0, C=2, D=3, G=6, I=8, K=10)
    col_a = df.iloc[:, 0]
    col_c = df.iloc[:, 2].fillna("").astype(str)
    col_d = limpar_valor(df.iloc[:, 3])
    col_g = df.iloc[:, 6]
    col_i = df.iloc[:, 8].fillna("").astype(str)
    col_k = df.iloc[:, 10].fillna("Não informado").astype(str).str.strip()

    # Calculo de +10 dias na Coluna G (aceita numero de dias OU data)
    if pd.api.types.is_numeric_dtype(col_g):
        dias = col_g.fillna(0)
    else:
        datas = pd.to_datetime(col_g, dayfirst=True, errors="coerce")
        if datas.notna().any():
            hoje = pd.Timestamp.today().normalize()
            dias = (hoje - datas).dt.days.fillna(0)
        else:
            dias = pd.to_numeric(col_g, errors="coerce").fillna(0)

    # Remove linhas completamente vazias na Coluna A
    mask_validas = col_a.notna() & (col_a.astype(str).str.strip() != "")

    base = pd.DataFrame({
        "conta_id": col_a,
        "convenio": col_c,
        "valor": col_d,
        "dias": dias,
        "status_col_i": col_i,
        "colaborador": col_k,
    })

    return df[mask_validas].copy(), base[mask_validas].copy()


# --- CABECALHO ---
col_titulo, col_btn = st.columns([5, 1])
with col_titulo:
    st.title("Dashboard de Controle de Contas")
    st.caption(f"Data de referência: {datetime.now().strftime('%d/%m/%Y')}")
with col_btn:
    if st.button("Atualizar dados"):
        st.cache_data.clear()
        st.rerun()

df_original, base = carregar_dados()

# --- 1. INDICADORES DO DIA (DIA HOJE) ---
st.subheader("Dia Hoje — Resumo Geral")

qtd_total = len(base)
valor_total = base["valor"].sum()

mask_mais_10 = base["dias"] > 10
qtd_mais_10 = int(mask_mais_10.sum())
valor_mais_10 = base.loc[mask_mais_10, "valor"].sum()

mask_devolu = base["status_col_i"].str.contains("DEVOLU", case=False, na=False)
qtd_devolu = int(mask_devolu.sum())
valor_devolu = base.loc[mask_devolu, "valor"].sum()

m1, m2, m3 = st.columns(3)
m1.metric("Contas Total (Qtd)", f"{qtd_total:,}".replace(",", "."), f"Valor: {formatar_brl(valor_total)}")
m2.metric("Contas +10 Dias (Qtd)", f"{qtd_mais_10:,}".replace(",", "."), f"Valor: {formatar_brl(valor_mais_10)}", delta_color="inverse")
m3.metric("Total Devoluções (Qtd)", f"{qtd_devolu:,}".replace(",", "."), f"Valor: {formatar_brl(valor_devolu)}", delta_color="inverse")

st.divider()

# --- 2. VOLUME POR COLABORADOR ---
col_esq, col_dir = st.columns(2)

with col_esq:
    st.subheader("Volume Total de Contas por Colaborador")
    resumo_total = (
        base.groupby("colaborador", as_index=False)
        .agg(Qtd=("conta_id", "count"), Valor=("valor", "sum"))
        .sort_values(by="Qtd", ascending=False)
    )
    fig_total = px.bar(
        resumo_total,
        x="colaborador",
        y="Qtd",
        text="Qtd",
        hover_data={"Valor": ":,.2f"},
        labels={"colaborador": "Colaborador", "Qtd": "Quantidade"},
    )
    fig_total.update_traces(textposition="outside")
    st.plotly_chart(fig_total, use_container_width=True)

    tabela_total = resumo_total.copy()
    tabela_total["Valor"] = tabela_total["Valor"].apply(formatar_brl)
    st.dataframe(tabela_total, use_container_width=True, hide_index=True)

with col_dir:
    st.subheader("Volume de Devoluções por Colaborador")
    base_devolu = base[mask_devolu]
    if base_devolu.empty:
        st.info("Nenhuma devolução encontrada (texto 'DEVOLU' na Coluna I).")
    else:
        resumo_devolu = (
            base_devolu.groupby("colaborador", as_index=False)
            .agg(Qtd=("conta_id", "count"), Valor=("valor", "sum"))
            .sort_values(by="Qtd", ascending=False)
        )
        fig_devolu = px.bar(
            resumo_devolu,
            x="colaborador",
            y="Qtd",
            text="Qtd",
            color_discrete_sequence=["#EF553B"],
            hover_data={"Valor": ":,.2f"},
            labels={"colaborador": "Colaborador", "Qtd": "Devoluções"},
        )
        fig_devolu.update_traces(textposition="outside")
        st.plotly_chart(fig_devolu, use_container_width=True)

        tabela_devolu = resumo_devolu.copy()
        tabela_devolu["Valor"] = tabela_devolu["Valor"].apply(formatar_brl)
        st.dataframe(tabela_devolu, use_container_width=True, hide_index=True)

st.divider()

# --- 3. AVISO SEPARADO: PARTICULAR E IPE ---
st.subheader("Aviso Separado — Particular e IPE")

mask_part_ipe = base["convenio"].str.contains("PARTICULAR|IPE", case=False, na=False)
qtd_part_ipe = int(mask_part_ipe.sum())
valor_part_ipe = base.loc[mask_part_ipe, "valor"].sum()

if qtd_part_ipe > 0:
    st.warning(
        f"**Atenção:** Existem **{qtd_part_ipe}** contas de **PARTICULAR / IPE** "
        f"somando **{formatar_brl(valor_part_ipe)}**."
    )
    st.dataframe(df_original[mask_part_ipe], use_container_width=True, hide_index=True)
else:
    st.success("Nenhuma conta de PARTICULAR ou IPE encontrada na base atual.")