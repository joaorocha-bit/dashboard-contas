import io
import smtplib
from datetime import datetime
from email.message import EmailMessage

import pandas as pd
import plotly.express as px
import streamlit as st

st.set_page_config(page_title="Controle de Contas", layout="wide")

ARQUIVO = "Pasta1.xlsm"
ABA_BASE = 0          # Primeira aba da planilha
ABA_EMAILS = "emails" # Futura aba com Coluna A = Colaborador, Coluna B = E-mail

# --- CONFIGURAÇÕES FUTURAS DO E-MAIL (PREENCHER DEPOIS) ---
EMAIL_REMETENTE = "seu.email@empresa.com.br"
ASSUNTO_PADRAO = "Controle de Contas - {colaborador} ({data})"
MENSAGEM_PADRAO = (
    "Olá, {colaborador}.\n\n"
    "Segue em anexo a relação das suas contas para acompanhamento ({qtd} contas).\n\n"
    "Atenciosamente,\nEquipe de Controle"
)
MODO_SIMULACAO = True  # Mude para False quando configurar o SMTP no Streamlit Secrets


def limpar_valor(serie):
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


@st.cache_data(ttl=600)
def carregar_dados():
    # skiprows=4 ignora as linhas 1 a 4, pega o cabeçalho na linha 5 e os dados a partir da linha 6
    df = pd.read_excel(ARQUIVO, sheet_name=ABA_BASE, skiprows=4, engine="openpyxl")

    col_a = df.iloc[:, 0]
    col_c = df.iloc[:, 2].fillna("").astype(str)
    col_d = limpar_valor(df.iloc[:, 3])
    col_g = df.iloc[:, 6]
    col_i = df.iloc[:, 8].fillna("").astype(str)
    col_k = df.iloc[:, 10].fillna("Não informado").astype(str).str.strip()

    if pd.api.types.is_numeric_dtype(col_g):
        dias = col_g.fillna(0)
    else:
        datas = pd.to_datetime(col_g, dayfirst=True, errors="coerce")
        if datas.notna().any():
            hoje = pd.Timestamp.today().normalize()
            dias = (hoje - datas).dt.days.fillna(0)
        else:
            dias = pd.to_numeric(col_g, errors="coerce").fillna(0)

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


@st.cache_data(ttl=600)
def carregar_emails():
    """
    Lê a aba 'emails' da planilha (Coluna A: Nome do Colaborador | Coluna B: E-mail).
    Retorna um dicionário {NOME_EM_MAIUSCULO: email}.
    Se a aba ainda não existir, retorna vazio sem quebrar o app.
    """
    try:
        df_emails = pd.read_excel(ARQUIVO, sheet_name=ABA_EMAILS, engine="openpyxl")
        nomes = df_emails.iloc[:, 0].fillna("").astype(str).str.strip().str.upper()
        emails = df_emails.iloc[:, 1].fillna("").astype(str).str.strip()
        return {n: e for n, e in zip(nomes, emails) if n and "@" in e}
    except Exception:
        return {}


def gerar_anexo_excel(df_filtrado):
    """Gera um arquivo .xlsx em memória com todas as colunas da tabela filtrada."""
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_filtrado.to_excel(writer, index=False, sheet_name="Contas")
    return buffer.getvalue()


def enviar_email(colaborador, email_destino, df_contas_colab):
    """
    Monta o e-mail com o anexo .xlsx das contas do colaborador.
    Enquanto MODO_SIMULACAO = True, apenas valida e simula o envio.
    """
    data_hoje = datetime.now().strftime("%d/%m/%Y")
    qtd = len(df_contas_colab)

    assunto = ASSUNTO_PADRAO.format(colaborador=colaborador, data=data_hoje)
    corpo = MENSAGEM_PADRAO.format(colaborador=colaborador, qtd=qtd, data=data_hoje)
    anexo_bytes = gerar_anexo_excel(df_contas_colab)
    nome_arquivo = f"Contas_{colaborador.replace(' ', '_')}_{datetime.now().strftime('%Y%m%d')}.xlsx"

    msg = EmailMessage()
    msg["Subject"] = assunto
    msg["From"] = EMAIL_REMETENTE
    msg["To"] = email_destino
    msg.set_content(corpo)
    msg.add_attachment(
        anexo_bytes,
        maintype="application",
        subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=nome_arquivo,
    )

    if MODO_SIMULACAO:
        return True, f"[Simulação] Pronto para enviar '{nome_arquivo}' ({qtd} contas) para {email_destino}"

    try:
        with smtplib.SMTP(st.secrets["SMTP_SERVER"], int(st.secrets["SMTP_PORT"])) as server:
            server.starttls()
            server.login(st.secrets["SMTP_USER"], st.secrets["SMTP_PASSWORD"])
            server.send_message(msg)
        return True, f"Enviado para {email_destino} ({qtd} contas)"
    except Exception as e:
        return False, f"Erro ao enviar para {email_destino}: {e}"


def validar_e_preparar_envio(colabs_selecionados, base_df, df_orig, emails_map, so_mais_10, simulacao):
    """
    Filtra as contas por colaborador e bloqueia envio real quando o e-mail não está cadastrado.
    Retorna uma lista de tuplas: (colaborador, mensagem, status).
    """
    resultados = []
    for colab in colabs_selecionados:
        mask_colab = base_df["colaborador"] == colab
        if so_mais_10:
            mask_colab &= base_df["dias"] > 10

        df_colab = df_orig[mask_colab]
        if df_colab.empty:
            resultados.append((colab, "Sem contas para enviar com o filtro atual", "ignorado"))
            continue

        email_dest = emails_map.get(colab.upper())
        if not email_dest and not simulacao:
            resultados.append((colab, "Envio bloqueado: e-mail não cadastrado na aba 'emails'", "bloqueado"))
            continue

        destino_efetivo = email_dest or "sem_email_cadastrado@pendente.com"
        ok, detalhe = enviar_email(colab, destino_efetivo, df_colab)
        resultados.append((colab, detalhe, "ok" if ok else "erro"))
    return resultados


# --- CABEÇALHO ---
col_titulo, col_btn = st.columns([5, 1])
with col_titulo:
    st.title("Dashboard de Controle de Contas")
    st.caption(f"Data de referência: {datetime.now().strftime('%d/%m/%Y')}")
with col_btn:
    if st.button("Atualizar dados"):
        st.cache_data.clear()
        st.rerun()

df_original, base = carregar_dados()
mapa_emails = carregar_emails()

# --- ABAS PRINCIPAIS ---
aba_dashboard, aba_contas = st.tabs(["Dashboard Geral", "Todas as Contas & Envios"])


# ==========================================
# ABA 1: DASHBOARD GERAL
# ==========================================
with aba_dashboard:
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


# ==========================================
# ABA 2: TODAS AS CONTAS & ENVIO DE E-MAILS
# ==========================================
with aba_contas:
    st.subheader("Base Completa de Contas")

    lista_colaboradores = sorted(base["colaborador"].unique().tolist())

    # --- FILTROS ---
    col_f1, col_f2 = st.columns([1, 3])
    with col_f1:
        somente_mais_10 = st.toggle("Somente contas +10 dias", value=False)
    with col_f2:
        colabs_filtro = st.multiselect(
            "Filtrar por Colaborador (selecione ou digite o nome)",
            options=lista_colaboradores,
            placeholder="Todos os colaboradores",
        )

    mask_tabela = pd.Series(True, index=base.index)
    if somente_mais_10:
        mask_tabela &= base["dias"] > 10
    if colabs_filtro:
        mask_tabela &= base["colaborador"].isin(colabs_filtro)

    df_exibir = df_original[mask_tabela]
    valor_filtrado = base.loc[mask_tabela, "valor"].sum()

    st.caption(
        f"Exibindo **{len(df_exibir)}** contas | "
        f"Valor total filtrado: **{formatar_brl(valor_filtrado)}**"
    )
    st.dataframe(df_exibir, use_container_width=True, hide_index=True)

    st.divider()

    # --- SEÇÃO DE ENVIO DE E-MAILS ---
    st.subheader("Enviar E-mail para Colaboradores")

    if not mapa_emails:
        st.info(
            "A aba **'emails'** ainda não foi encontrada na planilha `Pasta1.xlsm` ou não tem e-mails válidos preenchidos. "
            "Quando você criá-la (Coluna A = Nome do Colaborador, Coluna B = E-mail), "
            "o app fará o vínculo automaticamente."
        )

    selecionar_todos = st.checkbox("Selecionar todos os colaboradores", value=False)

    if selecionar_todos:
        colabs_envio = lista_colaboradores
        st.caption(f"Todos os **{len(colabs_envio)}** colaboradores selecionados.")
    else:
        colabs_envio = st.multiselect(
            "Selecione os colaboradores que receberão o e-mail",
            options=lista_colaboradores,
            placeholder="Escolha um ou mais colaboradores",
        )

    com_email_sel = sum(1 for c in colabs_envio if c.upper() in mapa_emails)
    sem_email_sel = len(colabs_envio) - com_email_sel
    st.caption(
        f"E-mails carregados da aba 'emails': **{len(mapa_emails)}** | "
        f"Selecionados com e-mail: **{com_email_sel}** | "
        f"Sem e-mail cadastrado: **{sem_email_sel}**"
    )

    if somente_mais_10:
        st.caption("Aviso: o filtro **Somente contas +10 dias** está ativo — os anexos conterão apenas contas +10 dias.")

    if st.button("Enviar E-mail", type="primary", disabled=(len(colabs_envio) == 0)):
        resultados = validar_e_preparar_envio(
            colabs_envio, base, df_original, mapa_emails, somente_mais_10, MODO_SIMULACAO
        )

        for colab, detalhe, status in resultados:
            if status == "ok":
                st.success(f"**{colab}**: {detalhe}")
            elif status == "ignorado":
                st.warning(f"**{colab}**: {detalhe}")
            elif status == "bloqueado":
                st.warning(f"**{colab}**: {detalhe}")
            else:
                st.error(f"**{colab}**: {detalhe}")
