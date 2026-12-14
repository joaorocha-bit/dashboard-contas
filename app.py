import io
import smtplib
from datetime import datetime
from email.message import EmailMessage
from zoneinfo import ZoneInfo

import pandas as pd
import plotly.express as px
import streamlit as st

st.set_page_config(page_title="Controle de Contas", layout="wide")

ARQUIVO = "Pasta1.xlsm"
ABA_BASE = 0          # Primeira aba da planilha
ABA_EMAILS = "emails" # Futura aba com Coluna A = Colaborador, Coluna B = E-mail
TZ_BR = ZoneInfo("America/Sao_Paulo")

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


def parse_datas_coluna_e(serie_e):
    """
    Converte a Coluna E para datas normalizadas, cobrindo:
    - Datas nativas do Excel / datetime / strings (dd/mm/aaaa, aaaa-mm-dd, etc.)
    - Números seriais do Excel (ex.: 46380)
    - Números de dia do mês (ex.: 10, 9, 8, 7) caso a coluna tenha apenas o dia
    Retorna uma Series de Timestamps (ou NaT quando não for data).
    """
    if pd.api.types.is_datetime64_any_dtype(serie_e):
        datas = pd.to_datetime(serie_e, errors="coerce")
        if getattr(datas.dt, "tz", None) is not None:
            datas = datas.dt.tz_convert(TZ_BR).dt.tz_localize(None)
        return datas.dt.normalize()

    texto = serie_e.astype(str).str.strip()
    datas = pd.to_datetime(texto, dayfirst=True, errors="coerce")
    if getattr(datas.dt, "tz", None) is not None:
        datas = datas.dt.tz_convert(TZ_BR).dt.tz_localize(None)
    datas = datas.dt.normalize()

    # Para o que não virou data por texto, tenta número (serial Excel ou dia do mês)
    pendente = datas.isna() & texto.ne("") & texto.str.lower().ne("nan") & texto.str.lower().ne("nat")
    if pendente.any():
        nums = pd.to_numeric(texto[pendente].str.replace(",", ".", regex=False), errors="coerce")

        # Serial de data do Excel (ex.: > 1000 dias desde 1899-12-30)
        mask_serial = nums.notna() & (nums > 1000)
        if mask_serial.any():
            datas.loc[nums[mask_serial].index] = (
                pd.Timestamp("1899-12-30") + pd.to_timedelta(nums[mask_serial], unit="D")
            ).dt.normalize()

        # Dia do mês (1 a 31) usando mês/ano de referência atual
        mask_dia = nums.notna() & (nums >= 1) & (nums <= 31) & (~mask_serial)
        if mask_dia.any():
            agora_br = datetime.now(TZ_BR)
            for idx, dia_val in nums[mask_dia].items():
                try:
                    datas.loc[idx] = pd.Timestamp(agora_br.year, agora_br.month, int(dia_val))
                except ValueError:
                    pass

    return datas


def obter_mask_coluna_e(serie_e, data_referencia=None):
    """
    Retorna True para as linhas que DEVEM APARECER (ou seja, NÃO estão nas datas excluídas):
    - Segunda-feira (weekday == 0): exclui 'hoje' e os '3 dias anteriores' (ex.: dia 10 exclui 10, 09, 08 e 07).
    - Outros dias: exclui 'hoje' e 'ontem' (1 dia anterior).
    """
    if data_referencia is None:
        agora_br = datetime.now(TZ_BR)
        hoje = pd.Timestamp(agora_br.year, agora_br.month, agora_br.day)
    else:
        ref = pd.Timestamp(data_referencia)
        hoje = pd.Timestamp(ref.year, ref.month, ref.day)

    datas_e = parse_datas_coluna_e(serie_e)

    dias_anteriores_excluidos = 3 if hoje.weekday() == 0 else 1
    data_mais_antiga_excluida = hoje - pd.Timedelta(days=dias_anteriores_excluidos)

    esta_excluida = datas_e.notna() & (datas_e >= data_mais_antiga_excluida) & (datas_e <= hoje)
    return ~esta_excluida


@st.cache_data(ttl=600)
def carregar_dados():
    # skiprows=4 ignora as linhas 1 a 4, pega o cabeçalho na linha 5 e os dados a partir da linha 6
    df = pd.read_excel(ARQUIVO, sheet_name=ABA_BASE, skiprows=4, engine="openpyxl")

    col_a = df.iloc[:, 0]
    col_c = df.iloc[:, 2].fillna("").astype(str)
    col_d = limpar_valor(df.iloc[:, 3])
    col_e = df.iloc[:, 4]
    col_f = df.iloc[:, 5].fillna("Não informado").astype(str).str.strip()
    col_g = df.iloc[:, 6]
    col_i = df.iloc[:, 8].fillna("").astype(str)
    col_k = df.iloc[:, 10].fillna("Não informado").astype(str).str.strip()

    agora_br = datetime.now(TZ_BR)
    hoje = pd.Timestamp(agora_br.year, agora_br.month, agora_br.day)

    if pd.api.types.is_numeric_dtype(col_g):
        dias = col_g.fillna(0)
    else:
        datas = pd.to_datetime(col_g, dayfirst=True, errors="coerce")
        if getattr(datas.dt, "tz", None) is not None:
            datas = datas.dt.tz_convert(TZ_BR).dt.tz_localize(None)
        if datas.notna().any():
            dias = (hoje - datas.dt.normalize()).dt.days.fillna(0)
        else:
            dias = pd.to_numeric(col_g, errors="coerce").fillna(0)

    mask_validas = col_a.notna() & (col_a.astype(str).str.strip() != "")
    mask_data_e = obter_mask_coluna_e(col_e, hoje)
    mask_final = mask_validas & mask_data_e

    base = pd.DataFrame({
        "conta_id": col_a,
        "convenio": col_c,
        "valor": col_d,
        "local": col_f,
        "dias": dias,
        "status_col_i": col_i,
        "colaborador": col_k,
    })

    return df[mask_final].copy(), base[mask_final].copy()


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
    data_hoje = datetime.now(TZ_BR).strftime("%d/%m/%Y")
    qtd = len(df_contas_colab)

    assunto = ASSUNTO_PADRAO.format(colaborador=colaborador, data=data_hoje)
    corpo = MENSAGEM_PADRAO.format(colaborador=colaborador, qtd=qtd, data=data_hoje)
    anexo_bytes = gerar_anexo_excel(df_contas_colab)
    nome_arquivo = f"Contas_{colaborador.replace(' ', '_')}_{datetime.now(TZ_BR).strftime('%Y%m%d')}.xlsx"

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
agora_br = datetime.now(TZ_BR)
col_titulo, col_btn = st.columns([5, 1])
with col_titulo:
    st.title("Dashboard de Controle de Contas")
    st.caption(f"Data de referência: {agora_br.strftime('%d/%m/%Y')}")
with col_btn:
    if st.button("Atualizar dados"):
        st.cache_data.clear()
        st.rerun()

df_original, base = carregar_dados()
mapa_emails = carregar_emails()
lista_locais = sorted(base["local"].unique().tolist())

# --- ABAS PRINCIPAIS ---
aba_dashboard, aba_contas = st.tabs(["Dashboard Geral", "Todas as Contas & Envios"])


# ==========================================
# ABA 1: DASHBOARD GERAL
# ==========================================
with aba_dashboard:
    locais_dash = st.multiselect(
        "Filtrar por Local (Coluna F)",
        options=lista_locais,
        placeholder="Todos os locais",
        key="filtro_local_dash",
    )

    mask_local_dash = base["local"].isin(locais_dash) if locais_dash else pd.Series(True, index=base.index)
    base_dash = base[mask_local_dash]
    df_orig_dash = df_original[mask_local_dash]

    st.subheader("Dia Hoje — Resumo Geral")

    qtd_total = len(base_dash)
    valor_total = base_dash["valor"].sum()

    mask_mais_10 = base_dash["dias"] > 10
    qtd_mais_10 = int(mask_mais_10.sum())
    valor_mais_10 = base_dash.loc[mask_mais_10, "valor"].sum()

    mask_devolu = base_dash["status_col_i"].str.contains("DEVOLU", case=False, na=False)
    qtd_devolu = int(mask_devolu.sum())
    valor_devolu = base_dash.loc[mask_devolu, "valor"].sum()

    m1, m2, m3 = st.columns(3)
    m1.metric("Contas Total (Qtd)", f"{qtd_total:,}".replace(",", "."), f"Valor: {formatar_brl(valor_total)}")
    m2.metric("Contas +10 Dias (Qtd)", f"{qtd_mais_10:,}".replace(",", "."), f"Valor: {formatar_brl(valor_mais_10)}", delta_color="inverse")
    m3.metric("Total Devoluções (Qtd)", f"{qtd_devolu:,}".replace(",", "."), f"Valor: {formatar_brl(valor_devolu)}", delta_color="inverse")

    st.divider()

    col_esq, col_dir = st.columns(2)

    with col_esq:
        st.subheader("Volume Total de Contas por Colaborador")
        if base_dash.empty:
            st.info("Nenhuma conta encontrada para o local selecionado.")
        else:
            resumo_total = (
                base_dash.groupby("colaborador", as_index=False)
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
        base_devolu = base_dash[mask_devolu]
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
    mask_part_ipe = base_dash["convenio"].str.contains("PARTICULAR|IPE", case=False, na=False)
    qtd_part_ipe = int(mask_part_ipe.sum())
    valor_part_ipe = base_dash.loc[mask_part_ipe, "valor"].sum()

    if qtd_part_ipe > 0:
        st.warning(
            f"**Atenção:** Existem **{qtd_part_ipe}** contas de **PARTICULAR / IPE** "
            f"somando **{formatar_brl(valor_part_ipe)}**."
        )
        st.dataframe(df_orig_dash[mask_part_ipe], use_container_width=True, hide_index=True)
    else:
        st.success("Nenhuma conta de PARTICULAR ou IPE encontrada na base atual.")


# ==========================================
# ABA 2: TODAS AS CONTAS & ENVIO DE E-MAILS
# ==========================================
with aba_contas:
    st.subheader("Base Completa de Contas")

    lista_colaboradores = sorted(base["colaborador"].unique().tolist())

    # --- FILTROS ---
    col_f1, col_f2, col_f3 = st.columns([1, 2, 2])
    with col_f1:
        somente_mais_10 = st.toggle("Somente contas +10 dias", value=False)
    with col_f2:
        locais_contas = st.multiselect(
            "Filtrar por Local (Coluna F)",
            options=lista_locais,
            placeholder="Todos os locais",
            key="filtro_local_contas",
        )
    with col_f3:
        colabs_filtro = st.multiselect(
            "Filtrar por Colaborador (selecione ou digite o nome)",
            options=lista_colaboradores,
            placeholder="Todos os colaboradores",
        )

    mask_tabela = pd.Series(True, index=base.index)
    if somente_mais_10:
        mask_tabela &= base["dias"] > 10
    if locais_contas:
        mask_tabela &= base["local"].isin(locais_contas)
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

    base_envio = base[base["local"].isin(locais_contas)] if locais_contas else base
    df_orig_envio = df_original[base["local"].isin(locais_contas)] if locais_contas else df_original

    if st.button("Enviar E-mail", type="primary", disabled=(len(colabs_envio) == 0)):
        resultados = validar_e_preparar_envio(
            colabs_envio, base_envio, df_orig_envio, mapa_emails, somente_mais_10, MODO_SIMULACAO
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
