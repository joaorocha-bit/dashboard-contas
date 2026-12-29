import html
import io
import os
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
ABA_EMAILS = "emails" # Aba com Coluna A = Colaborador, Coluna B = E-mail
ARQUIVO_HISTORICO = "historico_contas.csv"
ARQUIVO_LOG_EMAILS = "log_envios_email.csv"
TZ_BR = ZoneInfo("America/Sao_Paulo")

# --- CONFIGURAÇÕES DO E-MAIL ---
ASSUNTO_PADRAO = "Controle de Contas - {colaborador} ({data})"
MENSAGEM_PADRAO = (
    "Olá, {colaborador}.\n\n"
    "Segue abaixo a relação completa das suas contas para acompanhamento ({qtd} contas), "
    "também enviada em anexo.\n\n"
    "Atenciosamente,\nEquipe de Controle"
)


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


def limpar_numero(serie):
    if pd.api.types.is_numeric_dtype(serie):
        return pd.to_numeric(serie, errors="coerce")
    return (
        serie.astype(str)
        .str.replace(",", ".", regex=False)
        .str.extract(r"(-?\d+(?:\.\d+)?)", expand=False)
        .pipe(pd.to_numeric, errors="coerce")
    )


def normalizar_nome_coluna(nome):
    return " ".join(str(nome).strip().lower().split())


def obter_coluna_por_nome(df, nomes_possiveis, fallback_idx=None):
    mapa = {normalizar_nome_coluna(c): c for c in df.columns}
    for nome in nomes_possiveis:
        chave = normalizar_nome_coluna(nome)
        if chave in mapa:
            return df[mapa[chave]]
    if fallback_idx is not None and fallback_idx < df.shape[1]:
        return df.iloc[:, fallback_idx]
    return pd.Series(pd.NA, index=df.index)


def media_valida(serie):
    if serie is None or len(serie) == 0:
        return None
    s = pd.to_numeric(serie, errors="coerce").dropna()
    return float(s.mean()) if not s.empty else None


def mediana_valida(serie):
    if serie is None or len(serie) == 0:
        return None
    s = pd.to_numeric(serie, errors="coerce").dropna()
    return float(s.median()) if not s.empty else None


def formatar_brl(valor):
    return f"R$ {valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def parse_datas_coluna_e(serie_e):
    """
    Converte a Coluna E (Dt Ini(Hosp)) para datas normalizadas cobrindo:
    - Datas nativas do Excel / datetime / strings com ou sem hora (dd/mm/aaaa, aaaa-mm-dd, etc.)
    - Números seriais do Excel
    - Números de dia do mês (1 a 31)
    """
    if serie_e is None or len(serie_e) == 0:
        return pd.Series(dtype="datetime64[ns]")

    if pd.api.types.is_datetime64_any_dtype(serie_e):
        datas = pd.to_datetime(serie_e, errors="coerce")
        if getattr(datas.dt, "tz", None) is not None:
            datas = datas.dt.tz_convert(TZ_BR).dt.tz_localize(None)
        return datas.dt.normalize()

    texto = serie_e.astype(str).str.strip()
    texto_data = texto.str.extract(r"^([^\s]+)", expand=False).fillna(texto)

    datas = pd.to_datetime(texto_data, dayfirst=True, errors="coerce")
    if getattr(datas.dt, "tz", None) is not None:
        datas = datas.dt.tz_convert(TZ_BR).dt.tz_localize(None)
    datas = datas.dt.normalize()

    ainda_na = datas.isna()
    if ainda_na.any():
        datas_full = pd.to_datetime(texto[ainda_na], dayfirst=True, errors="coerce")
        if getattr(datas_full.dt, "tz", None) is not None:
            datas_full = datas_full.dt.tz_convert(TZ_BR).dt.tz_localize(None)
        datas.loc[ainda_na] = datas_full.dt.normalize()

    pendente = datas.isna() & texto.ne("") & (~texto.str.lower().isin(["nan", "nat", "none", "null", "-"]))
    if pendente.any():
        nums = pd.to_numeric(texto_data[pendente].str.replace(",", ".", regex=False), errors="coerce")

        mask_serial = nums.notna() & (nums > 1000)
        if mask_serial.any():
            datas.loc[nums[mask_serial].index] = (
                pd.Timestamp("1899-12-30") + pd.to_timedelta(nums[mask_serial], unit="D")
            ).dt.normalize()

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


def render_filtros_padrao(df_base, prefixo):
    """
    Aplica exatamente os mesmos filtros e regras da aba Histórico:
    - Mês (ano_mes_hosp) decrescente
    - Data (dia_hosp > 0) crescente
    - Setor (local) alfabético
    - Colaborador (colaborador) alfabético
    """
    meses_disp = sorted(
        [m for m in df_base["ano_mes_hosp"].dropna().unique().tolist() if str(m).strip()],
        reverse=True,
    )
    dias_disp = sorted(
        [int(d) for d in df_base["dia_hosp"].dropna().unique().tolist() if int(d) > 0]
    )
    setores_disp = sorted(
        [s for s in df_base["local"].dropna().unique().tolist() if str(s).strip()]
    )
    colabs_disp = sorted(
        [c for c in df_base["colaborador"].dropna().unique().tolist() if str(c).strip()]
    )

    f1, f2, f3, f4 = st.columns(4)
    with f1:
        mes_sel = st.multiselect("Mês", options=meses_disp, placeholder="Todos os meses", key=f"{prefixo}_mes")
    with f2:
        dia_sel = st.multiselect("Data", options=dias_disp, placeholder="Todas as datas", key=f"{prefixo}_dia")
    with f3:
        setor_sel = st.multiselect("Setor", options=setores_disp, placeholder="Todos os setores", key=f"{prefixo}_setor")
    with f4:
        colab_sel = st.multiselect("Colaborador", options=colabs_disp, placeholder="Todos os colaboradores", key=f"{prefixo}_colab")

    mask = pd.Series(True, index=df_base.index)
    if mes_sel:
        mask &= df_base["ano_mes_hosp"].isin(mes_sel)
    if dia_sel:
        mask &= df_base["dia_hosp"].isin(dia_sel)
    if setor_sel:
        mask &= df_base["local"].isin(setor_sel)
    if colab_sel:
        mask &= df_base["colaborador"].isin(colab_sel)

    return mask, {
        "mes": mes_sel,
        "dia": dia_sel,
        "setor": setor_sel,
        "colaborador": colab_sel,
    }


@st.cache_data(ttl=600)
def carregar_dados():
    df = pd.read_excel(ARQUIVO, sheet_name=ABA_BASE, skiprows=4, engine="openpyxl")

    col_a = df.iloc[:, 0]
    col_c = df.iloc[:, 2].fillna("").astype(str)
    col_d = limpar_valor(df.iloc[:, 3])
    col_e = df.iloc[:, 4]
    col_f = df.iloc[:, 5].fillna("Não informado").astype(str).str.strip()
    col_i = df.iloc[:, 8].fillna("").astype(str)
    col_k = df.iloc[:, 10].fillna("Não informado").astype(str).str.strip()

    col_dias_local = obter_coluna_por_nome(
        df,
        ["DIas Local Atual", "Dias Local Atual", "Dias no Local Atual"],
        fallback_idx=6,
    )
    col_dias_total = obter_coluna_por_nome(
        df,
        ["Dias Total", "Dias Totais", "Total Dias"],
    )

    dias_local_atual = limpar_numero(col_dias_local)
    dias_total = limpar_numero(col_dias_total)

    agora_br = datetime.now(TZ_BR)
    hoje = pd.Timestamp(agora_br.year, agora_br.month, agora_br.day)

    mask_validas = col_a.notna() & (col_a.astype(str).str.strip() != "")
    mask_data_e = obter_mask_coluna_e(col_e, hoje)
    mask_final = mask_validas & mask_data_e

    datas_hosp = parse_datas_coluna_e(col_e)
    ano_mes_hosp = datas_hosp.dt.strftime("%Y-%m").fillna("")
    dia_hosp = datas_hosp.dt.day.fillna(0).astype(int)

    base = pd.DataFrame({
        "conta_id": col_a.astype(str).str.strip(),
        "convenio": col_c,
        "valor": col_d,
        "dt_ini_hosp": datas_hosp.dt.strftime("%Y-%m-%d").fillna(""),
        "ano_mes_hosp": ano_mes_hosp,
        "dia_hosp": dia_hosp,
        "local": col_f,
        "dias": dias_local_atual.fillna(0.0),
        "dias_local_atual": dias_local_atual,
        "dias_total": dias_total,
        "status_col_i": col_i,
        "colaborador": col_k,
    })

    return df[mask_final].copy(), base[mask_final].copy()


@st.cache_data(ttl=600)
def carregar_emails():
    try:
        df_emails = pd.read_excel(ARQUIVO, sheet_name=ABA_EMAILS, engine="openpyxl")
        nomes = df_emails.iloc[:, 0].fillna("").astype(str).str.strip().str.upper()
        emails = df_emails.iloc[:, 1].fillna("").astype(str).str.strip()
        return {n: e for n, e in zip(nomes, emails) if n and "@" in e}
    except Exception:
        return {}


def carregar_log_envios():
    """Retorna {conta_id: data_envio_email} com o último envio registrado por conta."""
    if not os.path.exists(ARQUIVO_LOG_EMAILS):
        return {}
    try:
        df_log = pd.read_csv(ARQUIVO_LOG_EMAILS, dtype=str).fillna("")
        if "conta_id" not in df_log.columns or "data_envio_email" not in df_log.columns:
            return {}
        df_log["conta_id"] = df_log["conta_id"].str.strip()
        df_log["data_envio_email"] = df_log["data_envio_email"].str.strip()
        df_log = df_log[df_log["conta_id"].ne("") & df_log["data_envio_email"].ne("")]
        df_log = df_log.drop_duplicates(subset=["conta_id"], keep="last")
        return dict(zip(df_log["conta_id"], df_log["data_envio_email"]))
    except Exception:
        return {}


def registrar_envios_email(contas_ids, remetente, destinatario, data_envio_str):
    """Persiste a data de envio por conta_id em log_envios_email.csv."""
    colunas = ["conta_id", "data_envio_email", "remetente", "destinatario"]
    if os.path.exists(ARQUIVO_LOG_EMAILS):
        try:
            df_atual = pd.read_csv(ARQUIVO_LOG_EMAILS, dtype=str).fillna("")
            for col in colunas:
                if col not in df_atual.columns:
                    df_atual[col] = ""
            df_atual = df_atual[colunas]
        except Exception:
            df_atual = pd.DataFrame(columns=colunas)
    else:
        df_atual = pd.DataFrame(columns=colunas)

    novos = pd.DataFrame({
        "conta_id": [str(cid).strip() for cid in contas_ids if str(cid).strip()],
        "data_envio_email": data_envio_str,
        "remetente": remetente,
        "destinatario": destinatario,
    })
    if novos.empty:
        return

    combinado = (
        pd.concat([df_atual, novos], ignore_index=True)
        .drop_duplicates(subset=["conta_id"], keep="last")
        .reset_index(drop=True)
    )
    combinado.to_csv(ARQUIVO_LOG_EMAILS, index=False)


def carregar_historico_raw():
    colunas_padrao = [
        "snapshot_id",
        "data_snapshot",
        "ano_mes",
        "dia",
        "dt_ini_hosp",
        "ano_mes_hosp",
        "dia_hosp",
        "conta_id",
        "convenio",
        "valor",
        "local",
        "dias",
        "dias_local_atual",
        "dias_total",
        "status_col_i",
        "colaborador",
    ]
    if not os.path.exists(ARQUIVO_HISTORICO):
        return pd.DataFrame(columns=colunas_padrao)

    df_h = pd.read_csv(
        ARQUIVO_HISTORICO,
        dtype={"conta_id": str, "ano_mes": str, "ano_mes_hosp": str, "dt_ini_hosp": str},
    )
    for col in colunas_padrao:
        if col not in df_h.columns:
            df_h[col] = pd.NA if col in ("dias_local_atual", "dias_total") else ""

    datas_h = parse_datas_coluna_e(df_h["dt_ini_hosp"])
    mask_dt_h = datas_h.notna()
    if mask_dt_h.any():
        df_h.loc[mask_dt_h, "dt_ini_hosp"] = datas_h[mask_dt_h].dt.strftime("%Y-%m-%d")
        df_h.loc[mask_dt_h, "ano_mes_hosp"] = datas_h[mask_dt_h].dt.strftime("%Y-%m")
        df_h.loc[mask_dt_h, "dia_hosp"] = datas_h[mask_dt_h].dt.day.astype(int)

    df_h["valor"] = pd.to_numeric(df_h["valor"], errors="coerce").fillna(0.0)
    df_h["dias"] = pd.to_numeric(df_h["dias"], errors="coerce").fillna(0.0)
    df_h["dias_local_atual"] = pd.to_numeric(df_h["dias_local_atual"], errors="coerce").fillna(df_h["dias"])
    df_h["dias_total"] = pd.to_numeric(df_h["dias_total"], errors="coerce")
    df_h["dia"] = pd.to_numeric(df_h["dia"], errors="coerce").fillna(0).astype(int)
    df_h["dia_hosp"] = pd.to_numeric(df_h["dia_hosp"], errors="coerce").fillna(0).astype(int)
    return df_h


def registrar_snapshot_historico(base_df, momento=None, forcar=False):
    """
    Salva um snapshot diário (idealmente por volta das 23h) com os dados atuais do app.
    Evita duplicar snapshot do mesmo dia a menos que forcar=True.
    Mantém cada conta_id única na visão aberta substituindo pela mais recente.
    """
    agora = momento or datetime.now(TZ_BR)
    data_str = agora.strftime("%Y-%m-%d")
    snapshot_id = agora.strftime("%Y-%m-%d %H:%M:%S")
    ano_mes = agora.strftime("%Y-%m")
    dia_num = int(agora.day)

    hist_atual = carregar_historico_raw()
    if not forcar and not hist_atual.empty:
        ja_existe_hoje = hist_atual["data_snapshot"].astype(str).str.startswith(data_str).any()
        if ja_existe_hoje:
            return False, f"Snapshot de {agora.strftime('%d/%m/%Y')} já registrado."

    if base_df.empty:
        return False, "Não há contas ativas para salvar no histórico."

    dias_local = pd.to_numeric(base_df["dias_local_atual"], errors="coerce")
    dias_tot = pd.to_numeric(base_df["dias_total"], errors="coerce")

    novo_bloco = pd.DataFrame({
        "snapshot_id": snapshot_id,
        "data_snapshot": snapshot_id,
        "ano_mes": ano_mes,
        "dia": dia_num,
        "dt_ini_hosp": base_df["dt_ini_hosp"].astype(str),
        "ano_mes_hosp": base_df["ano_mes_hosp"].astype(str),
        "dia_hosp": pd.to_numeric(base_df["dia_hosp"], errors="coerce").fillna(0).astype(int),
        "conta_id": base_df["conta_id"].astype(str).str.strip(),
        "convenio": base_df["convenio"].astype(str),
        "valor": pd.to_numeric(base_df["valor"], errors="coerce").fillna(0.0),
        "local": base_df["local"].astype(str).str.strip(),
        "dias": dias_local.fillna(0.0),
        "dias_local_atual": dias_local,
        "dias_total": dias_tot,
        "status_col_i": base_df["status_col_i"].astype(str),
        "colaborador": base_df["colaborador"].astype(str).str.strip(),
    })

    combinado = (
        pd.concat([hist_atual, novo_bloco], ignore_index=True)
        .sort_values(["snapshot_id", "dias"])
        .drop_duplicates(subset=["conta_id"], keep="last")
        .sort_values(["snapshot_id", "conta_id"])
        .reset_index(drop=True)
    )
    combinado.to_csv(ARQUIVO_HISTORICO, index=False)
    return True, f"Snapshot salvo ({len(combinado)} contas únicas) em {snapshot_id}."


def processar_historico_e_finalizacoes(df_hist):
    """
    - Mantém visão aberta sequencial sem duplicar conta_id (sempre o registro mais recente).
    - Calcula as médias de Dias Local Atual e Dias Total (geral e contas fechadas).
    """
    if df_hist.empty:
        aberta = df_hist.copy()
        fechada = pd.DataFrame(columns=[
            "ano_mes_hosp",
            "colaborador",
            "qtd_contas",
            "media_dias_local",
            "media_dias_total",
            "media_dias_local_fechadas",
            "media_dias_total_fechadas",
            "qtd_finalizadas",
        ])
        finalizadas = pd.DataFrame(columns=[
            "conta_id",
            "colaborador",
            "local",
            "ano_mes_hosp",
            "dia_hosp",
            "dt_ini_hosp",
            "data_finalizacao",
            "dias_local_atual",
            "dias_total",
            "valor",
        ])
        return aberta, fechada, finalizadas

    aberta = (
        df_hist.sort_values(["snapshot_id", "dias"])
        .drop_duplicates(subset=["conta_id"], keep="last")
        .sort_values(["snapshot_id", "conta_id"])
        .reset_index(drop=True)
    )

    ultimas_por_conta = aberta.copy()

    snapshots = sorted(aberta["snapshot_id"].unique().tolist())
    registros_finalizados = []

    for i in range(1, len(snapshots)):
        snap_ant = snapshots[i - 1]
        snap_atual = snapshots[i]

        df_ant = aberta[aberta["snapshot_id"] == snap_ant]
        df_atual = aberta[aberta["snapshot_id"] == snap_atual]

        ids_atuais = set(df_atual["conta_id"].unique())
        sumiram = df_ant[~df_ant["conta_id"].isin(ids_atuais)]

        for _, row in sumiram.iterrows():
            val_local = pd.to_numeric(row["dias_local_atual"], errors="coerce")
            val_total = pd.to_numeric(row["dias_total"], errors="coerce")
            registros_finalizados.append({
                "conta_id": row["conta_id"],
                "colaborador": row["colaborador"],
                "local": row["local"],
                "ano_mes_hosp": str(row["ano_mes_hosp"]),
                "dia_hosp": int(row["dia_hosp"]),
                "dt_ini_hosp": str(row["dt_ini_hosp"]),
                "data_finalizacao": snap_atual,
                "dias_local_atual": float(val_local) if pd.notna(val_local) else float("nan"),
                "dias_total": float(val_total) if pd.notna(val_total) else float("nan"),
                "valor": float(row["valor"]),
            })

    finalizadas = pd.DataFrame(registros_finalizados)

    agg_contas = (
        ultimas_por_conta.groupby(["ano_mes_hosp", "colaborador"], as_index=False)
        .agg(
            qtd_contas=("conta_id", "count"),
            media_dias_local=("dias_local_atual", "mean"),
            media_dias_total=("dias_total", "mean"),
        )
    )

    if not finalizadas.empty:
        agg_fin = (
            finalizadas.groupby(["ano_mes_hosp", "colaborador"], as_index=False)
            .agg(
                media_dias_local_fechadas=("dias_local_atual", "mean"),
                media_dias_total_fechadas=("dias_total", "mean"),
                qtd_finalizadas=("conta_id", "count"),
            )
        )
        fechada = pd.merge(agg_contas, agg_fin, on=["ano_mes_hosp", "colaborador"], how="left")
    else:
        fechada = agg_contas.copy()
        fechada["media_dias_local_fechadas"] = pd.NA
        fechada["media_dias_total_fechadas"] = pd.NA
        fechada["qtd_finalizadas"] = 0

    fechada["media_dias_local"] = pd.to_numeric(fechada["media_dias_local"], errors="coerce").round(1)
    fechada["media_dias_total"] = pd.to_numeric(fechada["media_dias_total"], errors="coerce").round(1)
    fechada["media_dias_local_fechadas"] = pd.to_numeric(fechada["media_dias_local_fechadas"], errors="coerce").round(1)
    fechada["media_dias_total_fechadas"] = pd.to_numeric(fechada["media_dias_total_fechadas"], errors="coerce").round(1)
    fechada["qtd_finalizadas"] = fechada["qtd_finalizadas"].fillna(0).astype(int)
    fechada = fechada.sort_values(["ano_mes_hosp", "qtd_contas"], ascending=[False, False]).reset_index(drop=True)

    return aberta, fechada, finalizadas


def gerar_anexo_excel(df_filtrado):
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_filtrado.to_excel(writer, index=False, sheet_name="Contas")
    return buffer.getvalue()


def gerar_corpo_html(colaborador, qtd, df_contas_colab):
    texto_escapado = html.escape(MENSAGEM_PADRAO.format(colaborador=colaborador, qtd=qtd)).replace("\n", "<br>")
    ths = "".join(
        f"<th style='border:1px solid #ccc;padding:6px 8px;background:#f2f4f8;text-align:left;white-space:nowrap;'>{html.escape(str(c))}</th>"
        for c in df_contas_colab.columns
    )
    linhas_html = []
    for _, row in df_contas_colab.iterrows():
        tds = "".join(
            f"<td style='border:1px solid #ccc;padding:5px 8px;white-space:nowrap;'>{html.escape('' if pd.isna(v) else str(v))}</td>"
            for v in row
        )
        linhas_html.append(f"<tr>{tds}</tr>")
    return (
        "<div style='font-family:Arial,sans-serif;font-size:13px;color:#222;'>"
        f"<p>{texto_escapado}</p>"
        "<table style='border-collapse:collapse;width:100%;font-size:12px;'>"
        f"<thead><tr>{ths}</tr></thead>"
        f"<tbody>{''.join(linhas_html)}</tbody>"
        "</table></div>"
    )


def obter_secret_seguro(chave, padrao=""):
    try:
        return str(st.secrets.get(chave, padrao) or padrao)
    except Exception:
        return padrao


def montar_mensagem_email(remetente, destinatario, colaborador, df_contas_colab):
    agora = datetime.now(TZ_BR)
    data_hoje = agora.strftime("%d/%m/%Y")
    qtd = len(df_contas_colab)

    assunto = ASSUNTO_PADRAO.format(colaborador=colaborador, data=data_hoje)
    corpo_texto = MENSAGEM_PADRAO.format(colaborador=colaborador, qtd=qtd, data=data_hoje)
    corpo_html = gerar_corpo_html(colaborador, qtd, df_contas_colab)
    anexo_bytes = gerar_anexo_excel(df_contas_colab)
    nome_anexo = f"Contas_{colaborador.replace(' ', '_')}_{agora.strftime('%Y%m%d')}.xlsx"

    msg = EmailMessage()
    msg["From"] = remetente
    msg["To"] = destinatario
    msg["Subject"] = assunto
    msg.set_content(corpo_texto)
    msg.add_alternative(corpo_html, subtype="html")
    msg.add_attachment(
        anexo_bytes,
        maintype="application",
        subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=nome_anexo,
    )
    return msg, nome_anexo


def enviar_emails_automaticamente(
    colabs_selecionados,
    base_df,
    df_orig,
    emails_map,
    so_mais_10,
    remetente,
    smtp_server,
    smtp_port,
    smtp_user,
    smtp_password,
    usar_ssl,
    simulacao,
):
    resultados = []
    mensagens_para_enviar = []
    enviou_algum_real = False

    for colab in colabs_selecionados:
        mask_colab = base_df["colaborador"] == colab
        if so_mais_10:
            mask_colab &= base_df["dias"] > 10

        df_colab = df_orig[mask_colab].drop(columns=["Data Envio Email"], errors="ignore")
        ids_colab = base_df.loc[mask_colab, "conta_id"].astype(str).tolist()

        if df_colab.empty:
            resultados.append((colab, "Sem contas para enviar com o filtro atual.", "ignorado"))
            continue

        email_dest = emails_map.get(colab.upper(), "").strip()
        if not email_dest or "@" not in email_dest:
            resultados.append((colab, "Envio bloqueado: e-mail não cadastrado na aba 'emails'.", "bloqueado"))
            continue

        msg, nome_anexo = montar_mensagem_email(remetente, email_dest, colab, df_colab)
        mensagens_para_enviar.append((colab, email_dest, len(df_colab), nome_anexo, msg, ids_colab))

    if not mensagens_para_enviar:
        return resultados, False

    if simulacao:
        for colab, email_dest, qtd, nome_anexo, _, _ in mensagens_para_enviar:
            resultados.append((
                colab,
                f"[Simulação] De: {remetente} -> Para: {email_dest} | {qtd} contas | corpo HTML + anexo '{nome_anexo}' (não grava Data Envio Email)",
                "ok",
            ))
        return resultados, False

    try:
        porta = int(smtp_port)
        if usar_ssl:
            server = smtplib.SMTP_SSL(smtp_server, porta, timeout=30)
        else:
            server = smtplib.SMTP(smtp_server, porta, timeout=30)
            server.ehlo()
            server.starttls()
            server.ehlo()

        with server:
            usuario_login = smtp_user.strip() or remetente
            if usuario_login and smtp_password:
                server.login(usuario_login, smtp_password)

            for colab, email_dest, qtd, nome_anexo, msg, ids_colab in mensagens_para_enviar:
                try:
                    server.send_message(msg)
                    data_envio_str = datetime.now(TZ_BR).strftime("%d/%m/%Y %H:%M")
                    registrar_envios_email(ids_colab, remetente, email_dest, data_envio_str)
                    enviou_algum_real = True
                    resultados.append((
                        colab,
                        f"Enviado de {remetente} para {email_dest} ({qtd} contas + '{nome_anexo}') em {data_envio_str}",
                        "ok",
                    ))
                except Exception as exc:
                    resultados.append((colab, f"Erro ao enviar para {email_dest}: {exc}", "erro"))
    except Exception as exc:
        for colab, email_dest, _, _, _, _ in mensagens_para_enviar:
            resultados.append((colab, f"Falha na conexão SMTP ({smtp_server}:{smtp_port}) para {email_dest}: {exc}", "erro"))

    return resultados, enviou_algum_real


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

df_original_raw, base_raw = carregar_dados()

# Aplica a coluna "Data Envio Email" e o status "Email Enviado" fora do cache para refletir envios imediatamente
mapa_log_envios = carregar_log_envios()
base = base_raw.copy()
df_original = df_original_raw.copy()
datas_envio_serie = base["conta_id"].map(mapa_log_envios).fillna("")
base["data_envio_email"] = datas_envio_serie
base["email_enviado"] = datas_envio_serie.apply(lambda x: "Sim" if str(x).strip() else "Não")
df_original["Data Envio Email"] = datas_envio_serie.values

# Captura automática na janela das 23h (23:00 às 23:59) antes da atualização diária seguinte
if agora_br.hour == 23:
    registrar_snapshot_historico(base, agora_br, forcar=False)

mapa_emails = carregar_emails()

# --- ABAS PRINCIPAIS ---
aba_dashboard, aba_contas, aba_historico = st.tabs([
    "Dashboard Geral",
    "Todas as Contas & Envios",
    "Histórico",
])


# ==========================================
# ABA 1: DASHBOARD GERAL
# ==========================================
with aba_dashboard:
    mask_dash, _ = render_filtros_padrao(base, "dash")
    base_dash = base[mask_dash]
    df_orig_dash = df_original[mask_dash]

    st.subheader("Dia Hoje — Resumo Geral")

    qtd_total = len(base_dash)
    valor_total = base_dash["valor"].sum()

    mask_mais_10 = base_dash["dias"] > 10
    qtd_mais_10 = int(mask_mais_10.sum())
    valor_mais_10 = base_dash.loc[mask_mais_10, "valor"].sum()

    mask_devolu = base_dash["status_col_i"].str.contains("DEVOLU", case=False, na=False)
    qtd_devolu = int(mask_devolu.sum())
    valor_devolu = base_dash.loc[mask_devolu, "valor"].sum()

    media_dias_local_dash = media_valida(base_dash["dias_local_atual"])
    media_dias_total_dash = media_valida(base_dash["dias_total"])

    m1, m2, m3, m4, m5 = st.columns(5)
    m1.metric("Contas Total (Qtd)", f"{qtd_total:,}".replace(",", "."), f"Valor: {formatar_brl(valor_total)}")
    m2.metric("Contas +10 Dias (Qtd)", f"{qtd_mais_10:,}".replace(",", "."), f"Valor: {formatar_brl(valor_mais_10)}", delta_color="inverse")
    m3.metric("Total Devoluções (Qtd)", f"{qtd_devolu:,}".replace(",", "."), f"Valor: {formatar_brl(valor_devolu)}", delta_color="inverse")
    m4.metric("Média Dias Local Atual", f"{media_dias_local_dash:.1f} dias" if media_dias_local_dash is not None else "—")
    m5.metric("Média Dias Total", f"{media_dias_total_dash:.1f} dias" if media_dias_total_dash is not None else "—")

    st.divider()

    col_esq, col_dir = st.columns(2)

    with col_esq:
        st.subheader("Volume Total de Contas por Colaborador")
        if base_dash.empty:
            st.info("Nenhuma conta encontrada para os filtros selecionados.")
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

    col_f_top1, col_f_top2 = st.columns([2, 2])
    with col_f_top1:
        somente_mais_10 = st.toggle("Somente contas +10 dias", value=False, key="contas_mais_10")
    with col_f_top2:
        email_enviado_sel = st.multiselect(
            "Email Enviado",
            options=["Sim", "Não"],
            placeholder="Todos (Sim e Não)",
            key="contas_email_enviado",
        )

    mask_padrao_contas, _ = render_filtros_padrao(base, "contas")

    mask_base_aba = mask_padrao_contas.copy()
    if email_enviado_sel:
        mask_base_aba &= base["email_enviado"].isin(email_enviado_sel)

    mask_tabela = mask_base_aba.copy()
    if somente_mais_10:
        mask_tabela &= base["dias"] > 10

    base_tabela = base[mask_tabela]
    df_exibir = df_original[mask_tabela]
    valor_filtrado = base_tabela["valor"].sum()
    media_dias_local_contas = media_valida(base_tabela["dias_local_atual"])
    media_dias_total_contas = media_valida(base_tabela["dias_total"])

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Contas Filtradas (Qtd)", f"{len(df_exibir):,}".replace(",", "."))
    c2.metric("Valor Total Filtrado", formatar_brl(valor_filtrado))
    c3.metric("Média Dias Local Atual", f"{media_dias_local_contas:.1f} dias" if media_dias_local_contas is not None else "—")
    c4.metric("Média Dias Total", f"{media_dias_total_contas:.1f} dias" if media_dias_total_contas is not None else "—")

    st.dataframe(df_exibir, use_container_width=True, hide_index=True)

    st.divider()

    st.subheader("Enviar E-mail para Colaboradores")

    base_envio = base[mask_base_aba]
    df_orig_envio = df_original[mask_base_aba]
    lista_colaboradores_envio = sorted(
        [c for c in base_envio["colaborador"].dropna().unique().tolist() if str(c).strip()]
    )

    if not mapa_emails:
        st.info(
            "A aba **'emails'** ainda não foi encontrada na planilha `Pasta1.xlsm` ou não tem e-mails válidos preenchidos. "
            "Quando você criá-la (Coluna A = Nome do Colaborador, Coluna B = E-mail), "
            "o app fará o vínculo automaticamente."
        )

    col_rem1, col_rem2, col_rem3 = st.columns([3, 2, 1])
    with col_rem1:
        email_remetente_input = st.text_input(
            "Seu e-mail remetente (qualquer usuário preenche aqui)",
            value="",
            placeholder="seu.nome@hospital.com.br",
            key="email_remetente_manual",
        )
    with col_rem2:
        smtp_server_input = st.text_input(
            "Servidor SMTP",
            value=obter_secret_seguro("SMTP_SERVER", "smtp.office365.com"),
            key="smtp_server_manual",
        )
    with col_rem3:
        smtp_port_input = st.text_input(
            "Porta",
            value=obter_secret_seguro("SMTP_PORT", "587"),
            key="smtp_port_manual",
        )

    col_auth1, col_auth2, col_auth3 = st.columns([2, 2, 1])
    with col_auth1:
        smtp_user_input = st.text_input(
            "Usuário SMTP (opcional — se vazio, usa o remetente)",
            value="",
            placeholder="Igual ao e-mail remetente",
            key="smtp_user_manual",
        )
    with col_auth2:
        smtp_password_input = st.text_input(
            "Senha / Senha de aplicativo",
            value=obter_secret_seguro("SMTP_PASSWORD", ""),
            type="password",
            key="smtp_password_manual",
        )
    with col_auth3:
        usar_ssl_input = st.checkbox("SSL (465)", value=False, key="smtp_ssl_manual")

    modo_simulacao_envio = st.checkbox(
        "Modo simulação (não dispara e-mails reais)",
        value=True,
        key="modo_simulacao_envio",
    )

    selecionar_todos = st.checkbox("Selecionar todos os colaboradores", value=False, key="contas_sel_todos")

    if selecionar_todos:
        colabs_envio = lista_colaboradores_envio
        st.caption(f"Todos os **{len(colabs_envio)}** colaboradores selecionados.")
    else:
        colabs_envio = st.multiselect(
            "Selecione os colaboradores que receberão o e-mail",
            options=lista_colaboradores_envio,
            placeholder="Escolha um ou mais colaboradores",
            key="contas_envio_colabs",
        )

    com_email_sel = sum(1 for c in colabs_envio if c.upper() in mapa_emails)
    sem_email_sel = len(colabs_envio) - com_email_sel
    st.caption(
        f"E-mails carregados da aba 'emails': **{len(mapa_emails)}** | "
        f"Selecionados com e-mail: **{com_email_sel}** | "
        f"Sem e-mail cadastrado: **{sem_email_sel}**"
    )

    if somente_mais_10:
        st.caption("Aviso: o filtro **Somente contas +10 dias** está ativo — o corpo e o anexo conterão apenas contas +10 dias.")

    remetente_limpo = email_remetente_input.strip()
    remetente_valido = "@" in remetente_limpo

    if st.button(
        "Enviar E-mail",
        type="primary",
        disabled=(len(colabs_envio) == 0 or not remetente_valido),
    ):
        resultados, enviou_algum_real = enviar_emails_automaticamente(
            colabs_selecionados=colabs_envio,
            base_df=base_envio,
            df_orig=df_orig_envio,
            emails_map=mapa_emails,
            so_mais_10=somente_mais_10,
            remetente=remetente_limpo,
            smtp_server=smtp_server_input.strip(),
            smtp_port=smtp_port_input.strip(),
            smtp_user=smtp_user_input.strip(),
            smtp_password=smtp_password_input,
            usar_ssl=usar_ssl_input,
            simulacao=modo_simulacao_envio,
        )
        st.session_state["ultimo_resultado_envio"] = resultados
        if enviou_algum_real:
            st.rerun()

    if st.session_state.get("ultimo_resultado_envio"):
        for colab, detalhe, status in st.session_state["ultimo_resultado_envio"]:
            if status == "ok":
                st.success(f"**{colab}**: {detalhe}")
            elif status in ("ignorado", "bloqueado"):
                st.warning(f"**{colab}**: {detalhe}")
            else:
                st.error(f"**{colab}**: {detalhe}")


# ==========================================
# ABA 3: HISTÓRICO
# ==========================================
with aba_historico:
    st.subheader("Histórico de Contas e Finalizações")

    col_acao1, col_acao2 = st.columns([2, 4])
    with col_acao1:
        if st.button("Salvar snapshot agora (teste/manual)"):
            ok_snap, msg_snap = registrar_snapshot_historico(base, agora_br, forcar=True)
            if ok_snap:
                st.success(msg_snap)
                st.rerun()
            else:
                st.warning(msg_snap)
    with col_acao2:
        st.caption(
            "Snapshots diários são gravados automaticamente quando o app roda às **23h** "
            "(ou manualmente pelo botão ao lado para testes)."
        )

    df_hist_raw = carregar_historico_raw()
    aberta_hist, fechada_hist, finalizadas_hist = processar_historico_e_finalizacoes(df_hist_raw)

    if aberta_hist.empty:
        st.info(
            "Ainda não há registros salvos no histórico. "
            "Clique em **Salvar snapshot agora (teste/manual)** para gerar o primeiro ponto de partida ou aguarde a captura das 23h."
        )
    else:
        mask_aberta, filtros_hist = render_filtros_padrao(aberta_hist, "hist")
        mes_sel = filtros_hist["mes"]
        dia_sel = filtros_hist["dia"]
        setor_sel = filtros_hist["setor"]
        colab_hist_sel = filtros_hist["colaborador"]

        aberta_filtrada = aberta_hist[mask_aberta].copy()

        mask_fin = pd.Series(True, index=finalizadas_hist.index) if not finalizadas_hist.empty else pd.Series(dtype=bool)
        if not finalizadas_hist.empty:
            if mes_sel:
                mask_fin &= finalizadas_hist["ano_mes_hosp"].isin(mes_sel)
            if dia_sel and "dia_hosp" in finalizadas_hist.columns:
                mask_fin &= finalizadas_hist["dia_hosp"].isin(dia_sel)
            if setor_sel:
                mask_fin &= finalizadas_hist["local"].isin(setor_sel)
            if colab_hist_sel:
                mask_fin &= finalizadas_hist["colaborador"].isin(colab_hist_sel)
        fin_filtrada = finalizadas_hist[mask_fin].copy() if not finalizadas_hist.empty else pd.DataFrame()

        # --- INDICADORES GERAIS (VISÃO HOSPITALAR: BACKLOG, VAZÃO, LEAD TIME E EXPOSIÇÃO) ---
        st.divider()
        ultimas_filtradas = aberta_filtrada.drop_duplicates(subset=["conta_id"], keep="last")
        ids_finalizadas_geral = set(finalizadas_hist["conta_id"].unique()) if not finalizadas_hist.empty else set()
        abertas_ativas = ultimas_filtradas[~ultimas_filtradas["conta_id"].isin(ids_finalizadas_geral)].copy()

        qtd_abertas_ativas = len(abertas_ativas)
        valor_aberto_ativo = abertas_ativas["valor"].sum() if not abertas_ativas.empty else 0.0

        qtd_finalizadas = len(fin_filtrada)
        valor_finalizado = fin_filtrada["valor"].sum() if not fin_filtrada.empty else 0.0

        total_base_fluxo = qtd_abertas_ativas + qtd_finalizadas
        taxa_finalizacao = (qtd_finalizadas / total_base_fluxo * 100.0) if total_base_fluxo > 0 else None

        mask_abertas_mais_10 = abertas_ativas["dias"] > 10 if not abertas_ativas.empty else pd.Series(dtype=bool)
        qtd_abertas_mais_10 = int(mask_abertas_mais_10.sum()) if not abertas_ativas.empty else 0
        valor_abertas_mais_10 = abertas_ativas.loc[mask_abertas_mais_10, "valor"].sum() if qtd_abertas_mais_10 > 0 else 0.0
        pct_abertas_mais_10 = (qtd_abertas_mais_10 / qtd_abertas_ativas * 100.0) if qtd_abertas_ativas > 0 else 0.0

        # Médias e medianas: Dias Local Atual e Dias Total
        media_local_abertas = media_valida(abertas_ativas["dias_local_atual"]) if not abertas_ativas.empty else None
        mediana_local_abertas = mediana_valida(abertas_ativas["dias_local_atual"]) if not abertas_ativas.empty else None

        media_total_abertas = media_valida(abertas_ativas["dias_total"]) if not abertas_ativas.empty else None
        mediana_total_abertas = mediana_valida(abertas_ativas["dias_total"]) if not abertas_ativas.empty else None

        media_local_fin = media_valida(fin_filtrada["dias_local_atual"]) if not fin_filtrada.empty else None
        mediana_local_fin = mediana_valida(fin_filtrada["dias_local_atual"]) if not fin_filtrada.empty else None

        media_total_fin = media_valida(fin_filtrada["dias_total"]) if not fin_filtrada.empty else None
        mediana_total_fin = mediana_valida(fin_filtrada["dias_total"]) if not fin_filtrada.empty else None

        media_local_geral = media_valida(ultimas_filtradas["dias_local_atual"]) if not ultimas_filtradas.empty else None
        media_total_geral = media_valida(ultimas_filtradas["dias_total"]) if not ultimas_filtradas.empty else None

        ticket_medio_aberto = (valor_aberto_ativo / qtd_abertas_ativas) if qtd_abertas_ativas > 0 else None
        ticket_medio_fin = (valor_finalizado / qtd_finalizadas) if qtd_finalizadas > 0 else None

        # Linha 1: Volume, Vazão e Aging Crítico
        k1, k2, k3, k4 = st.columns(4)
        k1.metric(
            "Contas em Aberto (Ativas)",
            f"{qtd_abertas_ativas:,}".replace(",", "."),
            f"Valor: {formatar_brl(valor_aberto_ativo)}",
        )
        k2.metric(
            "Contas Finalizadas",
            f"{qtd_finalizadas:,}".replace(",", "."),
            f"Valor: {formatar_brl(valor_finalizado)}",
        )
        k3.metric(
            "Taxa de Finalização (Vazão)",
            f"{taxa_finalizacao:.1f}%" if taxa_finalizacao is not None else "—",
            f"Base total: {total_base_fluxo:,} contas".replace(",", "."),
        )
        k4.metric(
            "Backlog Crítico (+10 dias)",
            f"{qtd_abertas_mais_10:,}".replace(",", "."),
            f"{pct_abertas_mais_10:.1f}% do aberto | {formatar_brl(valor_abertas_mais_10)}",
            delta_color="inverse",
        )

        # Linha 2: Dias Local Atual e Dias Total (Em Aberto vs. Finalizadas)
        k5, k6, k7, k8 = st.columns(4)
        k5.metric(
            "Média Dias Local Atual (Em Aberto)",
            f"{media_local_abertas:.1f} dias" if media_local_abertas is not None else "—",
            f"Mediana: {mediana_local_abertas:.1f} dias" if mediana_local_abertas is not None else "Sem contas em aberto",
        )
        k6.metric(
            "Média Dias Total (Em Aberto)",
            f"{media_total_abertas:.1f} dias" if media_total_abertas is not None else "—",
            f"Mediana: {mediana_total_abertas:.1f} dias" if mediana_total_abertas is not None else "Sem dados de Dias Total",
        )
        k7.metric(
            "Média Dias Local Atual (Finalizadas)",
            f"{media_local_fin:.1f} dias" if media_local_fin is not None else "—",
            f"Mediana: {mediana_local_fin:.1f} dias" if mediana_local_fin is not None else "Sem finalizações no filtro",
        )
        k8.metric(
            "Média Dias Total (Finalizadas)",
            f"{media_total_fin:.1f} dias" if media_total_fin is not None else "—",
            f"Mediana: {mediana_total_fin:.1f} dias" if mediana_total_fin is not None else "Sem dados de Dias Total",
        )

        # Linha 3: Médias Gerais e Ticket Médio
        k9, k10, k11 = st.columns(3)
        k9.metric(
            "Média Dias Local Atual (Geral)",
            f"{media_local_geral:.1f} dias" if media_local_geral is not None else "—",
            f"{len(ultimas_filtradas):,} contas rastreadas".replace(",", "."),
        )
        k10.metric(
            "Média Dias Total (Geral)",
            f"{media_total_geral:.1f} dias" if media_total_geral is not None else "—",
            f"{len(ultimas_filtradas):,} contas rastreadas".replace(",", "."),
        )
        k11.metric(
            "Ticket Médio (Em Aberto)",
            formatar_brl(ticket_medio_aberto) if ticket_medio_aberto is not None else "—",
            f"Finalizadas: {formatar_brl(ticket_medio_fin)}" if ticket_medio_fin is not None else "Finalizadas: —",
        )

        # --- RANKING DE COLABORADORES (QTD + MÉDIA DE DIAS) ---
        st.subheader("Ranking de Colaboradores (Quantidade de Contas e Média de Dias)")

        if ultimas_filtradas.empty:
            st.info("Nenhuma conta encontrada para os filtros selecionados.")
        else:
            ranking = (
                ultimas_filtradas.groupby("colaborador", as_index=False)
                .agg(
                    Qtd_Contas=("conta_id", "count"),
                    Media_Dias_Local=("dias_local_atual", "mean"),
                    Media_Dias_Total=("dias_total", "mean"),
                )
                .sort_values(by="Qtd_Contas", ascending=False)
                .reset_index(drop=True)
            )
            ranking["Media_Dias_Local"] = pd.to_numeric(ranking["Media_Dias_Local"], errors="coerce").round(1)
            ranking["Media_Dias_Total"] = pd.to_numeric(ranking["Media_Dias_Total"], errors="coerce").round(1)
            ranking["Posição"] = ranking.index + 1

            fig_rank = px.bar(
                ranking,
                x="colaborador",
                y="Qtd_Contas",
                text="Qtd_Contas",
                hover_data=["Media_Dias_Local", "Media_Dias_Total"],
                labels={
                    "colaborador": "Colaborador",
                    "Qtd_Contas": "Quantidade de Contas",
                    "Media_Dias_Local": "Média Dias Local Atual",
                    "Media_Dias_Total": "Média Dias Total",
                },
            )
            fig_rank.update_traces(textposition="outside")
            st.plotly_chart(fig_rank, use_container_width=True)

            ranking_exibir = ranking[["Posição", "colaborador", "Qtd_Contas", "Media_Dias_Local", "Media_Dias_Total"]].copy()
            ranking_exibir.columns = [
                "Posição",
                "Colaborador",
                "Qtd. de Contas",
                "Média Dias Local Atual",
                "Média Dias Total",
            ]
            st.dataframe(ranking_exibir, use_container_width=True, hide_index=True)

        st.divider()

        # --- VISÃO FECHADA (POR MÊS E COLABORADOR) ---
        st.subheader("Visão Fechada — Contas e Média de Dias por Mês e Colaborador")
        fechada_filtrada = fechada_hist.copy()
        if mes_sel:
            fechada_filtrada = fechada_filtrada[fechada_filtrada["ano_mes_hosp"].isin(mes_sel)]
        if colab_hist_sel:
            fechada_filtrada = fechada_filtrada[fechada_filtrada["colaborador"].isin(colab_hist_sel)]

        if fechada_filtrada.empty:
            st.info("Nenhum dado na visão fechada para os filtros selecionados.")
        else:
            fechada_exibir = fechada_filtrada[[
                "ano_mes_hosp",
                "colaborador",
                "qtd_contas",
                "media_dias_local",
                "media_dias_total",
                "media_dias_local_fechadas",
                "media_dias_total_fechadas",
                "qtd_finalizadas",
            ]].copy()
            fechada_exibir.columns = [
                "Mês (AAAA-MM)",
                "Colaborador",
                "Soma Qtd. de Contas",
                "Média Dias Local Atual",
                "Média Dias Total",
                "Média Dias Local (Fechadas)",
                "Média Dias Total (Fechadas)",
                "Contas Fechadas",
            ]
            st.dataframe(fechada_exibir, use_container_width=True, hide_index=True)

        st.divider()

        # --- VISÃO ABERTA (SEQUENCIAL) ---
        st.subheader("Visão Aberta — Dados Sequenciais")
        st.dataframe(aberta_filtrada, use_container_width=True, hide_index=True)
