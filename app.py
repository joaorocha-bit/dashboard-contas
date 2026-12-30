import base64
import html
import io
import os
import posixpath
import re
import requests
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime
from xml.sax.saxutils import escape as xml_escape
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
ARQUIVO_EMAILS_OVERRIDE = "emails_override.csv"
# Cole aqui a URL do seu Web App do Google Apps Script (ou configure em st.secrets["GMAIL_WEBHOOK_URL"])
GMAIL_WEBHOOK_URL = "https://script.google.com/macros/s/AKfycby4YwXJVj-1w8NLMIPioWs9Ppgva4oOzpml2sSRvKMg2NUXmUOIZxIwZVvEuP9nmR936A/exec"
TZ_BR = ZoneInfo("America/Sao_Paulo")

ASSUNTO_PADRAO = "Controle de Contas - {colaborador} ({data})"
MENSAGEM_PADRAO = (
    "Olá, {colaborador}.\n\n"
    "Segue abaixo a relação das suas contas para acompanhamento ({qtd} contas), "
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


# ==========================================
# CAMADA DE PERSISTÊNCIA E GESTÃO DE E-MAILS
# (Excel .xlsm seguro + GitHub Sync + Modal)
# ==========================================
EMAIL_REGEX = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")


def email_valido(email_str):
    e = str(email_str or "").strip()
    if not e:
        return True
    return bool(EMAIL_REGEX.match(e))


@st.cache_data(ttl=600)
def carregar_todos_colaboradores_excel():
    """
    Lê todos os colaboradores distintos da aba principal do Excel (sem o corte de data),
    para que nenhum colaborador fique de fora da janela de cadastro de e-mails.
    """
    try:
        df = pd.read_excel(ARQUIVO, sheet_name=ABA_BASE, skiprows=4, engine="openpyxl")
        if df.shape[1] <= 10:
            return []
        col_k = df.iloc[:, 10].dropna().astype(str).str.strip()
        nomes = [
            n for n in col_k.unique().tolist()
            if n and n.upper() not in ("NÃO INFORMADO", "NAO INFORMADO", "NAN", "NONE")
        ]
        return sorted(nomes, key=lambda s: s.lower())
    except Exception:
        return []


@st.cache_data(ttl=600)
def carregar_emails_excel():
    """Retorna (nomes_display_por_chave, emails_por_chave) lidos da aba 'emails' do Excel."""
    nomes_display = {}
    emails_map = {}
    try:
        df_emails = pd.read_excel(ARQUIVO, sheet_name=ABA_EMAILS, engine="openpyxl")
        if df_emails.shape[1] < 1:
            return nomes_display, emails_map
        col_nome = df_emails.iloc[:, 0].fillna("").astype(str).str.strip()
        col_email = (
            df_emails.iloc[:, 1].fillna("").astype(str).str.strip()
            if df_emails.shape[1] >= 2
            else pd.Series("", index=df_emails.index)
        )
        for nome_orig, email in zip(col_nome, col_email):
            chave = nome_orig.upper()
            if not chave:
                continue
            nomes_display[chave] = nome_orig
            emails_map[chave] = email
    except Exception:
        pass
    return nomes_display, emails_map


def carregar_emails_override():
    """Lê fallback local caso Pasta1.xlsm estivesse bloqueado pelo Excel ao salvar."""
    if not os.path.exists(ARQUIVO_EMAILS_OVERRIDE):
        return {}, {}
    try:
        df_ov = pd.read_csv(ARQUIVO_EMAILS_OVERRIDE, dtype=str).fillna("")
        nomes_display = {}
        emails_map = {}
        for _, row in df_ov.iterrows():
            nome_orig = str(row.get("colaborador", "")).strip()
            chave = nome_orig.upper()
            if not chave:
                continue
            nomes_display[chave] = nome_orig
            emails_map[chave] = str(row.get("email", "")).strip()
        return nomes_display, emails_map
    except Exception:
        return {}, {}


def salvar_emails_override(lista_linhas):
    df_ov = pd.DataFrame(lista_linhas, columns=["colaborador", "email"])
    df_ov.to_csv(ARQUIVO_EMAILS_OVERRIDE, index=False)


def carregar_cadastro_emails_completo():
    """
    Combina aba 'emails' do Pasta1.xlsm + eventual override local.
    Retorna:
      - mapa_emails_ativos: {CHAVE_UPPER: email_valido} (usado no disparo)
      - mapa_display: {CHAVE_UPPER: Nome Original}
      - mapa_todos: {CHAVE_UPPER: email_str_ou_vazio}
    """
    disp_xl, map_xl = carregar_emails_excel()
    disp_ov, map_ov = carregar_emails_override()

    mapa_display = dict(disp_xl)
    mapa_display.update(disp_ov)

    mapa_todos = dict(map_xl)
    mapa_todos.update(map_ov)

    mapa_ativos = {
        k: v.strip()
        for k, v in mapa_todos.items()
        if k and v and "@" in str(v)
    }
    return mapa_ativos, mapa_display, mapa_todos


def _col_idx_to_letter(idx):
    res = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        res = chr(65 + rem) + res
    return res


def _col_letter_to_idx(letters):
    res = 0
    for ch in letters.upper():
        if "A" <= ch <= "Z":
            res = res * 26 + (ord(ch) - 64)
    return res


def _extrair_mapa_styles_linhas(sheet_xml):
    estilos = {"header_a": "", "header_b": "", "data_a": "", "data_b": ""}
    for chave, ref in [("header_a", "A1"), ("header_b", "B1"), ("data_a", "A2"), ("data_b", "B2")]:
        m = re.search(rf'<c\b[^>]*\br="{ref}"[^>]*>', sheet_xml)
        if m:
            ms = re.search(r'\bs="(\d+)"', m.group(0))
            if ms:
                estilos[chave] = ms.group(1)
    return estilos


def _extrair_header_row_xml(sheet_xml):
    m = re.search(r'<row\b[^>]*\br="1"[^>/]*>.*?</row>', sheet_xml, flags=re.DOTALL)
    return m.group(0) if m else None


def _extrair_colunas_extras_por_nome(caminho_arquivo, nome_aba, sheet_xml):
    """
    Preserva eventuais colunas extras (C, D, ...) da aba 'emails' associadas
    ao nome do colaborador (Coluna A), para nunca perder dados extras ao regravar.
    """
    extras_por_chave = {}
    max_col = 2
    try:
        df_ant = pd.read_excel(caminho_arquivo, sheet_name=nome_aba, engine="openpyxl")
        nomes_por_linha = {}
        if df_ant.shape[1] >= 1:
            for i, val in enumerate(df_ant.iloc[:, 0].tolist(), start=2):
                if pd.notna(val) and str(val).strip():
                    nomes_por_linha[i] = str(val).strip().upper()
    except Exception:
        nomes_por_linha = {}

    m_sd = re.search(r"<sheetData\b[^>/]*>(.*?)</sheetData>", sheet_xml, flags=re.DOTALL)
    if not m_sd:
        return extras_por_chave, max_col

    for m_row in re.finditer(r"<row\b([^>]*)>(.*?)</row>", m_sd.group(1), flags=re.DOTALL):
        row_attrs, row_body = m_row.group(1), m_row.group(2)
        m_r = re.search(r'\br="(\d+)"', row_attrs)
        if not m_r:
            continue
        rnum = int(m_r.group(1))
        if rnum == 1:
            continue
        chave_nome = nomes_por_linha.get(rnum)
        if not chave_nome:
            continue
        extras = []
        for m_c in re.finditer(r"<c\b[^>]*?(?:/>|>.*?</c>)", row_body, flags=re.DOTALL):
            c_xml = m_c.group(0)
            m_ref = re.search(r'\br="([A-Z]+)\d+"', c_xml)
            if not m_ref:
                continue
            col_letters = m_ref.group(1)
            cidx = _col_letter_to_idx(col_letters)
            if cidx > 2:
                max_col = max(max_col, cidx)
                extras.append((cidx, col_letters, c_xml))
        if extras:
            extras_por_chave[chave_nome] = extras
    return extras_por_chave, max_col


def _cell_inline_str(col_letter, row_num, valor, style_idx=""):
    s_attr = f' s="{style_idx}"' if style_idx else ""
    if valor is None or valor == "":
        return f'<c r="{col_letter}{row_num}"{s_attr}/>' if style_idx else ""
    txt = xml_escape(str(valor))
    preserve = (
        ' xml:space="preserve"'
        if (txt.startswith(" ") or txt.endswith(" ") or "  " in txt or "\n" in txt)
        else ""
    )
    return f'<c r="{col_letter}{row_num}"{s_attr} t="inlineStr"><is><t{preserve}>{txt}</t></is></c>'


def _localizar_aba_no_zip(zf, nome_aba):
    wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
    ns_main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ns_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

    rid = None
    for sheet in wb_root.findall(f".//{{{ns_main}}}sheet"):
        if sheet.attrib.get("name", "").strip().lower() == nome_aba.strip().lower():
            rid = sheet.attrib.get(f"{{{ns_rel}}}id")
            break
    if not rid:
        return None

    rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    target = next((r.attrib.get("Target") for r in rels_root if r.attrib.get("Id") == rid), None)
    if not target:
        return None

    target = target.replace("\\", "/")
    if target.startswith("/"):
        return target.lstrip("/")
    if target.startswith("xl/"):
        return target
    return f"xl/{target.lstrip('./')}"


def _atualizar_table_xml_se_necessario(zf_in, sheet_path, sheet_xml, num_rows_total):
    atualizacoes = {}
    if "<tableParts" not in sheet_xml:
        return atualizacoes

    rels_path = posixpath.join(
        posixpath.dirname(sheet_path),
        "_rels",
        posixpath.basename(sheet_path) + ".rels",
    )
    if rels_path not in zf_in.namelist():
        return atualizacoes

    table_rids = re.findall(r'<tablePart\b[^>]*\br:id="([^"]+)"', sheet_xml)
    if len(table_rids) != 1:
        return atualizacoes

    rels_root = ET.fromstring(zf_in.read(rels_path))
    target = next((r.attrib.get("Target") for r in rels_root if r.attrib.get("Id") == table_rids[0]), None)
    if not target:
        return atualizacoes

    t_path = posixpath.normpath(
        posixpath.join(posixpath.dirname(sheet_path), target.replace("\\", "/"))
    ).lstrip("/")
    if t_path not in zf_in.namelist():
        return atualizacoes

    t_xml = zf_in.read(t_path).decode("utf-8-sig")
    m_tbl = re.search(r'<table\b[^>]*\bref="A1:([A-Z]+)\d+"', t_xml)
    if m_tbl:
        col_end = m_tbl.group(1)
        new_ref = f"A1:{col_end}{max(num_rows_total, 2)}"
        t_xml_new = re.sub(
            r'(<table\b[^>]*\bref=")A1:[A-Z]+\d+(")',
            rf'\g<1>{new_ref}\g<2>',
            t_xml,
            count=1,
        )
        t_xml_new = re.sub(
            r'(<autoFilter\b[^>]*\bref=")A1:[A-Z]+\d+(")',
            rf'\g<1>{new_ref}\g<2>',
            t_xml_new,
            count=1,
        )
        ET.fromstring(t_xml_new.encode("utf-8"))
        atualizacoes[t_path] = t_xml_new.encode("utf-8")
    return atualizacoes


def salvar_emails_no_xlsm_seguro(caminho_arquivo, nome_aba, lista_linhas):
    """
    Regrava cirurgicamente APENAS o XML da aba `emails` dentro do `.xlsm`.
    Preserva byte-a-byte: vbaProject.bin (macros), connections.xml, customXml/DataMashup
    (Power Query), sharedStrings.xml, estilos e todas as demais abas.
    Retorna: (ok: bool, mensagem: str)
    """
    if not os.path.exists(caminho_arquivo):
        return False, f"Arquivo '{caminho_arquivo}' não encontrado."

    tmp_path = caminho_arquivo + ".tmp_emails"
    try:
        with zipfile.ZipFile(caminho_arquivo, "r") as zf_in:
            sheet_path = _localizar_aba_no_zip(zf_in, nome_aba)
            if not sheet_path or sheet_path not in zf_in.namelist():
                return False, f"Aba '{nome_aba}' não encontrada em '{caminho_arquivo}'."

            sheet_xml = zf_in.read(sheet_path).decode("utf-8-sig")
            estilos = _extrair_mapa_styles_linhas(sheet_xml)
            header_xml = _extrair_header_row_xml(sheet_xml)
            extras_por_nome, max_col_idx = _extrair_colunas_extras_por_nome(
                caminho_arquivo, nome_aba, sheet_xml
            )

            if not header_xml:
                c_a1 = _cell_inline_str("A", 1, "Colaborador", estilos["header_a"])
                c_b1 = _cell_inline_str("B", 1, "E-mail", estilos["header_b"])
                header_xml = f'<row r="1">{c_a1}{c_b1}</row>'

            rows_xml = [header_xml]
            for idx, (nome, email) in enumerate(lista_linhas, start=2):
                c_a = _cell_inline_str("A", idx, nome, estilos["data_a"])
                c_b = _cell_inline_str("B", idx, email, estilos["data_b"])
                extras_xml = ""
                chave = str(nome).strip().upper()
                if chave in extras_por_nome:
                    for _, col_letters, c_xml in sorted(extras_por_nome[chave], key=lambda x: x[0]):
                        # Atualiza a referência da linha na célula extra preservada
                        c_xml_upd = re.sub(
                            rf'\br="{col_letters}\d+"',
                            f'r="{col_letters}{idx}"',
                            c_xml,
                            count=1,
                        )
                        extras_xml += c_xml_upd
                rows_xml.append(f'<row r="{idx}">{c_a}{c_b}{extras_xml}</row>')

            new_sheet_data = f"<sheetData>{''.join(rows_xml)}</sheetData>"
            if re.search(r"<sheetData\b[^>/]*>.*?</sheetData>", sheet_xml, flags=re.DOTALL):
                new_sheet_xml = re.sub(
                    r"<sheetData\b[^>/]*>.*?</sheetData>",
                    lambda _: new_sheet_data,
                    sheet_xml,
                    count=1,
                    flags=re.DOTALL,
                )
            elif re.search(r"<sheetData\b[^>]*/>", sheet_xml):
                new_sheet_xml = re.sub(
                    r"<sheetData\b[^>]*/>",
                    lambda _: new_sheet_data,
                    sheet_xml,
                    count=1,
                )
            else:
                return False, f"Estrutura XML inesperada na aba '{nome_aba}'."

            max_row = max(len(lista_linhas) + 1, 1)
            new_dim = f"A1:{_col_idx_to_letter(max_col_idx)}{max_row}"
            if re.search(r'<dimension\b[^>]*\bref="[^"]*"', new_sheet_xml):
                new_sheet_xml = re.sub(
                    r'(<dimension\b[^>]*\bref=")[^"]*(")',
                    rf'\g<1>{new_dim}\g<2>',
                    new_sheet_xml,
                    count=1,
                )

            ET.fromstring(new_sheet_xml.encode("utf-8"))
            table_updates = _atualizar_table_xml_se_necessario(
                zf_in, sheet_path, new_sheet_xml, max_row
            )

            with zipfile.ZipFile(tmp_path, "w") as zf_out:
                for info in zf_in.infolist():
                    if info.filename == sheet_path:
                        zf_out.writestr(info, new_sheet_xml.encode("utf-8"))
                    elif info.filename in table_updates:
                        zf_out.writestr(info, table_updates[info.filename])
                    else:
                        zf_out.writestr(info, zf_in.read(info.filename))

        # Smoke test: garante que openpyxl/pandas leem o arquivo novo sem erros antes de substituir
        pd.read_excel(tmp_path, sheet_name=nome_aba, engine="openpyxl")
        os.replace(tmp_path, caminho_arquivo)
        return True, f"Aba '{nome_aba}' salva em '{caminho_arquivo}' ({len(lista_linhas)} colaboradores)."
    except PermissionError:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)
        return False, f"'{caminho_arquivo}' está aberto/bloqueado no Excel. Feche a planilha para gravar direto."
    except Exception as exc:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)
        return False, f"Erro ao gravar em '{caminho_arquivo}': {exc}"


def obter_config_github():
    """
    Lê configuração opcional de sincronização automática com o GitHub em st.secrets:
      GITHUB_TOKEN  = "ghp_..." (ou fine-grained PAT com Contents: Read & Write)
      GITHUB_REPO   = "seu-usuario/dashboard-contas"
      GITHUB_BRANCH = "main" (opcional, padrão 'main')
      GITHUB_PATH   = "Pasta1.xlsm" (opcional, padrão ARQUIVO)
    """
    try:
        token = str(st.secrets.get("GITHUB_TOKEN", "")).strip()
        repo = str(st.secrets.get("GITHUB_REPO", "")).strip()
        branch = str(st.secrets.get("GITHUB_BRANCH", "main")).strip() or "main"
        path = str(st.secrets.get("GITHUB_PATH", ARQUIVO)).strip() or ARQUIVO
        if token and repo:
            return {"token": token, "repo": repo, "branch": branch, "path": path}
    except Exception:
        pass
    return None


def sincronizar_xlsm_no_github(caminho_local, cfg_gh, qtd_alteracoes):
    """
    Envia o Pasta1.xlsm atualizado para o repositório GitHub via Contents API.
    Assim, no próximo 'git pull --rebase' do seu .bat, o Excel local já recebe os e-mails!
    """
    url = f"https://api.github.com/repos/{cfg_gh['repo']}/contents/{cfg_gh['path']}"
    headers = {
        "Authorization": f"Bearer {cfg_gh['token']}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
    }
    try:
        r_get = requests.get(url, headers=headers, params={"ref": cfg_gh["branch"]}, timeout=30)
        if r_get.status_code == 401:
            return False, "Token do GitHub inválido ou expirado (401)."
        if r_get.status_code == 404:
            return False, f"Arquivo '{cfg_gh['path']}' não encontrado em '{cfg_gh['repo']}' ({cfg_gh['branch']})."
        r_get.raise_for_status()
        sha_atual = r_get.json().get("sha")

        with open(caminho_local, "rb") as f:
            conteudo_b64 = base64.b64encode(f.read()).decode("ascii")

        agora_str = datetime.now(TZ_BR).strftime("%d/%m/%Y %H:%M")
        payload = {
            "message": f"Atualizacao de emails pelo dashboard ({qtd_alteracoes} alteracoes - {agora_str})",
            "content": conteudo_b64,
            "branch": cfg_gh["branch"],
        }
        if sha_atual:
            payload["sha"] = sha_atual

        r_put = requests.put(url, headers=headers, json=payload, timeout=60)
        if r_put.status_code == 409:
            return False, "Conflito no GitHub (a planilha foi atualizada ao mesmo tempo). Recarregue e tente novamente."
        r_put.raise_for_status()
        return True, f"Sincronizado no GitHub ({cfg_gh['repo']}@{cfg_gh['branch']}) — seu .bat puxará automaticamente."
    except Exception as exc:
        return False, f"Falha ao sincronizar no GitHub: {exc}"


# --- FRONTEND: MODAL ADICIONAR / EDITAR EMAILS ---
def _mesclar_edicoes_modal():
    """Retorna cópia do dicionário master já com as edições ainda presentes no data_editor ativo."""
    master = {k: dict(v) for k, v in st.session_state.get("modal_emails_master", {}).items()}
    gen = st.session_state.get("modal_emails_gen", 0)
    editor_state = st.session_state.get(f"modal_emails_grid_{gen}")
    view_keys = st.session_state.get("modal_emails_view_keys", [])
    if isinstance(editor_state, dict) and view_keys:
        for idx_raw, changes in editor_state.get("edited_rows", {}).items():
            idx = int(idx_raw)
            if 0 <= idx < len(view_keys) and "E-mail" in changes:
                val = changes["E-mail"]
                email_limpo = "" if val is None else str(val).strip().lower()
                master[view_keys[idx]]["email"] = email_limpo
    return master


def _flush_modal_e_recarregar_view():
    """Salva edições pendentes no master antes de mudar filtro/busca (evita perder digitação)."""
    st.session_state["modal_emails_master"] = _mesclar_edicoes_modal()
    st.session_state["modal_emails_gen"] = st.session_state.get("modal_emails_gen", 0) + 1


def _adicionar_colab_manual_cb():
    """Callback do botão Adicionar: inclui colaborador sem fechar o modal."""
    novo_nome = str(st.session_state.get("modal_novo_colab_nome", "")).strip()
    novo_email = str(st.session_state.get("modal_novo_colab_email", "")).strip().lower()
    if not novo_nome:
        st.session_state["modal_add_feedback"] = ("warning", "Informe o nome do colaborador.")
        return
    if novo_email and not email_valido(novo_email):
        st.session_state["modal_add_feedback"] = ("error", "Formato de e-mail inválido.")
        return
    master_atualizado = _mesclar_edicoes_modal()
    master_atualizado[novo_nome.upper()] = {"nome": novo_nome, "email": novo_email}
    st.session_state["modal_emails_master"] = master_atualizado
    st.session_state["modal_emails_gen"] = st.session_state.get("modal_emails_gen", 0) + 1
    st.session_state["modal_novo_colab_nome"] = ""
    st.session_state["modal_novo_colab_email"] = ""
    st.session_state["modal_add_feedback"] = ("success", f"'{novo_nome}' adicionado à lista. Clique em Salvar no Excel para confirmar.")


def inicializar_modal_emails(colabs_excel, mapa_display, mapa_todos):
    """Monta estado inicial do modal unindo colaboradores do Excel + aba 'emails'."""
    master = {}
    # 1) Primeiro carrega quem já existe na aba 'emails' (nunca apaga ninguém)
    for chave, nome_orig in mapa_display.items():
        master[chave] = {
            "nome": nome_orig,
            "email": str(mapa_todos.get(chave, "")).strip(),
        }
    # 2) Acrescenta todos os colaboradores vindos da aba principal atualizada do Excel
    for nome in colabs_excel:
        chave = nome.strip().upper()
        if not chave:
            continue
        if chave not in master:
            master[chave] = {"nome": nome.strip(), "email": ""}
        else:
            master[chave]["nome"] = nome.strip()

    st.session_state["modal_emails_master"] = master
    st.session_state["modal_emails_original"] = {k: v["email"] for k, v in master.items()}
    st.session_state["modal_emails_busca"] = ""
    st.session_state["modal_emails_filtro"] = "Todos"
    st.session_state["modal_emails_gen"] = st.session_state.get("modal_emails_gen", 0) + 1
    st.session_state["modal_emails_view_gen"] = -1


@st.dialog("Adicionar/Editar Emails", width="large")
def abrir_modal_emails():
    master_live = _mesclar_edicoes_modal()
    original_map = st.session_state.get("modal_emails_original", {})

    total = len(master_live)
    com_email = sum(1 for v in master_live.values() if v["email"] and email_valido(v["email"]))
    sem_email = sum(1 for v in master_live.values() if not v["email"])
    invalidos_live = [v["nome"] for v in master_live.values() if v["email"] and not email_valido(v["email"])]
    alteracoes = [
        k for k, v in master_live.items()
        if v["email"].strip().lower() != str(original_map.get(k, "")).strip().lower()
    ]

    # Resumo superior
    m1, m2, m3 = st.columns(3)
    m1.metric("Colaboradores", total)
    m2.metric("Com E-mail", com_email)
    m3.metric("Sem E-mail", sem_email)

    # Barra de busca + filtro rápido
    f1, f2 = st.columns([3, 2])
    with f1:
        busca = st.text_input(
            "Buscar colaborador ou e-mail",
            key="modal_emails_busca",
            placeholder="Digite parte do nome ou e-mail...",
            on_change=_flush_modal_e_recarregar_view,
        ).strip().upper()
    with f2:
        filtro_status = st.radio(
            "Filtrar",
            options=["Todos", "Sem e-mail", "Com e-mail"],
            horizontal=True,
            key="modal_emails_filtro",
            on_change=_flush_modal_e_recarregar_view,
        )

    # Constrói DataFrame estável para o data_editor atual
    gen = st.session_state.get("modal_emails_gen", 0)
    if st.session_state.get("modal_emails_view_gen") != gen:
        master_base = st.session_state.get("modal_emails_master", {})
        chaves_ord = sorted(master_base.keys(), key=lambda k: master_base[k]["nome"].lower())
        chaves_filtradas = []
        for k in chaves_ord:
            nome = master_base[k]["nome"]
            em = master_base[k]["email"]
            if busca and (busca not in nome.upper() and busca not in em.upper()):
                continue
            if filtro_status == "Sem e-mail" and em:
                continue
            if filtro_status == "Com e-mail" and not em:
                continue
            chaves_filtradas.append(k)

        linhas_view = [
            {
                "Colaborador": master_base[k]["nome"],
                "E-mail": master_base[k]["email"],
                "Status": "Pendente" if not master_base[k]["email"] else (
                    "OK" if email_valido(master_base[k]["email"]) else "Inválido"
                ),
            }
            for k in chaves_filtradas
        ]
        st.session_state["modal_emails_view_keys"] = chaves_filtradas
        st.session_state["modal_emails_view_df"] = pd.DataFrame(
            linhas_view, columns=["Colaborador", "E-mail", "Status"]
        )
        st.session_state["modal_emails_view_gen"] = gen

    df_view = st.session_state["modal_emails_view_df"]
    if df_view.empty:
        st.info("Nenhum colaborador encontrado com o filtro atual.")
    else:
        st.data_editor(
            df_view,
            key=f"modal_emails_grid_{gen}",
            use_container_width=True,
            hide_index=True,
            height=360,
            num_rows="fixed",
            disabled=["Colaborador", "Status"],
            column_config={
                "Colaborador": st.column_config.TextColumn("Colaborador", width="medium"),
                "E-mail": st.column_config.TextColumn(
                    "E-mail",
                    width="large",
                    help="Clique duas vezes para preencher ou editar. Deixe vazio para limpar.",
                ),
                "Status": st.column_config.TextColumn("Status", width="small"),
            },
        )

    # Opção discreta para pré-cadastrar alguém que ainda não apareceu nas contas de hoje
    with st.expander("Adicionar colaborador manualmente (fora da lista atual)"):
        nc1, nc2, nc3 = st.columns([2, 2, 1])
        with nc1:
            st.text_input("Nome do colaborador", key="modal_novo_colab_nome", placeholder="Ex.: MARIA SILVA")
        with nc2:
            st.text_input("E-mail", key="modal_novo_colab_email", placeholder="maria.silva@hmv.org.br")
        with nc3:
            st.write("")
            st.write("")
            st.button(
                "Adicionar",
                key="modal_btn_add_colab",
                use_container_width=True,
                on_click=_adicionar_colab_manual_cb,
            )
        if st.session_state.get("modal_add_feedback"):
            tipo_fb, msg_fb = st.session_state.pop("modal_add_feedback")
            if tipo_fb == "error":
                st.error(msg_fb)
            elif tipo_fb == "warning":
                st.warning(msg_fb)
            else:
                st.success(msg_fb)

    # Feedback de validação e alterações pendentes
    if invalidos_live:
        st.error(f"E-mail com formato inválido para: {', '.join(invalidos_live)}")
    elif alteracoes:
        st.info(f"**{len(alteracoes)}** alteração(ões) pronta(s) para salvar no Excel.")

    cfg_gh = obter_config_github()
    modo_txt = (
        f"Sincronização ativa: Excel + GitHub (`{cfg_gh['repo']}`)"
        if cfg_gh
        else "Modo direto no arquivo `Pasta1.xlsm` (configure `GITHUB_TOKEN` e `GITHUB_REPO` em Secrets para sincronizar da nuvem com seu PC)."
    )
    st.caption(modo_txt)

    # Barra de ações
    b1, b2 = st.columns([3, 1])
    with b1:
        btn_salvar = st.button(
            "Salvar no Excel",
            type="primary",
            use_container_width=True,
            disabled=bool(invalidos_live) or len(alteracoes) == 0,
            key="modal_btn_salvar_emails",
        )
    with b2:
        if st.button("Fechar", use_container_width=True, key="modal_btn_fechar_emails"):
            st.rerun()

    if btn_salvar:
        lista_final = [
            (v["nome"], v["email"].strip().lower())
            for _, v in sorted(master_live.items(), key=lambda item: item[1]["nome"].lower())
        ]
        ok_xlsm, msg_xlsm = salvar_emails_no_xlsm_seguro(ARQUIVO, ABA_EMAILS, lista_final)

        if ok_xlsm:
            if os.path.exists(ARQUIVO_EMAILS_OVERRIDE):
                os.remove(ARQUIVO_EMAILS_OVERRIDE)
            carregar_emails_excel.clear()

            if cfg_gh:
                with st.spinner("Sincronizando Pasta1.xlsm no GitHub..."):
                    ok_gh, msg_gh = sincronizar_xlsm_no_github(ARQUIVO, cfg_gh, len(alteracoes))
                if ok_gh:
                    st.session_state["emails_ultimo_status"] = ("success", f"{msg_xlsm} {msg_gh}")
                else:
                    st.session_state["emails_ultimo_status"] = (
                        "warning",
                        f"{msg_xlsm} Porém houve erro no sync com GitHub: {msg_gh}",
                    )
            else:
                st.session_state["emails_ultimo_status"] = ("success", msg_xlsm)
            st.rerun()
        else:
            # Fallback automático para nunca perder o que o usuário digitou
            salvar_emails_override(lista_final)
            st.session_state["emails_ultimo_status"] = (
                "warning",
                f"{msg_xlsm} Salvo temporariamente em `{ARQUIVO_EMAILS_OVERRIDE}` (já ativo para envio agora).",
            )
            st.rerun()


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
        "snapshot_id", "data_snapshot", "ano_mes", "dia", "dt_ini_hosp",
        "ano_mes_hosp", "dia_hosp", "conta_id", "convenio", "valor",
        "local", "dias", "dias_local_atual", "dias_total", "status_col_i", "colaborador",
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
    if df_hist.empty:
        aberta = df_hist.copy()
        fechada = pd.DataFrame(columns=[
            "ano_mes_hosp", "colaborador", "qtd_contas", "media_dias_local",
            "media_dias_total", "media_dias_local_fechadas", "media_dias_total_fechadas",
            "qtd_finalizadas",
        ])
        finalizadas = pd.DataFrame(columns=[
            "conta_id", "colaborador", "local", "ano_mes_hosp", "dia_hosp",
            "dt_ini_hosp", "data_finalizacao", "dias_local_atual", "dias_total", "valor",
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

    for col in ("media_dias_local", "media_dias_total", "media_dias_local_fechadas", "media_dias_total_fechadas"):
        fechada[col] = pd.to_numeric(fechada[col], errors="coerce").round(1)
    fechada["qtd_finalizadas"] = fechada["qtd_finalizadas"].fillna(0).astype(int)
    fechada = fechada.sort_values(["ano_mes_hosp", "qtd_contas"], ascending=[False, False]).reset_index(drop=True)

    return aberta, fechada, finalizadas


# --- HELPERS DE E-MAIL (GMAIL VIA GOOGLE APPS SCRIPT — 1 E-MAIL SEPARADO POR PESSOA) ---

def botao_download_excel(df, label, nome_base, key):
    """Gera um .xlsx formatado em memória e exibe st.download_button."""
    if df is None or df.empty:
        return
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Dados")
        ws = writer.sheets["Dados"]
        ws.freeze_panes = "A2"
        for col_cells in ws.columns:
            col_letter = col_cells[0].column_letter
            max_len = max(len(str(c.value or "")) for c in col_cells)
            ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 45)
    agora_str = datetime.now(TZ_BR).strftime("%Y%m%d_%H%M")
    st.download_button(
        label=label,
        data=buffer.getvalue(),
        file_name=f"{nome_base}_{agora_str}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key=key,
    )

def gerar_anexo_excel(df_filtrado):
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_filtrado.to_excel(writer, index=False, sheet_name="Contas")
    return buffer.getvalue()


def gerar_corpo_html(colaborador, qtd, df_contas_colab):
    texto = html.escape(MENSAGEM_PADRAO.format(colaborador=colaborador, qtd=qtd)).replace("\n", "<br>")
    ths = "".join(
        f"<th style='border:1px solid #d0d7de;padding:6px 8px;background:#f2f4f8;text-align:left;white-space:nowrap;'>{html.escape(str(c))}</th>"
        for c in df_contas_colab.columns
    )
    linhas_html = []
    for _, row in df_contas_colab.iterrows():
        tds = "".join(
            f"<td style='border:1px solid #d0d7de;padding:5px 8px;white-space:nowrap;'>{html.escape('' if pd.isna(v) else str(v))}</td>"
            for v in row
        )
        linhas_html.append(f"<tr>{tds}</tr>")
    return (
        "<div style='font-family:Arial,sans-serif;font-size:13px;color:#222;'>"
        f"<p>{texto}</p>"
        "<table style='border-collapse:collapse;font-size:12px;'>"
        f"<thead><tr>{ths}</tr></thead>"
        f"<tbody>{''.join(linhas_html)}</tbody>"
        "</table></div>"
    )


def obter_webhook_gmail():
    """Lê a URL do Apps Script dos Secrets ou da constante GMAIL_WEBHOOK_URL."""
    try:
        url_secret = str(st.secrets.get("GMAIL_WEBHOOK_URL", "")).strip()
        if url_secret:
            return url_secret
    except Exception:
        pass
    return GMAIL_WEBHOOK_URL.strip()


def disparar_lote_gmail(colabs_selecionados, base_df, df_orig, emails_map, so_mais_10, remetente, webhook_url):
    """
    Envia 1 único POST para o Web App do Google Apps Script com o lote de e-mails individuais.
    Cada colaborador recebe APENAS as suas próprias contas (tabela HTML + anexo .xlsx).
    Ao confirmar sucesso, grava Data Envio Email automaticamente em log_envios_email.csv.
    """
    agora = datetime.now(TZ_BR)
    data_hoje = agora.strftime("%d/%m/%Y")
    lote = []
    registros_envio = []
    sem_email = []

    for colab in colabs_selecionados:
        mask_colab = base_df["colaborador"] == colab
        if so_mais_10:
            mask_colab &= base_df["dias"] > 10
        df_colab = df_orig[mask_colab].drop(columns=["Data Envio Email"], errors="ignore")
        ids_colab = base_df.loc[mask_colab, "conta_id"].astype(str).tolist()
        if df_colab.empty:
            continue

        email_dest = emails_map.get(colab.upper(), "").strip()
        if not email_dest or "@" not in email_dest:
            sem_email.append(colab)
            continue

        qtd = len(df_colab)
        anexo_bytes = gerar_anexo_excel(df_colab)
        anexo_b64 = base64.b64encode(anexo_bytes).decode("ascii")
        nome_anexo = f"Contas_{colab.replace(' ', '_')}_{agora.strftime('%Y%m%d')}.xlsx"

        lote.append({
            "para": email_dest,
            "assunto": ASSUNTO_PADRAO.format(colaborador=colab, data=data_hoje),
            "texto": MENSAGEM_PADRAO.format(colaborador=colab, qtd=qtd, data=data_hoje),
            "html": gerar_corpo_html(colab, qtd, df_colab),
            "anexo_base64": anexo_b64,
            "nome_anexo": nome_anexo,
        })
        registros_envio.append((colab, email_dest, ids_colab))

    if not lote:
        return False, "Nenhum colaborador com e-mail válido e contas no filtro atual.", sem_email

    try:
        resp = requests.post(
            webhook_url,
            json={"lote": lote},
            timeout=120,
        )
        resp.raise_for_status()
        dados_resp = resp.json()
        if dados_resp.get("ok"):
            data_envio_str = datetime.now(TZ_BR).strftime("%d/%m/%Y %H:%M")
            for colab, email_dest, ids_colab in registros_envio:
                registrar_envios_email(ids_colab, remetente, email_dest, data_envio_str)
            qtd_env = dados_resp.get("enviados", len(lote))
            return True, f"**{qtd_env} e-mails individuais enviados pelo Gmail!** Data Envio Email preenchida automaticamente ({data_envio_str}).", sem_email
        return False, f"O Google Apps Script retornou erro: {dados_resp}", sem_email
    except Exception as exc:
        return False, f"Erro ao chamar o Google Apps Script: {exc}", sem_email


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

# Coluna "Data Envio Email" e status "Email Enviado" fora do cache para atualizar imediatamente
mapa_log_envios = carregar_log_envios()
base = base_raw.copy()
df_original = df_original_raw.copy()
datas_envio_serie = base["conta_id"].map(mapa_log_envios).fillna("")
base["data_envio_email"] = datas_envio_serie
base["email_enviado"] = datas_envio_serie.apply(lambda x: "Sim" if str(x).strip() else "Não")
df_original["Data Envio Email"] = datas_envio_serie.values

if agora_br.hour == 23:
    registrar_snapshot_historico(base, agora_br, forcar=False)

mapa_emails, mapa_emails_display, mapa_emails_todos = carregar_cadastro_emails_completo()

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
                resumo_total, x="colaborador", y="Qtd", text="Qtd",
                hover_data={"Valor": ":,.2f"},
                labels={"colaborador": "Colaborador", "Qtd": "Quantidade"},
            )
            fig_total.update_traces(textposition="outside")
            st.plotly_chart(fig_total, use_container_width=True)
            tabela_total = resumo_total.copy()
            tabela_total["Valor"] = tabela_total["Valor"].apply(formatar_brl)
            st.dataframe(tabela_total, use_container_width=True, hide_index=True)
            botao_download_excel(tabela_total, "Baixar Excel (.xlsx)", "resumo_total_colaborador", "dl_dash_total")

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
                resumo_devolu, x="colaborador", y="Qtd", text="Qtd",
                color_discrete_sequence=["#EF553B"],
                hover_data={"Valor": ":,.2f"},
                labels={"colaborador": "Colaborador", "Qtd": "Devoluções"},
            )
            fig_devolu.update_traces(textposition="outside")
            st.plotly_chart(fig_devolu, use_container_width=True)
            tabela_devolu = resumo_devolu.copy()
            tabela_devolu["Valor"] = tabela_devolu["Valor"].apply(formatar_brl)
            st.dataframe(tabela_devolu, use_container_width=True, hide_index=True)
            botao_download_excel(tabela_devolu, "Baixar Excel (.xlsx)", "devolucoes_colaborador", "dl_dash_devolu")

    st.divider()
    st.subheader("Aviso Separado — Particular e IPE")
    mask_part_ipe = base_dash["convenio"].str.contains("PARTICULAR|IPE", case=False, na=False)
    qtd_part_ipe = int(mask_part_ipe.sum())
    valor_part_ipe = base_dash.loc[mask_part_ipe, "valor"].sum()
    if qtd_part_ipe > 0:
        st.warning(f"**Atenção:** Existem **{qtd_part_ipe}** contas de **PARTICULAR / IPE** somando **{formatar_brl(valor_part_ipe)}**.")
        st.dataframe(df_orig_dash[mask_part_ipe], use_container_width=True, hide_index=True)
        botao_download_excel(df_orig_dash[mask_part_ipe], "Baixar Particular/IPE (.xlsx)", "particular_ipe", "dl_dash_part_ipe")
    else:
        st.success("Nenhuma conta de PARTICULAR ou IPE encontrada na base atual.")


# ==========================================
# ABA 2: TODAS AS CONTAS & ENVIO EM LOTE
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
    botao_download_excel(df_exibir, "Baixar Tabela Filtrada (.xlsx)", "contas_filtradas", "dl_contas_base")

    st.divider()
    st.subheader("Envio de E-mails em Lote")

    base_envio = base[mask_base_aba]
    df_orig_envio = df_original[mask_base_aba]
    lista_colaboradores_envio = sorted(
        [c for c in base_envio["colaborador"].dropna().unique().tolist() if str(c).strip()]
    )

    col_e1, col_e2 = st.columns([3, 2])
    with col_e1:
        email_remetente_input = st.text_input(
            "Seu e-mail (remetente / resposta)",
            value="",
            placeholder="seu.nome@hospital.com.br",
            key="email_remetente_manual",
        )
    with col_e2:
        st.write("")
        st.write("")
        selecionar_todos = st.checkbox("Selecionar todos os colaboradores", value=True, key="contas_sel_todos")

    if selecionar_todos:
        colabs_envio = lista_colaboradores_envio
    else:
        colabs_envio = st.multiselect(
            "Selecione os colaboradores",
            options=lista_colaboradores_envio,
            placeholder="Escolha um ou mais colaboradores",
            key="contas_envio_colabs",
        )

    com_email_sel = sum(1 for c in colabs_envio if c.upper() in mapa_emails)
    sem_email_sel = len(colabs_envio) - com_email_sel

    col_status_em, col_btn_em = st.columns([3, 1.5])
    with col_status_em:
        st.caption(
            f"Selecionados: **{len(colabs_envio)}** | "
            f"Com e-mail cadastrado: **{com_email_sel}** | "
            f"Sem e-mail: **{sem_email_sel}**"
        )
        if sem_email_sel > 0:
            faltantes = [c for c in colabs_envio if c.upper() not in mapa_emails]
            preview_falt = ", ".join(faltantes[:6]) + (" ..." if len(faltantes) > 6 else "")
            st.caption(f"Sem e-mail cadastrado: {preview_falt}")
    with col_btn_em:
        if st.button(
            "Adicionar/Editar Emails",
            key="btn_abrir_modal_emails",
            use_container_width=True,
        ):
            colabs_planilha = carregar_todos_colaboradores_excel()
            if not colabs_planilha:
                colabs_planilha = sorted(
                    [c for c in base["colaborador"].dropna().unique().tolist() if str(c).strip()]
                )
            inicializar_modal_emails(colabs_planilha, mapa_emails_display, mapa_emails_todos)
            abrir_modal_emails()

    if st.session_state.get("emails_ultimo_status"):
        tipo_status_em, msg_status_em = st.session_state.pop("emails_ultimo_status")
        if tipo_status_em == "success":
            st.success(msg_status_em)
        else:
            st.warning(msg_status_em)

    webhook_gmail = obter_webhook_gmail()
    if not webhook_gmail:
        webhook_gmail = st.text_input(
            "URL do Google Apps Script (Gmail)",
            value="",
            placeholder="https://script.google.com/macros/s/.../exec",
            help="Cole uma vez aqui ou salve em st.secrets['GMAIL_WEBHOOK_URL'] / constante GMAIL_WEBHOOK_URL no topo do código.",
            key="gmail_webhook_input",
        ).strip()

    remetente_limpo = email_remetente_input.strip()
    webhook_valido = webhook_gmail.startswith("http")
    pode_executar = len(colabs_envio) > 0 and com_email_sel > 0 and webhook_valido

    if st.button(
        f"Enviar {com_email_sel} E-mails Individuais pelo Gmail (1 por pessoa)",
        type="primary",
        disabled=not pode_executar,
    ):
        with st.spinner(f"Disparando {com_email_sel} e-mails individuais pelo Gmail e marcando enviados..."):
            ok_envio, msg_envio, sem_email_lista = disparar_lote_gmail(
                colabs_envio, base_envio, df_orig_envio,
                mapa_emails, somente_mais_10, remetente_limpo, webhook_gmail,
            )
        st.session_state["gmail_ultimo_status"] = (ok_envio, msg_envio, sem_email_lista)
        if ok_envio:
            st.rerun()

    if st.session_state.get("gmail_ultimo_status"):
        ok_envio, msg_envio, sem_email_lista = st.session_state["gmail_ultimo_status"]
        if ok_envio:
            st.success(msg_envio)
        else:
            st.error(msg_envio)
        if sem_email_lista:
            st.warning(f"Ignorados por falta de e-mail na aba 'emails': {', '.join(sem_email_lista)}")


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

        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Contas em Aberto (Ativas)", f"{qtd_abertas_ativas:,}".replace(",", "."), f"Valor: {formatar_brl(valor_aberto_ativo)}")
        k2.metric("Contas Finalizadas", f"{qtd_finalizadas:,}".replace(",", "."), f"Valor: {formatar_brl(valor_finalizado)}")
        k3.metric("Taxa de Finalização (Vazão)", f"{taxa_finalizacao:.1f}%" if taxa_finalizacao is not None else "—", f"Base total: {total_base_fluxo:,} contas".replace(",", "."))
        k4.metric("Backlog Crítico (+10 dias)", f"{qtd_abertas_mais_10:,}".replace(",", "."), f"{pct_abertas_mais_10:.1f}% do aberto | {formatar_brl(valor_abertas_mais_10)}", delta_color="inverse")

        k5, k6, k7, k8 = st.columns(4)
        k5.metric("Média Dias Local Atual (Em Aberto)", f"{media_local_abertas:.1f} dias" if media_local_abertas is not None else "—", f"Mediana: {mediana_local_abertas:.1f} dias" if mediana_local_abertas is not None else "Sem contas em aberto")
        k6.metric("Média Dias Total (Em Aberto)", f"{media_total_abertas:.1f} dias" if media_total_abertas is not None else "—", f"Mediana: {mediana_total_abertas:.1f} dias" if mediana_total_abertas is not None else "Sem dados de Dias Total")
        k7.metric("Média Dias Local Atual (Finalizadas)", f"{media_local_fin:.1f} dias" if media_local_fin is not None else "—", f"Mediana: {mediana_local_fin:.1f} dias" if mediana_local_fin is not None else "Sem finalizações no filtro")
        k8.metric("Média Dias Total (Finalizadas)", f"{media_total_fin:.1f} dias" if media_total_fin is not None else "—", f"Mediana: {mediana_total_fin:.1f} dias" if mediana_total_fin is not None else "Sem dados de Dias Total")

        k9, k10, k11 = st.columns(3)
        k9.metric("Média Dias Local Atual (Geral)", f"{media_local_geral:.1f} dias" if media_local_geral is not None else "—", f"{len(ultimas_filtradas):,} contas rastreadas".replace(",", "."))
        k10.metric("Média Dias Total (Geral)", f"{media_total_geral:.1f} dias" if media_total_geral is not None else "—", f"{len(ultimas_filtradas):,} contas rastreadas".replace(",", "."))
        k11.metric("Ticket Médio (Em Aberto)", formatar_brl(ticket_medio_aberto) if ticket_medio_aberto is not None else "—", f"Finalizadas: {formatar_brl(ticket_medio_fin)}" if ticket_medio_fin is not None else "Finalizadas: —")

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
                ranking, x="colaborador", y="Qtd_Contas", text="Qtd_Contas",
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
                "Posição", "Colaborador", "Qtd. de Contas", "Média Dias Local Atual", "Média Dias Total",
            ]
            st.dataframe(ranking_exibir, use_container_width=True, hide_index=True)
            botao_download_excel(ranking_exibir, "Baixar Ranking (.xlsx)", "historico_ranking", "dl_hist_ranking")

        st.divider()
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
                "ano_mes_hosp", "colaborador", "qtd_contas", "media_dias_local",
                "media_dias_total", "media_dias_local_fechadas", "media_dias_total_fechadas",
                "qtd_finalizadas",
            ]].copy()
            fechada_exibir.columns = [
                "Mês (AAAA-MM)", "Colaborador", "Soma Qtd. de Contas",
                "Média Dias Local Atual", "Média Dias Total",
                "Média Dias Local (Fechadas)", "Média Dias Total (Fechadas)", "Contas Fechadas",
            ]
            st.dataframe(fechada_exibir, use_container_width=True, hide_index=True)
            botao_download_excel(fechada_exibir, "Baixar Visão Fechada (.xlsx)", "historico_visao_fechada", "dl_hist_fechada")

        st.divider()
        st.subheader("Visão Aberta — Dados Sequenciais")
        st.dataframe(aberta_filtrada, use_container_width=True, hide_index=True)
        botao_download_excel(aberta_filtrada, "Baixar Visão Aberta (.xlsx)", "historico_visao_aberta", "dl_hist_aberta")
