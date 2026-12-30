import hashlib
import io
import re
from datetime import date, datetime
import openpyxl
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
import streamlit as st
from supabase import create_client, Client

# ==========================================
# CONFIGURAÇÃO DA PÁGINA E REGRAS DE NEGÓCIO
# ==========================================
LOGO_URL = "https://lh3.googleusercontent.com/gps-cs-s/ALf8eb47eAhGlUnJ0yS4EjaXMJZORDPNKVK6WVLJL46wzVvdGj2JR-uIJci-srAYKGtb0H4W7MjFUkzBtLfAWuIGigNLSmFiTywoKtMmBvEKVuByapXYlLSMP0p0nH_UU62-b0-9RF2azQ=s680-w680-h510-rw"

# Quem pode visualizar lucro (R$) e margem (%) — ex.: ("admin", "financeiro", "conferencia")
PERFIS_VER_LUCRO = ("admin",)

# Faixas de cor da margem operacional direta (%)
MARGEM_VERMELHA_ABAIXO_DE = 0.0   # < 0% = Prejuízo (vermelho)
MARGEM_VERDE_ACIMA_DE = 10.0      # > 10% = Saudável (verde); entre 0% e 10% = amarelo

TIPOS_CTE = ["NORMAL", "SUBCONTRATACAO", "SUBSTITUIDO"]
LABEL_TIPO_CTE = {
    "NORMAL": "Normal",
    "SUBCONTRATACAO": "Subcontratação",
    "SUBSTITUIDO": "Substituído / Rejeitado",
}

st.set_page_config(
    page_title="Pagno & Videlog — Gestão de Fretes",
    page_icon="🚛",
    layout="wide"
)

st.markdown("""
<style>
    .badge {
        display: inline-block;
        padding: 3px 10px;
        border-radius: 20px;
        font-size: 12px;
        font-weight: 600;
        margin-right: 5px;
    }
    .badge-ok { background-color: #DCFCE7; color: #166534; border: 1px solid #86EFAC; }
    .badge-warn { background-color: #FEF9C3; color: #854D0E; border: 1px solid #FDE047; }
    .badge-danger { background-color: #FEE2E2; color: #991B1B; border: 1px solid #FCA5A5; }
    .badge-info { background-color: #DBEAFE; color: #1E40AF; border: 1px solid #93C5FD; }
    .badge-neutral { background-color: #F1F5F9; color: #334155; border: 1px solid #CBD5E1; }
    .card-title { font-size: 16px; font-weight: 700; color: #0F172A; margin-bottom: 4px; }
    .card-sub { font-size: 13px; color: #475569; margin-bottom: 8px; }
    .margem-strip {
        background-color: #F8FAFC;
        border: 1px solid #E2E8F0;
        border-radius: 8px;
        padding: 8px 12px;
        font-size: 13px;
        margin-top: 8px;
        margin-bottom: 6px;
        color: #0F172A;
    }
    div[data-testid="stMetric"] {
        background-color: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-left: 4px solid #C8102E;
        padding: 12px 14px;
        border-radius: 8px;
    }
</style>
""", unsafe_allow_html=True)

@st.cache_resource
def init_supabase() -> Client:
    url = st.secrets["SUPABASE_URL"]
    key = st.secrets["SUPABASE_KEY"]
    return create_client(url, key)

supabase = init_supabase()

def hash_senha(senha: str) -> str:
    return hashlib.sha256(senha.encode("utf-8")).hexdigest()

def fmt_moeda(valor: float) -> str:
    if pd.isna(valor):
        return "-"
    sinal = "-" if valor < 0 else ""
    v = abs(float(valor))
    return f"{sinal}R$ {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

def fmt_pct(valor: float) -> str:
    if pd.isna(valor):
        return "-"
    return f"{float(valor):.1f}%".replace(".", ",")

def fmt_data_br(val) -> str:
    if pd.isna(val) or not val:
        return "-"
    if isinstance(val, str):
        try:
            return datetime.strptime(val[:10], "%Y-%m-%d").strftime("%d/%m/%Y")
        except ValueError:
            return val
    return val.strftime("%d/%m/%Y")

def badge_margem_html(sobra: float, pct: float, prefixo: str = "Sobra Prev.") -> str:
    if pct < MARGEM_VERMELHA_ABAIXO_DE:
        cls, ico = "badge-danger", "🔴"
    elif pct <= MARGEM_VERDE_ACIMA_DE:
        cls, ico = "badge-warn", "🟡"
    else:
        cls, ico = "badge-ok", "🟢"
    return f'<span class="badge {cls}">{ico} {prefixo}: {fmt_moeda(sobra)} ({fmt_pct(pct)})</span>'

def calcular_status(vlr_adto: float, dt_adto, dt_saldo, status_atual: str) -> str:
    if status_atual == "CONFERIDO":
        return "CONFERIDO"
    if dt_saldo:
        return "QUITADO"
    if dt_adto and vlr_adto > 0:
        return "ADTO_PAGO"
    return "PENDENTE"

def registrar_log(usuario_nome: str, acao: str, frete_id=None, detalhes: str = ""):
    try:
        supabase.table("historico_acoes").insert({
            "usuario": usuario_nome,
            "acao": acao,
            "frete_id": int(frete_id) if frete_id is not None else None,
            "detalhes": detalhes
        }).execute()
    except Exception:
        pass

# ==========================================
# AUTENTICAÇÃO
# ==========================================
if "usuario" not in st.session_state:
    st.session_state.usuario = None

def tela_login():
    col1, col2, col3 = st.columns([1.2, 1.1, 1.2])
    with col2:
        st.image(LOGO_URL, use_container_width=True)
        st.markdown("<h3 style='text-align:center; color:#C8102E; margin-top:0;'>Sistema de Gestão de Fretes</h3>", unsafe_allow_html=True)
        st.markdown("<p style='text-align:center; color:#64748B; font-size:14px;'>Pagno Transportes & Videlog Logística</p>", unsafe_allow_html=True)

        with st.form("form_login"):
            username = st.text_input("Usuário").strip().lower()
            senha = st.text_input("Senha", type="password")
            entrar = st.form_submit_button("Entrar", use_container_width=True, type="primary")

            if entrar:
                if not username or not senha:
                    st.warning("Informe usuário e senha.")
                    return
                resp = (
                    supabase.table("usuarios")
                    .select("*")
                    .eq("username", username)
                    .eq("ativo", True)
                    .execute()
                )
                if resp.data and resp.data[0]["senha_hash"] == hash_senha(senha):
                    st.session_state.usuario = resp.data[0]
                    st.rerun()
                else:
                    st.error("Usuário ou senha inválidos.")

if not st.session_state.usuario:
    tela_login()
    st.stop()

user = st.session_state.usuario
perfil = user["perfil"]
pode_ver_lucro = perfil in PERFIS_VER_LUCRO

# ==========================================
# FUNÇÕES DE DADOS, PARSING E RELATÓRIOS
# ==========================================
def parse_float(val) -> float:
    if val is None or val == "-" or val == "":
        return 0.0
    if isinstance(val, (int, float)):
        return round(float(val), 2)
    s = str(val).replace("R$", "").replace(" ", "").strip()
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return round(float(s), 2)
    except (ValueError, TypeError):
        return 0.0

def parse_float_opt(val):
    if val is None or val == "-" or str(val).strip() == "":
        return None
    return parse_float(val)

def parse_date_str(val):
    if isinstance(val, (datetime, date)):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, str):
        for fmt in ("%d/%m/%Y", "%Y-%m-%d"):
            try:
                return datetime.strptime(val.strip()[:10], fmt).strftime("%Y-%m-%d")
            except ValueError:
                pass
    return None

def split_ctrc(raw):
    if raw is None:
        return "", None
    txt = str(raw).strip()
    if "/" in txt:
        parts = [p.strip() for p in txt.split("/") if p.strip()]
        if len(parts) >= 2:
            return parts[0], "/".join(parts[1:])
    return txt, None

def normalizar_tipo_cte(val) -> str:
    if not val:
        return "NORMAL"
    s = str(val).strip().upper()
    if "SUBCONTRAT" in s:
        return "SUBCONTRATACAO"
    if "SUBSTIT" in s or "REJEIT" in s or "CANCEL" in s:
        return "SUBSTITUIDO"
    return "NORMAL"

def clean_comment(txt: str) -> str:
    if not txt:
        return ""
    txt = re.sub(r'^[^:\n]{2,40}:\s*', '', txt.strip())
    return re.sub(r'\s+', ' ', txt).strip()

def carregar_fretes() -> pd.DataFrame:
    """Busca todos os fretes paginando de 1000 em 1000 (evita corte padrão do Supabase)."""
    todos = []
    inicio = 0
    tamanho = 1000
    while True:
        resp = (
            supabase.table("fretes")
            .select("*")
            .order("data_frete", desc=True)
            .order("id", desc=True)
            .range(inicio, inicio + tamanho - 1)
            .execute()
        )
        lote = resp.data or []
        todos.extend(lote)
        if len(lote) < tamanho:
            break
        inicio += tamanho

    if not todos:
        return pd.DataFrame()

    df = pd.DataFrame(todos)
    df["data_frete"] = pd.to_datetime(df["data_frete"]).dt.date

    for col in ["vlr_frete", "icms", "icms_antecipado", "agenciamento", "despesas_extras", "vlr_adto", "vlr_saldo"]:
        if col not in df.columns:
            df[col] = 0.0
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0)

    if "vlr_recebido" not in df.columns:
        df["vlr_recebido"] = None
    df["vlr_recebido"] = pd.to_numeric(df["vlr_recebido"], errors="coerce")

    for col in ["data_pgto_adto", "data_pgto_saldo", "data_recebimento", "data_vencimento",
                "pago_adto_por", "pago_saldo_por", "recebido_por", "ctrc_vinculado", "observacao"]:
        if col not in df.columns:
            df[col] = None

    if "tipo_cte" not in df.columns:
        df["tipo_cte"] = "NORMAL"
    df["tipo_cte"] = df["tipo_cte"].fillna("NORMAL").apply(normalizar_tipo_cte)

    # Margem Operacional Direta (ICMS Antecipado NÃO soma com ICMS Total!)
    df["sobra_prevista"] = (
        df["vlr_frete"] - df["icms"] - df["despesas_extras"] - df["vlr_adto"] - df["vlr_saldo"]
    ).round(2)
    df["margem_prevista_pct"] = df.apply(
        lambda r: round((r["sobra_prevista"] / r["vlr_frete"]) * 100, 2) if r["vlr_frete"] > 0 else 0.0,
        axis=1
    )

    def calc_recebido_efetivo(r):
        if pd.notna(r["data_recebimento"]) and r["data_recebimento"]:
            return float(r["vlr_recebido"]) if pd.notna(r["vlr_recebido"]) else float(r["vlr_frete"])
        return None

    df["valor_recebido_efetivo"] = df.apply(calc_recebido_efetivo, axis=1)
    df["sobra_real"] = df.apply(
        lambda r: round(r["valor_recebido_efetivo"] - r["icms"] - r["despesas_extras"] - r["vlr_adto"] - r["vlr_saldo"], 2)
        if pd.notna(r["valor_recebido_efetivo"]) else None,
        axis=1
    )
    df["margem_real_pct"] = df.apply(
        lambda r: round((r["sobra_real"] / r["valor_recebido_efetivo"]) * 100, 2)
        if pd.notna(r["valor_recebido_efetivo"]) and r["valor_recebido_efetivo"] > 0 else None,
        axis=1
    )
    df["icms_guia_est"] = (df["icms"] - df["icms_antecipado"]).round(2)
    return df

def gerar_excel(df: pd.DataFrame, incluir_lucro: bool) -> bytes:
    df_exp = df.copy()
    if not incluir_lucro:
        for col in ["sobra_prevista", "margem_prevista_pct", "sobra_real", "margem_real_pct"]:
            if col in df_exp.columns:
                df_exp = df_exp.drop(columns=[col])
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_exp.to_excel(writer, index=False, sheet_name="Relatorio_Fretes")
    return buffer.getvalue()

def gerar_pdf(df: pd.DataFrame, titulo_filtro: str, incluir_lucro: bool) -> bytes:
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=landscape(A4), leftMargin=18, rightMargin=18, topMargin=20, bottomMargin=20)
    styles = getSampleStyleSheet()
    elementos = []

    elementos.append(Paragraph("<b>PAGNO TRANSPORTES &amp; VIDELOG LOGÍSTICA</b>", styles["Title"]))
    elementos.append(Paragraph(
        f"Extrato Financeiro de Fretes — {titulo_filtro} | Emitido em {datetime.now().strftime('%d/%m/%Y %H:%M')}",
        styles["Normal"]
    ))
    elementos.append(Spacer(1, 10))

    if incluir_lucro:
        cabecalho = ["Data", "Emp/Fil", "Cliente", "CTRC/Vínc.", "Motorista", "Frete", "ICMS", "Desp.", "Adto+Saldo", "Sobra Prev.", "Marg.%", "Receb."]
    else:
        cabecalho = ["Data", "Emp/Fil", "Cliente", "CTRC/Vínc.", "Motorista", "Frete", "ICMS", "Desp.", "Adto", "Saldo", "Status", "Receb."]

    dados = [cabecalho]
    for _, r in df.head(350).iterrows():
        rec_txt = fmt_data_br(r["data_recebimento"]) if pd.notna(r["data_recebimento"]) and r["data_recebimento"] else "A Receber"
        vinc = f"/{r['ctrc_vinculado']}" if r["ctrc_vinculado"] else ""
        ctrc_txt = f"{r['ctrc'] or '-'}{vinc}"[:13]
        if incluir_lucro:
            dados.append([
                fmt_data_br(r["data_frete"]),
                f"{r['transportadora'][:3]}-{r['filial']}",
                str(r["cliente"])[:15],
                ctrc_txt,
                str(r["motorista"])[:18],
                fmt_moeda(r["vlr_frete"]),
                fmt_moeda(r["icms"]),
                fmt_moeda(r["despesas_extras"]),
                fmt_moeda(r["vlr_adto"] + r["vlr_saldo"]),
                fmt_moeda(r["sobra_prevista"]),
                fmt_pct(r["margem_prevista_pct"]),
                rec_txt,
            ])
        else:
            dados.append([
                fmt_data_br(r["data_frete"]),
                f"{r['transportadora'][:3]}-{r['filial']}",
                str(r["cliente"])[:15],
                ctrc_txt,
                str(r["motorista"])[:18],
                fmt_moeda(r["vlr_frete"]),
                fmt_moeda(r["icms"]),
                fmt_moeda(r["despesas_extras"]),
                fmt_moeda(r["vlr_adto"]),
                fmt_moeda(r["vlr_saldo"]),
                str(r["status"]),
                rec_txt,
            ])

    tot_frete = df["vlr_frete"].sum()
    tot_icms = df["icms"].sum()
    tot_icms_ant = df["icms_antecipado"].sum()
    tot_desp = df["despesas_extras"].sum()
    tot_adto = df["vlr_adto"].sum()
    tot_saldo = df["vlr_saldo"].sum()

    if incluir_lucro:
        tot_sobra = df["sobra_prevista"].sum()
        tot_pct = (tot_sobra / tot_frete * 100) if tot_frete > 0 else 0.0
        dados.append([
            "TOTAL", f"{len(df)} fr.", "", "", "",
            fmt_moeda(tot_frete), fmt_moeda(tot_icms), fmt_moeda(tot_desp),
            fmt_moeda(tot_adto + tot_saldo), fmt_moeda(tot_sobra), fmt_pct(tot_pct), ""
        ])
    else:
        dados.append([
            "TOTAL", f"{len(df)} fr.", "", "", "",
            fmt_moeda(tot_frete), fmt_moeda(tot_icms), fmt_moeda(tot_desp),
            fmt_moeda(tot_adto), fmt_moeda(tot_saldo), "", ""
        ])

    tabela = Table(dados, repeatRows=1)
    tabela.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#C8102E")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 7.2),
        ("ALIGN", (5, 1), (10, -1), "RIGHT"),
        ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#CBD5E1")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, colors.HexColor("#F8FAFC")]),
        ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#F1F5F9")),
        ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
    ]))
    elementos.append(tabela)
    elementos.append(Spacer(1, 10))

    resumo_txt = (
        f"<b>Fechamento ICMS (Estimado):</b> ICMS Total: {fmt_moeda(tot_icms)} &nbsp;|&nbsp; "
        f"ICMS Antecipado / GNRE já pago: {fmt_moeda(tot_icms_ant)} &nbsp;|&nbsp; "
        f"<b>Guia Mensal Estimada (Total − Antec.): {fmt_moeda(tot_icms - tot_icms_ant)}</b>"
    )
    if incluir_lucro:
        df_rec = df[df["sobra_real"].notna()]
        if not df_rec.empty:
            sr = df_rec["sobra_real"].sum()
            br = df_rec["valor_recebido_efetivo"].sum()
            pr = (sr / br * 100) if br > 0 else 0.0
            resumo_txt += f"<br/><b>Sobra Real de Caixa ({len(df_rec)} recebidos):</b> {fmt_moeda(sr)} ({fmt_pct(pr)})"
    elementos.append(Paragraph(resumo_txt, styles["Normal"]))
    doc.build(elementos)
    return buffer.getvalue()

def atualizar_frete(frete_id: int, dados: dict):
    supabase.table("fretes").update(dados).eq("id", int(frete_id)).execute()

def excluir_frete(frete_id: int):
    supabase.table("fretes").delete().eq("id", int(frete_id)).execute()

def esta_vencido(r) -> bool:
    if r.get("tipo_cte") == "SUBSTITUIDO":
        return False
    if pd.notna(r["data_recebimento"]) and r["data_recebimento"]:
        return False
    if pd.isna(r["data_vencimento"]) or not r["data_vencimento"]:
        return False
    try:
        dt_v = datetime.strptime(str(r["data_vencimento"])[:10], "%Y-%m-%d").date()
        return dt_v < date.today()
    except ValueError:
        return False

def match_busca(df_in: pd.DataFrame, termo_raw: str) -> pd.DataFrame:
    t = termo_raw.strip().upper()
    if not t:
        return df_in
    return df_in[
        df_in["motorista"].fillna("").astype(str).str.upper().str.contains(t, na=False)
        | df_in["placa"].fillna("").astype(str).str.upper().str.contains(t, na=False)
        | df_in["ctrc"].fillna("").astype(str).str.upper().str.contains(t, na=False)
        | df_in["ctrc_vinculado"].fillna("").astype(str).str.upper().str.contains(t, na=False)
        | df_in["cliente"].fillna("").astype(str).str.upper().str.contains(t, na=False)
        | df_in["observacao"].fillna("").astype(str).str.upper().str.contains(t, na=False)
    ]

def render_editar_excluir(r, prefixo: str):
    fid = int(r["id"])
    with st.expander("⚙️ Editar ou Excluir Frete"):
        if r["status"] == "CONFERIDO":
            st.warning("🔒 Este frete já está CONFERIDO. Reabra na aba 'Conferência' antes de editar ou excluir.")
            return

        confirm_key = f"confirm_del_{prefixo}_{fid}"
        if not st.session_state.get(confirm_key, False):
            if st.button("🗑️ Excluir este Frete", key=f"btn_del_{prefixo}_{fid}"):
                st.session_state[confirm_key] = True
                st.rerun()
        else:
            st.error(f"Tem certeza que deseja excluir o CTRC **{r['ctrc'] or fid}** ({r['motorista']})?")
            c_sim, c_nao = st.columns(2)
            if c_sim.button("✅ Sim, excluir definitivamente", key=f"yes_del_{prefixo}_{fid}", type="primary", use_container_width=True):
                excluir_frete(fid)
                registrar_log(user["nome"], "EXCLUIR_FRETE", fid, f"CTRC {r['ctrc']} | {r['cliente']} | {r['motorista']} | {fmt_moeda(r['vlr_frete'])}")
                st.session_state.pop(confirm_key, None)
                st.success("Frete excluído.")
                st.rerun()
            if c_nao.button("❌ Cancelar", key=f"no_del_{prefixo}_{fid}", use_container_width=True):
                st.session_state[confirm_key] = False
                st.rerun()

        st.divider()

        transp_opcoes = ["PAGNO", "VIDELOG"]
        filial_opcoes = ["SC", "PR", "SP", "MG", "GO", "RS"]
        idx_transp = transp_opcoes.index(r["transportadora"]) if r["transportadora"] in transp_opcoes else 0
        idx_filial = filial_opcoes.index(r["filial"]) if r["filial"] in filial_opcoes else 0
        tipo_atual = r["tipo_cte"] if r["tipo_cte"] in TIPOS_CTE else "NORMAL"
        idx_tipo = TIPOS_CTE.index(tipo_atual)

        dt_venc_val = None
        if pd.notna(r["data_vencimento"]) and r["data_vencimento"]:
            try:
                dt_venc_val = datetime.strptime(str(r["data_vencimento"])[:10], "%Y-%m-%d").date()
            except ValueError:
                dt_venc_val = None

        vlr_rec_default = float(r["vlr_recebido"]) if pd.notna(r["vlr_recebido"]) else 0.0

        with st.form(f"form_edit_{prefixo}_{fid}"):
            e1, e2, e3, e4, e5 = st.columns(5)
            ed_transp = e1.selectbox("Transportadora", transp_opcoes, index=idx_transp)
            ed_filial = e2.selectbox("Filial", filial_opcoes, index=idx_filial)
            ed_data = e3.date_input("Data", value=r["data_frete"])
            ed_venc = e4.date_input("Venc. Cliente (opc.)", value=dt_venc_val)
            ed_tipo = e5.selectbox("Tipo CT-e", TIPOS_CTE, index=idx_tipo, format_func=lambda x: LABEL_TIPO_CTE[x])

            e6, e7, e8, e9 = st.columns(4)
            ed_ctrc = e6.text_input("CTRC / CT-e", value=str(r["ctrc"] or ""))
            ed_vinc = e7.text_input("CTRC Vinculado / Subst.", value=str(r["ctrc_vinculado"] or ""))
            ed_cliente = e8.text_input("Cliente", value=str(r["cliente"] or ""))
            ed_placa = e9.text_input("Placa", value=str(r["placa"] or ""))

            e10, e11, e12 = st.columns([1.2, 1.2, 1.6])
            ed_coleta = e10.text_input("Coleta", value=str(r["coleta"] or ""))
            ed_entrega = e11.text_input("Entrega", value=str(r["entrega"] or ""))
            ed_motorista = e12.text_input("Motorista", value=str(r["motorista"] or ""))

            v1, v2, v3, v4, v5, v6 = st.columns(6)
            ed_frete = v1.number_input("Vlr. Frete", value=float(r["vlr_frete"]), min_value=0.0, step=10.0, format="%.2f")
            ed_icms = v2.number_input("ICMS Total", value=float(r["icms"]), min_value=0.0, step=10.0, format="%.2f")
            ed_icms_ant = v3.number_input("ICMS Antec. (GNRE)", value=float(r["icms_antecipado"]), min_value=0.0, step=10.0, format="%.2f")
            ed_desp = v4.number_input("Desp. Extras", value=float(r["despesas_extras"]), min_value=0.0, step=10.0, format="%.2f")
            ed_adto = v5.number_input("Adto", value=float(r["vlr_adto"]), min_value=0.0, step=10.0, format="%.2f")
            ed_saldo = v6.number_input("Saldo", value=float(r["vlr_saldo"]), min_value=0.0, step=10.0, format="%.2f")

            o1, o2 = st.columns([2.2, 1])
            ed_obs = o1.text_input("Observação (despesas, motivo rejeição, ST etc.)", value=str(r["observacao"] or ""))
            ed_vlr_rec = o2.number_input("Vlr. Recebido (se já recebido)", value=vlr_rec_default, min_value=0.0, step=10.0, format="%.2f")

            if st.form_submit_button("💾 Salvar Alterações", type="primary", use_container_width=True):
                if not ed_cliente.strip() or not ed_motorista.strip():
                    st.error("Cliente e Motorista são obrigatórios.")
                else:
                    payload = {
                        "transportadora": ed_transp,
                        "filial": ed_filial,
                        "data_frete": ed_data.strftime("%Y-%m-%d"),
                        "data_vencimento": ed_venc.strftime("%Y-%m-%d") if ed_venc else None,
                        "tipo_cte": ed_tipo,
                        "ctrc": ed_ctrc.strip(),
                        "ctrc_vinculado": ed_vinc.strip() or None,
                        "cliente": ed_cliente.strip().upper(),
                        "coleta": ed_coleta.strip().upper(),
                        "entrega": ed_entrega.strip().upper(),
                        "motorista": ed_motorista.strip().upper(),
                        "placa": ed_placa.strip().upper(),
                        "vlr_frete": ed_frete,
                        "icms": ed_icms,
                        "icms_antecipado": ed_icms_ant,
                        "despesas_extras": ed_desp,
                        "vlr_adto": ed_adto,
                        "vlr_saldo": ed_saldo,
                        "observacao": ed_obs.strip() or None,
                    }
                    if pd.notna(r["data_recebimento"]) and r["data_recebimento"]:
                        payload["vlr_recebido"] = ed_vlr_rec if ed_vlr_rec > 0 else ed_frete
                    elif ed_vlr_rec > 0:
                        payload["vlr_recebido"] = ed_vlr_rec

                    atualizar_frete(fid, payload)
                    registrar_log(
                        user["nome"], "EDITAR_FRETE", fid,
                        f"CTRC {ed_ctrc.strip()} | Tipo: {ed_tipo} | Frete: {fmt_moeda(r['vlr_frete'])} -> {fmt_moeda(ed_frete)} | Desp.: {fmt_moeda(ed_desp)}"
                    )
                    st.success("Frete atualizado com sucesso!")
                    st.rerun()

# ==========================================
# BARRA LATERAL (LOGO, MENU E TROCA DE SENHA)
# ==========================================
with st.sidebar:
    st.image(LOGO_URL, use_container_width=True)
    st.markdown(f"**👤 {user['nome']}** &nbsp;•&nbsp; `{perfil.upper()}`")
    st.divider()

    opcoes_menu = ["📊 Painel e Relatórios"]
    if perfil in ("admin", "operacional"):
        opcoes_menu.append("➕ Lançar Frete")
    if perfil in ("admin", "financeiro"):
        opcoes_menu.append("💰 Baixas e Recebimentos")
    if perfil in ("admin", "conferencia"):
        opcoes_menu.append("✅ Conferência")
    if perfil == "admin":
        opcoes_menu.append("📥 Importar Planilha (.xlsm)")
        opcoes_menu.append("👥 Usuários e Auditoria")

    pagina = st.radio("Navegação", opcoes_menu)

    st.divider()
    with st.expander("🔑 Trocar Minha Senha"):
        with st.form("form_minha_senha", clear_on_submit=True):
            s_atual = st.text_input("Senha atual", type="password")
            s_nova = st.text_input("Nova senha", type="password")
            s_conf = st.text_input("Confirmar nova senha", type="password")
            if st.form_submit_button("Atualizar Senha", use_container_width=True):
                if hash_senha(s_atual) != user["senha_hash"]:
                    st.error("Senha atual incorreta.")
                elif len(s_nova) < 4:
                    st.warning("Use pelo menos 4 caracteres.")
                elif s_nova != s_conf:
                    st.error("As senhas não conferem.")
                else:
                    novo_h = hash_senha(s_nova)
                    supabase.table("usuarios").update({"senha_hash": novo_h}).eq("id", user["id"]).execute()
                    st.session_state.usuario["senha_hash"] = novo_h
                    st.success("Senha alterada!")

    if st.button("Sair do Sistema", use_container_width=True):
        st.session_state.usuario = None
        st.rerun()

# ==========================================
# 1. PAINEL EXECUTIVO, LUCRATIVIDADE E ICMS
# ==========================================
if pagina == "📊 Painel e Relatórios":
    st.title("📊 Painel Financeiro & Lucratividade")
    df = carregar_fretes()

    if df.empty:
        st.info("Nenhum frete cadastrado ainda. Use 'Lançar Frete' ou 'Importar Planilha'.")
        st.stop()

    with st.expander("🔍 Filtros", expanded=True):
        c1, c2, c3, c4, c5 = st.columns(5)
        f_transp = c1.multiselect("Transportadora", sorted(df["transportadora"].dropna().unique()))
        f_filial = c2.multiselect("Filial", sorted(df["filial"].dropna().unique()))
        f_status = c3.multiselect("Status Motorista", ["PENDENTE", "ADTO_PAGO", "QUITADO", "CONFERIDO"])
        f_receb = c4.selectbox("Recebimento Cliente", ["Todos", "Recebidos", "A Receber", "🔴 Vencidos"])
        f_busca = c5.text_input("Motorista / Placa / CTRC / Cliente / Obs.")

        d1, d2, d3, d4 = st.columns([1, 1, 1.3, 1.2])
        dt_ini = d1.date_input("Data Inicial", value=df["data_frete"].min())
        dt_fim = d2.date_input("Data Final", value=df["data_frete"].max())
        f_tipo = d3.multiselect("Tipo CT-e", TIPOS_CTE, format_func=lambda x: LABEL_TIPO_CTE[x])
        inc_subst = d4.checkbox("Incluir CT-es Substituídos/Rejeitados nos totais", value=False)

    df_periodo = df[(df["data_frete"] >= dt_ini) & (df["data_frete"] <= dt_fim)].copy()
    if f_transp:
        df_periodo = df_periodo[df_periodo["transportadora"].isin(f_transp)]
    if f_filial:
        df_periodo = df_periodo[df_periodo["filial"].isin(f_filial)]
    if f_status:
        df_periodo = df_periodo[df_periodo["status"].isin(f_status)]
    if f_tipo:
        df_periodo = df_periodo[df_periodo["tipo_cte"].isin(f_tipo)]
    if f_busca:
        df_periodo = match_busca(df_periodo, f_busca)

    qtd_subst_ocultos = 0
    if not inc_subst and "SUBSTITUIDO" not in f_tipo:
        qtd_subst_ocultos = int((df_periodo["tipo_cte"] == "SUBSTITUIDO").sum())
        df_f = df_periodo[df_periodo["tipo_cte"] != "SUBSTITUIDO"].copy()
    else:
        df_f = df_periodo.copy()

    if f_receb == "Recebidos":
        df_f = df_f[df_f["data_recebimento"].notna()]
    elif f_receb == "A Receber":
        df_f = df_f[df_f["data_recebimento"].isna()]
    elif f_receb == "🔴 Vencidos":
        df_f = df_f[df_f.apply(esta_vencido, axis=1)]

    if qtd_subst_ocultos > 0:
        st.info(f"ℹ️ **{qtd_subst_ocultos} CT-e(s) substituído(s)/rejeitado(s)** foram ocultados dos totais para não duplicar faturamento. Marque a caixa acima para exibi-los.")

    qtd_vencidos = int(df_f.apply(esta_vencido, axis=1).sum()) if not df_f.empty else 0
    if qtd_vencidos > 0:
        st.error(f"⚠️ Atenção: existem **{qtd_vencidos} frete(s) vencido(s)** aguardando recebimento do cliente no período.")

    tot_frete = df_f["vlr_frete"].sum()
    tot_recebido_efetivo = df_f["valor_recebido_efetivo"].dropna().sum()
    tot_a_receber = df_f[df_f["data_recebimento"].isna()]["vlr_frete"].sum()
    tot_adto = df_f["vlr_adto"].sum()
    tot_saldo = df_f["vlr_saldo"].sum()
    tot_icms = df_f["icms"].sum()
    tot_icms_ant = df_f["icms_antecipado"].sum()
    tot_icms_guia = tot_icms - tot_icms_ant
    tot_desp = df_f["despesas_extras"].sum()

    # Linha 1: Fluxo Operacional
    k1, k2, k3, k4, k5, k6 = st.columns(6)
    k1.metric("Qtd. Fretes", len(df_f))
    k2.metric("Frete Bruto", fmt_moeda(tot_frete))
    k3.metric("🟢 Recebido (Real)", fmt_moeda(tot_recebido_efetivo))
    k4.metric("🟡 A Receber", fmt_moeda(tot_a_receber))
    k5.metric("Adiantamentos", fmt_moeda(tot_adto))
    k6.metric("Saldo Motorista", fmt_moeda(tot_saldo))

    # Linha 2: Lucratividade Direta + Fechamento de ICMS
    if pode_ver_lucro:
        tot_sobra_prev = df_f["sobra_prevista"].sum()
        margem_prev_pct = (tot_sobra_prev / tot_frete * 100) if tot_frete > 0 else 0.0
        df_rec_ok = df_f[df_f["sobra_real"].notna()]
        tot_sobra_real = df_rec_ok["sobra_real"].sum() if not df_rec_ok.empty else 0.0
        base_rec_ok = df_rec_ok["valor_recebido_efetivo"].sum() if not df_rec_ok.empty else 0.0
        margem_real_pct = (tot_sobra_real / base_rec_ok * 100) if base_rec_ok > 0 else 0.0

        m1, m2, m3, m4, m5, m6 = st.columns(6)
        m1.metric("📈 Sobra Prevista", fmt_moeda(tot_sobra_prev), f"{fmt_pct(margem_prev_pct)} do frete")
        m2.metric(
            "💵 Sobra Real (Caixa)",
            fmt_moeda(tot_sobra_real) if not df_rec_ok.empty else "-",
            f"{fmt_pct(margem_real_pct)} ({len(df_rec_ok)} rec.)" if not df_rec_ok.empty else "Sem recebidos"
        )
        m3.metric("Desp. Extras (Col. M)", fmt_moeda(tot_desp))
        m4.metric("ICMS Total (CT-es)", fmt_moeda(tot_icms))
        m5.metric("ICMS Antec. (GNRE)", fmt_moeda(tot_icms_ant))
        m6.metric("🏛️ ICMS Guia Mensal", fmt_moeda(tot_icms_guia), "Total − GNRE já paga", delta_color="off")
    else:
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Desp. Extras (Col. M)", fmt_moeda(tot_desp))
        m2.metric("ICMS Total (CT-es)", fmt_moeda(tot_icms))
        m3.metric("ICMS Antec. (GNRE)", fmt_moeda(tot_icms_ant))
        m4.metric("🏛️ ICMS Guia Mensal", fmt_moeda(tot_icms_guia), "Total − GNRE já paga", delta_color="off")

    # Gráficos Executivos
    if not df_f.empty:
        g1, g2 = st.columns(2)
        with g1:
            df_mes = df_f.copy()
            df_mes["mes"] = pd.to_datetime(df_mes["data_frete"]).dt.strftime("%Y-%m")
            if pode_ver_lucro:
                res_mes = df_mes.groupby("mes", as_index=False)[["vlr_frete", "sobra_prevista"]].sum().sort_values("mes")
                fig1 = go.Figure()
                fig1.add_bar(x=res_mes["mes"], y=res_mes["vlr_frete"], name="Frete Bruto", marker_color="#CBD5E1")
                fig1.add_bar(x=res_mes["mes"], y=res_mes["sobra_prevista"], name="Sobra Prevista", marker_color="#C8102E")
                fig1.update_layout(barmode="group", title="Faturamento vs. Sobra Mensal", height=300, margin=dict(l=10, r=10, t=40, b=10))
            else:
                res_mes = df_mes.groupby("mes", as_index=False)["vlr_frete"].sum().sort_values("mes")
                fig1 = px.bar(
                    res_mes, x="mes", y="vlr_frete",
                    title="Faturamento Mensal (Frete Bruto)",
                    labels={"mes": "Mês", "vlr_frete": "Valor (R$)"},
                    color_discrete_sequence=["#C8102E"]
                )
                fig1.update_layout(height=300, margin=dict(l=10, r=10, t=40, b=10))
            st.plotly_chart(fig1, use_container_width=True)

        with g2:
            res_fil = df_f.groupby(["filial", "transportadora"], as_index=False)["vlr_frete"].sum()
            fig2 = px.bar(
                res_fil, x="filial", y="vlr_frete", color="transportadora", barmode="group",
                title="Pagno vs. Videlog por Filial",
                labels={"filial": "Filial", "vlr_frete": "Valor (R$)", "transportadora": "Empresa"},
                color_discrete_map={"PAGNO": "#C8102E", "VIDELOG": "#334155"}
            )
            fig2.update_layout(height=300, margin=dict(l=10, r=10, t=40, b=10))
            st.plotly_chart(fig2, use_container_width=True)

        if pode_ver_lucro:
            g3, g4 = st.columns(2)
            with g3:
                res_cli = df_f.groupby("cliente", as_index=False)[["vlr_frete", "sobra_prevista"]].sum()
                res_cli = res_cli.sort_values("sobra_prevista", ascending=False).head(10).sort_values("sobra_prevista")
                cores_cli = ["#991B1B" if v < 0 else "#C8102E" for v in res_cli["sobra_prevista"]]
                fig3 = go.Figure(go.Bar(
                    x=res_cli["sobra_prevista"], y=res_cli["cliente"], orientation="h",
                    marker_color=cores_cli
                ))
                fig3.update_layout(title="Top 10 Clientes por Sobra Prevista (R$)", height=310, margin=dict(l=10, r=10, t=40, b=10))
                st.plotly_chart(fig3, use_container_width=True)

            with g4:
                df_rota = df_f.copy()
                df_rota["rota"] = df_rota["coleta"].fillna("-").str.strip() + " → " + df_rota["entrega"].fillna("-").str.strip()
                res_rota = df_rota.groupby("rota", as_index=False)["sobra_prevista"].sum()
                res_rota = res_rota.sort_values("sobra_prevista", ascending=False).head(10).sort_values("sobra_prevista")
                cores_rota = ["#991B1B" if v < 0 else "#334155" for v in res_rota["sobra_prevista"]]
                fig4 = go.Figure(go.Bar(
                    x=res_rota["sobra_prevista"], y=res_rota["rota"], orientation="h",
                    marker_color=cores_rota
                ))
                fig4.update_layout(title="Top 10 Rotas por Sobra Prevista (R$)", height=310, margin=dict(l=10, r=10, t=40, b=10))
                st.plotly_chart(fig4, use_container_width=True)

    st.divider()

    df_view = df_f.copy()
    df_view["Recebimento"] = df_view.apply(
        lambda r: f"🟢 {fmt_data_br(r['data_recebimento'])}" if pd.notna(r["data_recebimento"]) and r["data_recebimento"]
        else ("⛔ Subst." if r["tipo_cte"] == "SUBSTITUIDO" else ("🔴 Vencido" if esta_vencido(r) else "🟡 A Receber")),
        axis=1
    )
    df_view["CTRC_Disp"] = df_view.apply(
        lambda r: f"{r['ctrc'] or '-'}/{r['ctrc_vinculado']}" if r["ctrc_vinculado"] else f"{r['ctrc'] or '-'}",
        axis=1
    )
    df_view["Tipo"] = df_view["tipo_cte"].map(LABEL_TIPO_CTE)

    if pode_ver_lucro:
        colunas_tabela = [
            "data_frete", "transportadora", "filial", "cliente", "CTRC_Disp", "Tipo", "motorista",
            "vlr_frete", "icms", "despesas_extras", "vlr_adto", "vlr_saldo",
            "sobra_prevista", "margem_prevista_pct", "valor_recebido_efetivo", "sobra_real", "Recebimento", "status"
        ]
    else:
        colunas_tabela = [
            "data_frete", "transportadora", "filial", "cliente", "CTRC_Disp", "Tipo", "motorista",
            "vlr_frete", "icms", "despesas_extras", "vlr_adto", "vlr_saldo", "Recebimento", "status"
        ]

    st.dataframe(
        df_view[colunas_tabela],
        use_container_width=True,
        hide_index=True,
        column_config={
            "data_frete": st.column_config.DateColumn("Data", format="DD/MM/YYYY"),
            "CTRC_Disp": "CTRC / Vínc.",
            "vlr_frete": st.column_config.NumberColumn("Vlr. Frete", format="R$ %.2f"),
            "icms": st.column_config.NumberColumn("ICMS", format="R$ %.2f"),
            "despesas_extras": st.column_config.NumberColumn("Desp. Extras", format="R$ %.2f"),
            "vlr_adto": st.column_config.NumberColumn("Adto", format="R$ %.2f"),
            "vlr_saldo": st.column_config.NumberColumn("Saldo", format="R$ %.2f"),
            "sobra_prevista": st.column_config.NumberColumn("Sobra Prev.", format="R$ %.2f"),
            "margem_prevista_pct": st.column_config.NumberColumn("Marg. %", format="%.1f%%"),
            "valor_recebido_efetivo": st.column_config.NumberColumn("Vlr. Recebido", format="R$ %.2f"),
            "sobra_real": st.column_config.NumberColumn("Sobra Real", format="R$ %.2f"),
            "status": "Status"
        }
    )

    b_exp1, b_exp2 = st.columns(2)
    b_exp1.download_button(
        label="⬇️ Exportar Relatório Filtrado (Excel)",
        data=gerar_excel(df_f, pode_ver_lucro),
        file_name=f"relatorio_fretes_{date.today().strftime('%Y%m%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )
    titulo_pdf = f"{dt_ini.strftime('%d/%m/%Y')} a {dt_fim.strftime('%d/%m/%Y')}"
    b_exp2.download_button(
        label="📄 Exportar Extrato Pronto (PDF)",
        data=gerar_pdf(df_f, titulo_pdf, pode_ver_lucro),
        file_name=f"extrato_fretes_{date.today().strftime('%Y%m%d')}.pdf",
        mime="application/pdf",
        type="primary",
        use_container_width=True
    )

# ==========================================
# 2. LANÇAR FRETE (OPERACIONAL / ADMIN)
# ==========================================
elif pagina == "➕ Lançar Frete":
    st.title("➕ Lançamento de Fretes")
    aba_novo, aba_corrigir = st.tabs(["📝 Novo Frete", "✏️ Corrigir / Excluir Pendentes"])

    with aba_novo:
        with st.form("form_novo_frete", clear_on_submit=True):
            c1, c2, c3, c4, c5 = st.columns(5)
            transportadora = c1.selectbox("Transportadora", ["PAGNO", "VIDELOG"])
            filial = c2.selectbox("Filial", ["SC", "PR", "SP", "MG", "GO", "RS"])
            data_frete = c3.date_input("Data do Frete", value=date.today())
            data_venc = c4.date_input("Venc. Cliente (opc.)", value=None)
            tipo_cte = c5.selectbox("Tipo CT-e", TIPOS_CTE, format_func=lambda x: LABEL_TIPO_CTE[x])

            c6, c7, c8, c9 = st.columns([1, 1, 1.5, 1])
            ctrc = c6.text_input("CTRC / CT-e").strip()
            ctrc_vinculado = c7.text_input("CTRC Vinculado (opc.)", help="Use se este CT-e substitui ou foi rejeitado e ligado a outro.").strip()
            cliente = c8.text_input("Empresa / Cliente").strip().upper()
            placa = c9.text_input("Placa").strip().upper()

            c10, c11, c12 = st.columns([1.2, 1.2, 1.8])
            coleta = c10.text_input("Cidade de Coleta").strip().upper()
            entrega = c11.text_input("Cidade de Entrega").strip().upper()
            motorista = c12.text_input("Motorista").strip().upper()

            st.markdown("#### Valores Financeiros")
            v1, v2, v3, v4, v5 = st.columns(5)
            vlr_frete = v1.number_input("Vlr. Frete (R$)", min_value=0.0, step=10.0, format="%.2f")
            icms = v2.number_input("ICMS Total (R$)", min_value=0.0, step=10.0, format="%.2f")
            icms_ant = v3.number_input("ICMS Antec. / GNRE (R$)", min_value=0.0, step=10.0, format="%.2f", help="Já incluso no ICMS Total — não desconta 2x no lucro.")
            desp_extras = v4.number_input("Desp. Extras (R$)", min_value=0.0, step=10.0, format="%.2f", help="Pedágio, descarga, diária, seguro etc.")
            vlr_adto = v5.number_input("Adiantamento (R$)", min_value=0.0, step=10.0, format="%.2f")

            s1, s2 = st.columns([1, 2.2])
            saldo_calc = round(vlr_frete - icms - desp_extras - vlr_adto, 2)
            vlr_saldo = s1.number_input("Saldo a Pagar (R$) — ajustável", value=max(saldo_calc, 0.0), step=10.0, format="%.2f")
            observacao = s2.text_input("Observação (opc.)", placeholder="Ex.: Pedágio R$ 200 / Descarga R$ 120 / Subcontratação s/ pedágio")

            salvar = st.form_submit_button("💾 Salvar Frete", type="primary", use_container_width=True)
            if salvar:
                if not cliente or not motorista:
                    st.error("Preencha pelo menos Cliente e Motorista.")
                else:
                    novo = {
                        "transportadora": transportadora,
                        "filial": filial,
                        "data_frete": data_frete.strftime("%Y-%m-%d"),
                        "data_vencimento": data_venc.strftime("%Y-%m-%d") if data_venc else None,
                        "tipo_cte": tipo_cte,
                        "cliente": cliente,
                        "coleta": coleta,
                        "entrega": entrega,
                        "motorista": motorista,
                        "placa": placa,
                        "ctrc": ctrc,
                        "ctrc_vinculado": ctrc_vinculado or None,
                        "vlr_frete": vlr_frete,
                        "icms": icms,
                        "icms_antecipado": icms_ant,
                        "despesas_extras": desp_extras,
                        "vlr_adto": vlr_adto,
                        "vlr_saldo": vlr_saldo,
                        "observacao": observacao.strip() or None,
                        "status": "PENDENTE",
                        "criado_por": user["nome"],
                    }
                    supabase.table("fretes").insert(novo).execute()
                    st.success(f"Frete CTRC {ctrc} lançado com sucesso!")

    with aba_corrigir:
        st.caption("Apenas fretes ainda PENDENTES (sem baixas) podem ser corrigidos ou excluídos aqui.")
        df = carregar_fretes()
        pendentes = df[df["status"] == "PENDENTE"] if not df.empty else pd.DataFrame()
        busca_op = st.text_input("Buscar CTRC, Vínculo, Motorista ou Cliente", key="busca_op")
        if busca_op and not pendentes.empty:
            pendentes = match_busca(pendentes, busca_op)
        if pendentes.empty:
            st.info("Nenhum frete pendente encontrado.")
        else:
            for _, r in pendentes.head(20).iterrows():
                with st.container(border=True):
                    vinc_txt = f" (Vínculo: {r['ctrc_vinculado']})" if r["ctrc_vinculado"] else ""
                    st.markdown(f"**CTRC {r['ctrc'] or '-'}{vinc_txt} | {r['transportadora']} - {r['filial']} | {r['cliente']}**")
                    st.caption(f"📅 {fmt_data_br(r['data_frete'])} • 🚛 {r['motorista']} ({r['placa'] or '-'}) • Frete: {fmt_moeda(r['vlr_frete'])} • Desp.: {fmt_moeda(r['despesas_extras'])}")
                    render_editar_excluir(r, prefixo="op")

# ==========================================
# 3. BAIXAS E RECEBIMENTOS (VISUAL EM CARDS)
# ==========================================
elif pagina == "💰 Baixas e Recebimentos":
    st.title("💰 Central de Baixas e Recebimentos")
    st.caption("Baixe ou estorne Adiantamento, Saldo e Recebimento do Cliente (informando o valor real recebido se houver desconto/ST).")

    df = carregar_fretes()
    if df.empty:
        st.info("Nenhum frete cadastrado.")
        st.stop()

    f1, f2, f3, f4 = st.columns([1.4, 1.0, 1.5, 1.1])
    filtro_visao = f1.selectbox(
        "Mostrar:",
        [
            "Com Pendências (Ativos)",
            "Todos os Fretes",
            "Só Adto Pendente",
            "Só Saldo Pendente",
            "Só A Receber",
            "🔴 Vencidos",
            "🔄 Subcontratação",
            "⛔ Substituídos / Rejeitados",
        ]
    )
    f_filial_b = f2.multiselect("Filial", sorted(df["filial"].dropna().unique()))
    busca_b = f3.text_input("Buscar CTRC, Vínculo, Motorista ou Cliente", placeholder="Ex: 1508 ou DOUGLAS")
    data_padrao = f4.date_input("📅 Data para novas baixas", value=date.today())

    df_b = df.copy()
    if f_filial_b:
        df_b = df_b[df_b["filial"].isin(f_filial_b)]
    if busca_b:
        df_b = match_busca(df_b, busca_b)

    if filtro_visao == "Com Pendências (Ativos)":
        df_b = df_b[
            (df_b["tipo_cte"] != "SUBSTITUIDO")
            & (
                (df_b["data_pgto_saldo"].isna())
                | ((df_b["vlr_adto"] > 0) & (df_b["data_pgto_adto"].isna()))
                | (df_b["data_recebimento"].isna())
            )
        ]
    elif filtro_visao == "Só Adto Pendente":
        df_b = df_b[(df_b["tipo_cte"] != "SUBSTITUIDO") & (df_b["vlr_adto"] > 0) & (df_b["data_pgto_adto"].isna())]
    elif filtro_visao == "Só Saldo Pendente":
        df_b = df_b[(df_b["tipo_cte"] != "SUBSTITUIDO") & (df_b["data_pgto_saldo"].isna())]
    elif filtro_visao == "Só A Receber":
        df_b = df_b[(df_b["tipo_cte"] != "SUBSTITUIDO") & (df_b["data_recebimento"].isna())]
    elif filtro_visao == "🔴 Vencidos":
        df_b = df_b[df_b.apply(esta_vencido, axis=1)]
    elif filtro_visao == "🔄 Subcontratação":
        df_b = df_b[df_b["tipo_cte"] == "SUBCONTRATACAO"]
    elif filtro_visao == "⛔ Substituídos / Rejeitados":
        df_b = df_b[df_b["tipo_cte"] == "SUBSTITUIDO"]

    st.caption(f"Exibindo **{min(len(df_b), 30)}** de **{len(df_b)}** fretes encontrados.")

    for _, r in df_b.head(30).iterrows():
        fid = int(r["id"])
        travado = r["status"] == "CONFERIDO" and perfil != "admin"
        vencido = esta_vencido(r)

        badge_status = (
            '<span class="badge badge-info">🔵 CONFERIDO</span>' if r["status"] == "CONFERIDO"
            else '<span class="badge badge-ok">🟢 QUITADO</span>' if r["status"] == "QUITADO"
            else '<span class="badge badge-warn">🟡 ADTO PAGO</span>' if r["status"] == "ADTO_PAGO"
            else '<span class="badge badge-warn">🟠 PENDENTE</span>'
        )
        badge_rec = (
            '<span class="badge badge-ok">💵 RECEBIDO</span>'
            if pd.notna(r["data_recebimento"]) and r["data_recebimento"]
            else ('<span class="badge badge-danger">🔴 VENCIDO</span>' if vencido else '<span class="badge badge-neutral">⏳ A RECEBER</span>')
        )
        badge_tipo = ""
        if r["tipo_cte"] == "SUBCONTRATACAO":
            badge_tipo = '<span class="badge badge-neutral">🔄 SUBCONTRATAÇÃO</span>'
        elif r["tipo_cte"] == "SUBSTITUIDO":
            badge_tipo = '<span class="badge badge-danger">⛔ SUBSTITUÍDO</span>'

        badge_vinc = f'<span class="badge badge-info">🔗 Vínculo: {r["ctrc_vinculado"]}</span>' if r["ctrc_vinculado"] else ""
        venc_txt = f" &nbsp;•&nbsp; ⏰ Venc: {fmt_data_br(r['data_vencimento'])}" if pd.notna(r["data_vencimento"]) and r["data_vencimento"] else ""

        with st.container(border=True):
            st.markdown(
                f"""
                <div class="card-title">
                    CTRC {r['ctrc'] or '-'} &nbsp;|&nbsp; {r['transportadora']} - {r['filial']} &nbsp;|&nbsp; {r['cliente']}
                    &nbsp;&nbsp;{badge_status}{badge_rec}{badge_tipo}{badge_vinc}
                </div>
                <div class="card-sub">
                    📅 {fmt_data_br(r['data_frete'])}{venc_txt} &nbsp;•&nbsp; 📍 {r['coleta'] or '-'} ➔ {r['entrega'] or '-'}
                    &nbsp;•&nbsp; 🚛 {r['motorista']} ({r['placa'] or '-'})
                </div>
                """,
                unsafe_allow_html=True
            )

            col_adto, col_saldo, col_receb = st.columns(3)

            with col_adto:
                st.markdown(f"**💸 Adiantamento:** {fmt_moeda(r['vlr_adto'])}")
                if r["vlr_adto"] == 0:
                    st.caption("Sem adiantamento neste frete.")
                elif pd.notna(r["data_pgto_adto"]) and r["data_pgto_adto"]:
                    st.caption(f"✅ Pago em {fmt_data_br(r['data_pgto_adto'])} ({r['pago_adto_por'] or 'Importado'})")
                    if st.button("↩️ Retirar Baixa Adto", key=f"undo_adto_{fid}", disabled=travado, use_container_width=True):
                        novo_st = calcular_status(r["vlr_adto"], None, r["data_pgto_saldo"], r["status"])
                        atualizar_frete(fid, {"data_pgto_adto": None, "pago_adto_por": None, "status": novo_st})
                        registrar_log(user["nome"], "ESTORNO_ADTO", fid, f"CTRC {r['ctrc']} | Estornou adto de {fmt_moeda(r['vlr_adto'])}")
                        st.rerun()
                else:
                    st.caption("🟡 Aguardando pagamento")
                    if st.button("✔️ Dar Baixa Adto", key=f"pay_adto_{fid}", type="primary", disabled=travado, use_container_width=True):
                        dt_str = data_padrao.strftime("%Y-%m-%d")
                        novo_st = calcular_status(r["vlr_adto"], dt_str, r["data_pgto_saldo"], r["status"])
                        atualizar_frete(fid, {"data_pgto_adto": dt_str, "pago_adto_por": user["nome"], "status": novo_st})
                        st.rerun()

            with col_saldo:
                st.markdown(f"**🏦 Saldo Motorista:** {fmt_moeda(r['vlr_saldo'])}")
                if pd.notna(r["data_pgto_saldo"]) and r["data_pgto_saldo"]:
                    st.caption(f"✅ Pago em {fmt_data_br(r['data_pgto_saldo'])} ({r['pago_saldo_por'] or 'Importado'})")
                    if st.button("↩️ Retirar Baixa Saldo", key=f"undo_saldo_{fid}", disabled=travado, use_container_width=True):
                        novo_st = calcular_status(r["vlr_adto"], r["data_pgto_adto"], None, r["status"])
                        atualizar_frete(fid, {"data_pgto_saldo": None, "pago_saldo_por": None, "status": novo_st})
                        registrar_log(user["nome"], "ESTORNO_SALDO", fid, f"CTRC {r['ctrc']} | Estornou saldo de {fmt_moeda(r['vlr_saldo'])}")
                        st.rerun()
                else:
                    st.caption("🟡 Aguardando quitação")
                    if st.button("✔️ Dar Baixa Saldo", key=f"pay_saldo_{fid}", type="primary", disabled=travado, use_container_width=True):
                        dt_str = data_padrao.strftime("%Y-%m-%d")
                        novo_st = calcular_status(r["vlr_adto"], r["data_pgto_adto"], dt_str, r["status"])
                        atualizar_frete(fid, {"data_pgto_saldo": dt_str, "pago_saldo_por": user["nome"], "status": novo_st})
                        st.rerun()

            with col_receb:
                st.markdown(f"**💵 A Receber (Cliente):** {fmt_moeda(r['vlr_frete'])}")
                if pd.notna(r["data_recebimento"]) and r["data_recebimento"]:
                    v_efet = r["valor_recebido_efetivo"]
                    st.caption(f"✅ Recebido **{fmt_moeda(v_efet)}** em {fmt_data_br(r['data_recebimento'])} ({r['recebido_por'] or '-'})")
                    dif = round(float(v_efet) - float(r["vlr_frete"]), 2)
                    if abs(dif) >= 0.01:
                        st.caption(f"⚠️ Dif. vs. Frete Bruto: **{fmt_moeda(dif)}**")
                    if st.button("↩️ Retirar Recebimento", key=f"undo_rec_{fid}", disabled=travado, use_container_width=True):
                        atualizar_frete(fid, {"data_recebimento": None, "recebido_por": None, "vlr_recebido": None})
                        registrar_log(user["nome"], "ESTORNO_RECEBIMENTO", fid, f"CTRC {r['ctrc']} | Estornou recebimento de {fmt_moeda(v_efet)}")
                        st.rerun()
                else:
                    vlr_sug = float(r["vlr_recebido"]) if pd.notna(r["vlr_recebido"]) and r["vlr_recebido"] > 0 else float(r["vlr_frete"])
                    vlr_rec_in = st.number_input(
                        "Valor efetivo recebido (R$)",
                        value=vlr_sug, min_value=0.0, step=10.0, format="%.2f",
                        key=f"vlr_rec_in_{fid}", disabled=travado, label_visibility="collapsed"
                    )
                    if st.button("✔️ Marcar Recebido", key=f"pay_rec_{fid}", type="primary", disabled=travado, use_container_width=True):
                        dt_str = data_padrao.strftime("%Y-%m-%d")
                        atualizar_frete(fid, {
                            "data_recebimento": dt_str,
                            "recebido_por": user["nome"],
                            "vlr_recebido": round(float(vlr_rec_in), 2)
                        })
                        st.rerun()

            if pode_ver_lucro:
                badges_m = badge_margem_html(r["sobra_prevista"], r["margem_prevista_pct"], "Sobra Prev.")
                if pd.notna(r["sobra_real"]):
                    badges_m += " &nbsp;" + badge_margem_html(r["sobra_real"], r["margem_real_pct"], "Sobra Real")
                icms_info = f"ICMS: {fmt_moeda(r['icms'])}"
                if r["icms_antecipado"] > 0:
                    icms_info += f" (GNRE: {fmt_moeda(r['icms_antecipado'])})"
                obs_html = f"<br/><span style='color:#475569; font-size:12px;'>📝 {r['observacao']}</span>" if r["observacao"] else ""
                st.markdown(
                    f"""<div class="margem-strip">{badges_m} &nbsp;|&nbsp; <span>{icms_info} • Desp. Extras: {fmt_moeda(r['despesas_extras'])}</span>{obs_html}</div>""",
                    unsafe_allow_html=True
                )
            elif r["observacao"] or r["despesas_extras"] > 0:
                txt_info = f"Desp. Extras: {fmt_moeda(r['despesas_extras'])}"
                if r["observacao"]:
                    txt_info += f" • 📝 {r['observacao']}"
                st.caption(txt_info)

            if perfil == "admin":
                render_editar_excluir(r, prefixo="fin")

# ==========================================
# 4. CONFERÊNCIA (CONFERÊNCIA / ADMIN)
# ==========================================
elif pagina == "✅ Conferência":
    st.title("✅ Conferência e Fechamento")
    df = carregar_fretes()

    aba_conf = st.radio("Visualizar:", ["Aguardando Conferência (Quitados)", "Já Conferidos"], horizontal=True)
    if aba_conf == "Aguardando Conferência (Quitados)":
        lista = df[(df["status"] == "QUITADO") & (df["tipo_cte"] != "SUBSTITUIDO")] if not df.empty else pd.DataFrame()
    else:
        lista = df[df["status"] == "CONFERIDO"] if not df.empty else pd.DataFrame()

    if lista.empty:
        st.info("Nenhum frete nesta lista.")
        st.stop()

    for _, r in lista.head(30).iterrows():
        fid = int(r["id"])
        with st.container(border=True):
            c1, c2 = st.columns([3, 1])
            with c1:
                vinc_txt = f" / Vínc: {r['ctrc_vinculado']}" if r["ctrc_vinculado"] else ""
                st.markdown(f"**CTRC {r['ctrc'] or '-'}{vinc_txt} | {r['transportadora']} - {r['filial']} | {r['cliente']}**")
                detalhes = (
                    f"📅 {fmt_data_br(r['data_frete'])} • 🚛 {r['motorista']} • "
                    f"Frete: {fmt_moeda(r['vlr_frete'])} | ICMS: {fmt_moeda(r['icms'])} | "
                    f"Desp.: {fmt_moeda(r['despesas_extras'])} | Adto: {fmt_moeda(r['vlr_adto'])} | Saldo: {fmt_moeda(r['vlr_saldo'])}"
                )
                if pode_ver_lucro:
                    detalhes += f" | Sobra: {fmt_moeda(r['sobra_prevista'])} ({fmt_pct(r['margem_prevista_pct'])})"
                st.caption(detalhes)
                if r["observacao"]:
                    st.caption(f"📝 {r['observacao']}")
            with c2:
                if r["status"] == "QUITADO":
                    if st.button("✅ Aprovar e Travar", key=f"conf_{fid}", type="primary", use_container_width=True):
                        atualizar_frete(fid, {
                            "status": "CONFERIDO",
                            "data_conferencia": datetime.now().isoformat(),
                            "conferido_por": user["nome"]
                        })
                        st.rerun()
                else:
                    st.caption(f"Conferido por: {r['conferido_por'] or '-'}")
                    if st.button("🔓 Reabrir", key=f"reabrir_{fid}", use_container_width=True):
                        atualizar_frete(fid, {
                            "status": "QUITADO",
                            "data_conferencia": None,
                            "conferido_por": None
                        })
                        registrar_log(user["nome"], "REABRIR_CONFERENCIA", fid, f"CTRC {r['ctrc']} reaberto")
                        st.rerun()

# ==========================================
# 5. IMPORTADOR CORRIGIDO v4.0 (ADMIN)
# ==========================================
elif pagina == "📥 Importar Planilha (.xlsm)":
    st.title("📥 Importar Planilhas (.xlsm / .xlsx — v4.0)")
    st.caption("Lê tanto as planilhas mensais antigas quanto a nova Planilha Base v4.0, extraindo Despesas Extras (Col. M), vínculos (`1508/1507`) e comentários.")

    c1, c2, c3 = st.columns([1, 1, 1.5])
    transp_imp = c1.selectbox("Transportadora do arquivo", ["PAGNO", "VIDELOG"])
    filial_imp = c2.selectbox("Filial do arquivo", ["SC", "PR", "SP", "MG", "GO", "RS"])
    ignorar_dup = c3.checkbox("Ignorar fretes já cadastrados (evitar duplicidade)", value=True)

    arquivo = st.file_uploader("Selecione a planilha", type=["xlsm", "xlsx"])
    if arquivo and st.button("🚀 Importar Dados", type="primary"):
        wb = openpyxl.load_workbook(arquivo, data_only=True)
        registros = []

        chaves_existentes = set()
        if ignorar_dup:
            df_ex = carregar_fretes()
            if not df_ex.empty:
                for _, er in df_ex.iterrows():
                    chaves_existentes.add((
                        str(er["transportadora"]).upper(),
                        str(er["filial"]).upper(),
                        str(er["data_frete"]),
                        str(er["ctrc"] or "").strip()
                    ))

        pulados = 0
        for aba in wb.sheetnames:
            if aba.strip().upper() in ("RESUMO", "INSTRUCOES", "INSTRUÇÕES"):
                continue
            ws = wb[aba]
            for r in range(5, ws.max_row + 1):
                dt = parse_date_str(ws.cell(r, 1).value)
                cliente_val = str(ws.cell(r, 2).value).strip() if ws.cell(r, 2).value is not None else ""
                motorista_val = str(ws.cell(r, 5).value).strip() if ws.cell(r, 5).value is not None else ""
                if not dt or cliente_val in ("", "-") or motorista_val in ("", "-"):
                    continue

                ctrc, ctrc_vinc_auto = split_ctrc(ws.cell(r, 7).value)
                if ignorar_dup and ctrc and (transp_imp, filial_imp, dt, ctrc) in chaves_existentes:
                    pulados += 1
                    continue

                frete = parse_float(ws.cell(r, 9).value)
                icms = parse_float(ws.cell(r, 10).value)
                icms_ant = parse_float(ws.cell(r, 11).value)
                # Coluna L (12) = Sobra calculada — ignorada (calculada no app)
                desp_extras = parse_float(ws.cell(r, 13).value)  # Coluna M (CORRIGIDO!)
                adto = parse_float(ws.cell(r, 14).value)
                saldo = parse_float(ws.cell(r, 15).value)
                dt_pgto_1 = parse_date_str(ws.cell(r, 16).value)
                dt_pgto_2 = parse_date_str(ws.cell(r, 17).value)

                # Colunas opcionais da Planilha Base v4.0 (R..W = 18..23)
                tipo_cte = normalizar_tipo_cte(ws.cell(r, 18).value) if ws.max_column >= 18 else "NORMAL"
                ctrc_vinc_col = str(ws.cell(r, 19).value).strip() if ws.max_column >= 19 and ws.cell(r, 19).value is not None else ""
                ctrc_vinc = ctrc_vinc_col if ctrc_vinc_col else ctrc_vinc_auto
                vlr_rec = parse_float_opt(ws.cell(r, 20).value) if ws.max_column >= 20 else None
                dt_rec = parse_date_str(ws.cell(r, 21).value) if ws.max_column >= 21 else None
                dt_venc = parse_date_str(ws.cell(r, 22).value) if ws.max_column >= 22 else None
                obs_col = str(ws.cell(r, 23).value).strip() if ws.max_column >= 23 and ws.cell(r, 23).value is not None else ""

                obs_parts = [obs_col] if obs_col else []
                for col_idx, lbl in [(7, "CTRC"), (9, "Frete"), (10, "ICMS"), (11, "ICMS Ant."), (12, ""), (13, "Desp."), (14, "Adto"), (15, "Saldo")]:
                    cmt = ws.cell(r, col_idx).comment
                    if cmt and cmt.text:
                        cleaned = clean_comment(cmt.text)
                        if cleaned:
                            obs_parts.append(f"{lbl + ': ' if lbl else ''}{cleaned}")
                obs = " | ".join(obs_parts)[:400]

                if dt_pgto_2 or (adto == 0 and dt_pgto_1):
                    status_imp = "QUITADO"
                    dt_adto = dt_pgto_1 if adto > 0 else None
                    dt_saldo = dt_pgto_2 if dt_pgto_2 else dt_pgto_1
                elif dt_pgto_1:
                    status_imp = "ADTO_PAGO"
                    dt_adto = dt_pgto_1
                    dt_saldo = None
                else:
                    status_imp = "PENDENTE"
                    dt_adto = None
                    dt_saldo = None

                registros.append({
                    "transportadora": transp_imp,
                    "filial": filial_imp,
                    "data_frete": dt,
                    "data_vencimento": dt_venc,
                    "tipo_cte": tipo_cte,
                    "cliente": cliente_val.upper(),
                    "coleta": str(ws.cell(r, 3).value).strip().upper() if ws.cell(r, 3).value is not None else "",
                    "entrega": str(ws.cell(r, 4).value).strip().upper() if ws.cell(r, 4).value is not None else "",
                    "motorista": motorista_val.upper(),
                    "placa": str(ws.cell(r, 6).value).strip().upper() if ws.cell(r, 6).value is not None else "",
                    "ctrc": ctrc,
                    "ctrc_vinculado": ctrc_vinc,
                    "vlr_frete": frete,
                    "icms": icms,
                    "icms_antecipado": icms_ant,
                    "despesas_extras": desp_extras,
                    "vlr_adto": adto,
                    "vlr_saldo": saldo,
                    "vlr_recebido": vlr_rec,
                    "data_recebimento": dt_rec,
                    "observacao": obs or None,
                    "status": status_imp,
                    "data_pgto_adto": dt_adto,
                    "data_pgto_saldo": dt_saldo,
                    "criado_por": f"Importação ({aba.strip()})"
                })

                if ctrc:
                    chaves_existentes.add((transp_imp, filial_imp, dt, ctrc))

        if registros:
            for i in range(0, len(registros), 200):
                supabase.table("fretes").insert(registros[i:i+200]).execute()
            registrar_log(user["nome"], "IMPORTAR_PLANILHA", None, f"{len(registros)} novos | {pulados} duplicados ignorados ({transp_imp}-{filial_imp})")
            st.success(f"✅ **{len(registros)}** fretes importados com sucesso! ({pulados} duplicado(s) ignorado(s)).")
        elif pulados > 0:
            st.info(f"Todos os **{pulados}** fretes desta planilha já estavam cadastrados.")
        else:
            st.warning("Nenhum registro válido encontrado na planilha.")

# ==========================================
# 6. USUÁRIOS E AUDITORIA (ADMIN)
# ==========================================
elif pagina == "👥 Usuários e Auditoria":
    st.title("👥 Gestão de Usuários e Auditoria")
    aba_u, aba_log = st.tabs(["👤 Usuários", "📜 Histórico de Auditoria"])

    with aba_u:
        with st.expander("➕ Cadastrar Novo Usuário", expanded=False):
            with st.form("form_novo_user", clear_on_submit=True):
                u1, u2, u3, u4 = st.columns(4)
                n_user = u1.text_input("Login (sem espaços)").strip().lower()
                n_nome = u2.text_input("Nome Completo").strip()
                n_perfil = u3.selectbox("Perfil", ["operacional", "financeiro", "conferencia", "admin"])
                n_senha = u4.text_input("Senha Inicial", type="password")
                if st.form_submit_button("Criar Usuário", type="primary"):
                    if not n_user or not n_nome or len(n_senha) < 4:
                        st.error("Preencha todos os campos (senha mínimo 4 caracteres).")
                    else:
                        try:
                            supabase.table("usuarios").insert({
                                "username": n_user,
                                "nome": n_nome,
                                "perfil": n_perfil,
                                "senha_hash": hash_senha(n_senha),
                                "ativo": True
                            }).execute()
                            registrar_log(user["nome"], "CRIAR_USUARIO", None, f"Criou {n_user} ({n_perfil})")
                            st.success(f"Usuário {n_user} criado!")
                            st.rerun()
                        except Exception as e:
                            st.error(f"Erro ao criar usuário (login pode já existir): {e}")

        resp_u = supabase.table("usuarios").select("id, username, nome, perfil, ativo").order("id").execute()
        if resp_u.data:
            for u in resp_u.data:
                with st.container(border=True):
                    c1, c2, c3 = st.columns([2.5, 1, 1])
                    status_u = "🟢 Ativo" if u["ativo"] else "🔴 Inativo"
                    c1.markdown(f"**{u['nome']}** (`{u['username']}`) — Perfil: **{u['perfil'].upper()}** | {status_u}")
                    if u["username"] != user["username"]:
                        novo_ativo = not u["ativo"]
                        label_btn = "Desativar" if u["ativo"] else "Reativar"
                        if c2.button(label_btn, key=f"tog_u_{u['id']}", use_container_width=True):
                            supabase.table("usuarios").update({"ativo": novo_ativo}).eq("id", u["id"]).execute()
                            registrar_log(user["nome"], "STATUS_USUARIO", None, f"{u['username']} -> ativo={novo_ativo}")
                            st.rerun()
                    if c3.button("🔑 Resetar (123456)", key=f"rst_u_{u['id']}", use_container_width=True):
                        supabase.table("usuarios").update({"senha_hash": hash_senha("123456")}).eq("id", u["id"]).execute()
                        registrar_log(user["nome"], "RESET_SENHA", None, f"Resetou senha de {u['username']}")
                        st.success(f"Senha de {u['username']} resetada para 123456.")

    with aba_log:
        st.caption("Registro automático de edições, exclusões, estornos de baixa e ações administrativas.")
        resp_l = supabase.table("historico_acoes").select("*").order("data_hora", desc=True).limit(200).execute()
        if resp_l.data:
            df_l = pd.DataFrame(resp_l.data)
            df_l["data_hora"] = pd.to_datetime(df_l["data_hora"]).dt.strftime("%d/%m/%Y %H:%M")
            st.dataframe(df_l[["data_hora", "usuario", "acao", "frete_id", "detalhes"]], use_container_width=True, hide_index=True)
        else:
            st.info("Nenhuma ação registrada ainda.")
