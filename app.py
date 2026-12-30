import hashlib
import io
from datetime import date, datetime
import openpyxl
import pandas as pd
import plotly.express as px
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
import streamlit as st
from supabase import create_client, Client

# ==========================================
# CONFIGURAÇÃO DA PÁGINA E IDENTIDADE PAGNO
# ==========================================
LOGO_URL = "https://lh3.googleusercontent.com/gps-cs-s/ALf8eb47eAhGlUnJ0yS4EjaXMJZORDPNKVK6WVLJL46wzVvdGj2JR-uIJci-srAYKGtb0H4W7MjFUkzBtLfAWuIGigNLSmFiTywoKtMmBvEKVuByapXYlLSMP0p0nH_UU62-b0-9RF2azQ=s680-w680-h510-rw"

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
        margin-right: 6px;
    }
    .badge-ok { background-color: #DCFCE7; color: #166534; border: 1px solid #86EFAC; }
    .badge-warn { background-color: #FEF9C3; color: #854D0E; border: 1px solid #FDE047; }
    .badge-danger { background-color: #FEE2E2; color: #991B1B; border: 1px solid #FCA5A5; }
    .badge-info { background-color: #DBEAFE; color: #1E40AF; border: 1px solid #93C5FD; }
    .badge-neutral { background-color: #F1F5F9; color: #334155; border: 1px solid #CBD5E1; }
    .card-title { font-size: 16px; font-weight: 700; color: #0F172A; margin-bottom: 4px; }
    .card-sub { font-size: 13px; color: #475569; margin-bottom: 10px; }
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
    return f"R$ {valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

def fmt_data_br(val) -> str:
    if pd.isna(val) or not val:
        return "-"
    if isinstance(val, str):
        try:
            return datetime.strptime(val[:10], "%Y-%m-%d").strftime("%d/%m/%Y")
        except ValueError:
            return val
    return val.strftime("%d/%m/%Y")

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

# ==========================================
# FUNÇÕES DE DADOS E RELATÓRIOS
# ==========================================
def carregar_fretes() -> pd.DataFrame:
    resp = supabase.table("fretes").select("*").order("data_frete", desc=True).limit(5000).execute()
    if not resp.data:
        return pd.DataFrame()
    df = pd.DataFrame(resp.data)
    df["data_frete"] = pd.to_datetime(df["data_frete"]).dt.date
    for col in ["vlr_frete", "icms", "icms_antecipado", "agenciamento", "vlr_adto", "vlr_saldo"]:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0)
    for col in ["data_pgto_adto", "data_pgto_saldo", "data_recebimento", "data_vencimento", "pago_adto_por", "pago_saldo_por", "recebido_por"]:
        if col not in df.columns:
            df[col] = None
    return df

def gerar_excel(df: pd.DataFrame) -> bytes:
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Relatorio_Fretes")
    return buffer.getvalue()

def gerar_pdf(df: pd.DataFrame, titulo_filtro: str) -> bytes:
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=landscape(A4), leftMargin=24, rightMargin=24, topMargin=24, bottomMargin=24)
    styles = getSampleStyleSheet()
    elementos = []

    elementos.append(Paragraph("<b>PAGNO TRANSPORTES & VIDELOG LOGÍSTICA</b>", styles["Title"]))
    elementos.append(Paragraph(f"Extrato Financeiro de Fretes — {titulo_filtro} | Emitido em {datetime.now().strftime('%d/%m/%Y %H:%M')}", styles["Normal"]))
    elementos.append(Spacer(1, 12))

    cabecalho = ["Data", "Transp/Fil", "Cliente", "CTRC", "Motorista", "Frete", "Adto", "Saldo", "Status", "Receb."]
    dados = [cabecalho]
    for _, r in df.head(300).iterrows():
        rec_txt = fmt_data_br(r["data_recebimento"]) if pd.notna(r["data_recebimento"]) and r["data_recebimento"] else "A Receber"
        dados.append([
            fmt_data_br(r["data_frete"]),
            f"{r['transportadora'][:3]}-{r['filial']}",
            str(r["cliente"])[:18],
            str(r["ctrc"] or "-")[:10],
            str(r["motorista"])[:22],
            fmt_moeda(r["vlr_frete"]),
            fmt_moeda(r["vlr_adto"]),
            fmt_moeda(r["vlr_saldo"]),
            str(r["status"]),
            rec_txt,
        ])

    dados.append([
        "TOTAL", f"{len(df)} fretes", "", "", "",
        fmt_moeda(df["vlr_frete"].sum()),
        fmt_moeda(df["vlr_adto"].sum()),
        fmt_moeda(df["vlr_saldo"].sum()),
        "", ""
    ])

    tabela = Table(dados, repeatRows=1)
    tabela.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#C8102E")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 8),
        ("ALIGN", (5, 1), (7, -1), "RIGHT"),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E1")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, colors.HexColor("#F8FAFC")]),
        ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#F1F5F9")),
        ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
    ]))
    elementos.append(tabela)
    doc.build(elementos)
    return buffer.getvalue()

def parse_float(val) -> float:
    if val is None or val == "-" or val == "":
        return 0.0
    try:
        return round(float(val), 2)
    except (ValueError, TypeError):
        return 0.0

def parse_date_str(val):
    if isinstance(val, (datetime, date)):
        return val.strftime("%Y-%m-%d")
    return None

def atualizar_frete(frete_id: int, dados: dict):
    supabase.table("fretes").update(dados).eq("id", int(frete_id)).execute()

def excluir_frete(frete_id: int):
    supabase.table("fretes").delete().eq("id", int(frete_id)).execute()

def esta_vencido(r) -> bool:
    if pd.notna(r["data_recebimento"]) and r["data_recebimento"]:
        return False
    if pd.isna(r["data_vencimento"]) or not r["data_vencimento"]:
        return False
    try:
        dt_v = datetime.strptime(str(r["data_vencimento"])[:10], "%Y-%m-%d").date()
        return dt_v < date.today()
    except ValueError:
        return False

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
        dt_venc_val = None
        if pd.notna(r["data_vencimento"]) and r["data_vencimento"]:
            try:
                dt_venc_val = datetime.strptime(str(r["data_vencimento"])[:10], "%Y-%m-%d").date()
            except ValueError:
                dt_venc_val = None

        with st.form(f"form_edit_{prefixo}_{fid}"):
            e1, e2, e3, e4, e5 = st.columns(5)
            ed_transp = e1.selectbox("Transportadora", transp_opcoes, index=idx_transp)
            ed_filial = e2.selectbox("Filial", filial_opcoes, index=idx_filial)
            ed_data = e3.date_input("Data", value=r["data_frete"])
            ed_venc = e4.date_input("Venc. Cliente (opcional)", value=dt_venc_val)
            ed_ctrc = e5.text_input("CTRC / CT-e", value=str(r["ctrc"] or ""))

            e6, e7, e8 = st.columns(3)
            ed_cliente = e6.text_input("Cliente", value=str(r["cliente"] or ""))
            ed_coleta = e7.text_input("Coleta", value=str(r["coleta"] or ""))
            ed_entrega = e8.text_input("Entrega", value=str(r["entrega"] or ""))

            e9, e10 = st.columns([2, 1])
            ed_motorista = e9.text_input("Motorista", value=str(r["motorista"] or ""))
            ed_placa = e10.text_input("Placa", value=str(r["placa"] or ""))

            v1, v2, v3, v4, v5, v6 = st.columns(6)
            ed_frete = v1.number_input("Vlr. Frete", value=float(r["vlr_frete"]), min_value=0.0, step=10.0, format="%.2f")
            ed_icms = v2.number_input("ICMS", value=float(r["icms"]), min_value=0.0, step=10.0, format="%.2f")
            ed_icms_ant = v3.number_input("ICMS Antec.", value=float(r["icms_antecipado"]), min_value=0.0, step=10.0, format="%.2f")
            ed_agenc = v4.number_input("Agenc.", value=float(r["agenciamento"]), min_value=0.0, step=10.0, format="%.2f")
            ed_adto = v5.number_input("Adto", value=float(r["vlr_adto"]), min_value=0.0, step=10.0, format="%.2f")
            ed_saldo = v6.number_input("Saldo", value=float(r["vlr_saldo"]), min_value=0.0, step=10.0, format="%.2f")

            if st.form_submit_button("💾 Salvar Alterações", type="primary", use_container_width=True):
                if not ed_cliente.strip() or not ed_motorista.strip():
                    st.error("Cliente e Motorista são obrigatórios.")
                else:
                    atualizar_frete(fid, {
                        "transportadora": ed_transp,
                        "filial": ed_filial,
                        "data_frete": ed_data.strftime("%Y-%m-%d"),
                        "data_vencimento": ed_venc.strftime("%Y-%m-%d") if ed_venc else None,
                        "ctrc": ed_ctrc.strip(),
                        "cliente": ed_cliente.strip().upper(),
                        "coleta": ed_coleta.strip().upper(),
                        "entrega": ed_entrega.strip().upper(),
                        "motorista": ed_motorista.strip().upper(),
                        "placa": ed_placa.strip().upper(),
                        "vlr_frete": ed_frete,
                        "icms": ed_icms,
                        "icms_antecipado": ed_icms_ant,
                        "agenciamento": ed_agenc,
                        "vlr_adto": ed_adto,
                        "vlr_saldo": ed_saldo,
                    })
                    registrar_log(
                        user["nome"], "EDITAR_FRETE", fid,
                        f"CTRC {ed_ctrc.strip()} | Frete: {fmt_moeda(r['vlr_frete'])} -> {fmt_moeda(ed_frete)}"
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
# 1. PAINEL EXECUTIVO E RELATÓRIOS
# ==========================================
if pagina == "📊 Painel e Relatórios":
    st.title("📊 Painel Financeiro de Fretes")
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
        f_busca = c5.text_input("Motorista / Placa / CTRC / Cliente")

        d1, d2 = st.columns(2)
        dt_ini = d1.date_input("Data Inicial", value=df["data_frete"].min())
        dt_fim = d2.date_input("Data Final", value=df["data_frete"].max())

    df_f = df[(df["data_frete"] >= dt_ini) & (df["data_frete"] <= dt_fim)].copy()
    if f_transp:
        df_f = df_f[df_f["transportadora"].isin(f_transp)]
    if f_filial:
        df_f = df_f[df_f["filial"].isin(f_filial)]
    if f_status:
        df_f = df_f[df_f["status"].isin(f_status)]
    if f_receb == "Recebidos":
        df_f = df_f[df_f["data_recebimento"].notna()]
    elif f_receb == "A Receber":
        df_f = df_f[df_f["data_recebimento"].isna()]
    elif f_receb == "🔴 Vencidos":
        df_f = df_f[df_f.apply(esta_vencido, axis=1)]
    if f_busca:
        termo = f_busca.strip().upper()
        df_f = df_f[
            df_f["motorista"].str.upper().str.contains(termo, na=False)
            | df_f["placa"].str.upper().str.contains(termo, na=False)
            | df_f["ctrc"].astype(str).str.upper().str.contains(termo, na=False)
            | df_f["cliente"].str.upper().str.contains(termo, na=False)
        ]

    qtd_vencidos = int(df_f.apply(esta_vencido, axis=1).sum()) if not df_f.empty else 0
    if qtd_vencidos > 0:
        st.error(f"⚠️ Atenção: existem **{qtd_vencidos} frete(s) vencido(s)** aguardando recebimento do cliente no período filtrado.")

    total_recebido = df_f[df_f["data_recebimento"].notna()]["vlr_frete"].sum()
    total_a_receber = df_f[df_f["data_recebimento"].isna()]["vlr_frete"].sum()

    k1, k2, k3, k4, k5, k6 = st.columns(6)
    k1.metric("Qtd. Fretes", len(df_f))
    k2.metric("Frete Bruto", fmt_moeda(df_f["vlr_frete"].sum()))
    k3.metric("🟢 Recebido", fmt_moeda(total_recebido))
    k4.metric("🟡 A Receber", fmt_moeda(total_a_receber))
    k5.metric("Adiantamentos", fmt_moeda(df_f["vlr_adto"].sum()))
    k6.metric("Saldo Motorista", fmt_moeda(df_f["vlr_saldo"].sum()))

    # Gráficos Executivos
    if not df_f.empty:
        g1, g2 = st.columns(2)
        with g1:
            df_mes = df_f.copy()
            df_mes["mes"] = pd.to_datetime(df_mes["data_frete"]).dt.strftime("%Y-%m")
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

    st.divider()

    df_view = df_f.copy()
    df_view["Recebimento"] = df_view.apply(
        lambda r: f"🟢 {fmt_data_br(r['data_recebimento'])}" if pd.notna(r["data_recebimento"]) and r["data_recebimento"]
        else ("🔴 Vencido" if esta_vencido(r) else "🟡 A Receber"),
        axis=1
    )
    df_view["Adto"] = df_view.apply(
        lambda r: "➖ Sem Adto" if r["vlr_adto"] == 0 else (f"🟢 {fmt_data_br(r['data_pgto_adto'])}" if pd.notna(r["data_pgto_adto"]) and r["data_pgto_adto"] else "🟡 Pendente"),
        axis=1
    )
    df_view["Saldo"] = df_view["data_pgto_saldo"].apply(
        lambda x: f"🟢 {fmt_data_br(x)}" if pd.notna(x) and x else "🟡 Pendente"
    )

    colunas_tabela = [
        "data_frete", "transportadora", "filial", "cliente", "ctrc", "motorista",
        "vlr_frete", "vlr_adto", "vlr_saldo", "Adto", "Saldo", "Recebimento", "status"
    ]
    st.dataframe(
        df_view[colunas_tabela],
        use_container_width=True,
        hide_index=True,
        column_config={
            "data_frete": st.column_config.DateColumn("Data", format="DD/MM/YYYY"),
            "vlr_frete": st.column_config.NumberColumn("Vlr. Frete", format="R$ %.2f"),
            "vlr_adto": st.column_config.NumberColumn("Vlr. Adto", format="R$ %.2f"),
            "vlr_saldo": st.column_config.NumberColumn("Vlr. Saldo", format="R$ %.2f"),
            "status": "Status Geral"
        }
    )

    b_exp1, b_exp2 = st.columns(2)
    b_exp1.download_button(
        label="⬇️ Exportar Relatório Filtrado (Excel)",
        data=gerar_excel(df_f),
        file_name=f"relatorio_fretes_{date.today().strftime('%Y%m%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )
    titulo_pdf = f"{dt_ini.strftime('%d/%m/%Y')} a {dt_fim.strftime('%d/%m/%Y')}"
    b_exp2.download_button(
        label="📄 Exportar Extrato Pronto (PDF)",
        data=gerar_pdf(df_f, titulo_pdf),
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
            data_venc = c4.date_input("Venc. Cliente (opcional)", value=None)
            ctrc = c5.text_input("CTRC / CT-e").strip()

            c6, c7, c8 = st.columns(3)
            cliente = c6.text_input("Empresa / Cliente").strip().upper()
            coleta = c7.text_input("Cidade de Coleta").strip().upper()
            entrega = c8.text_input("Cidade de Entrega").strip().upper()

            c9, c10 = st.columns([2, 1])
            motorista = c9.text_input("Motorista").strip().upper()
            placa = c10.text_input("Placa").strip().upper()

            st.markdown("#### Valores Financeiros")
            v1, v2, v3, v4, v5 = st.columns(5)
            vlr_frete = v1.number_input("Vlr. Frete (R$)", min_value=0.0, step=10.0, format="%.2f")
            icms = v2.number_input("ICMS (R$)", min_value=0.0, step=10.0, format="%.2f")
            icms_ant = v3.number_input("ICMS Antecipado (R$)", min_value=0.0, step=10.0, format="%.2f")
            agenciamento = v4.number_input("Agenciamento (R$)", min_value=0.0, step=10.0, format="%.2f")
            vlr_adto = v5.number_input("Adiantamento (R$)", min_value=0.0, step=10.0, format="%.2f")

            saldo_calc = round(vlr_frete - icms - agenciamento - vlr_adto, 2)
            vlr_saldo = st.number_input(
                "Saldo a Pagar (R$) — ajustável",
                value=max(saldo_calc, 0.0),
                step=10.0,
                format="%.2f"
            )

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
                        "cliente": cliente,
                        "coleta": coleta,
                        "entrega": entrega,
                        "motorista": motorista,
                        "placa": placa,
                        "ctrc": ctrc,
                        "vlr_frete": vlr_frete,
                        "icms": icms,
                        "icms_antecipado": icms_ant,
                        "agenciamento": agenciamento,
                        "vlr_adto": vlr_adto,
                        "vlr_saldo": vlr_saldo,
                        "status": "PENDENTE",
                        "criado_por": user["nome"],
                    }
                    supabase.table("fretes").insert(novo).execute()
                    st.success(f"Frete CTRC {ctrc} lançado com sucesso!")

    with aba_corrigir:
        st.caption("Apenas fretes ainda PENDENTES (sem baixas) podem ser corrigidos ou excluídos aqui.")
        df = carregar_fretes()
        pendentes = df[df["status"] == "PENDENTE"] if not df.empty else pd.DataFrame()
        busca_op = st.text_input("Buscar CTRC, Motorista ou Cliente", key="busca_op")
        if busca_op and not pendentes.empty:
            t = busca_op.strip().upper()
            pendentes = pendentes[
                pendentes["motorista"].str.upper().str.contains(t, na=False)
                | pendentes["ctrc"].astype(str).str.upper().str.contains(t, na=False)
                | pendentes["cliente"].str.upper().str.contains(t, na=False)
            ]
        if pendentes.empty:
            st.info("Nenhum frete pendente encontrado.")
        else:
            for _, r in pendentes.head(20).iterrows():
                with st.container(border=True):
                    st.markdown(f"**CTRC {r['ctrc'] or '-'} | {r['transportadora']} - {r['filial']} | {r['cliente']}**")
                    st.caption(f"📅 {fmt_data_br(r['data_frete'])} • 🚛 {r['motorista']} ({r['placa'] or '-'}) • Frete: {fmt_moeda(r['vlr_frete'])}")
                    render_editar_excluir(r, prefixo="op")

# ==========================================
# 3. BAIXAS E RECEBIMENTOS (VISUAL EM CARDS)
# ==========================================
elif pagina == "💰 Baixas e Recebimentos":
    st.title("💰 Central de Baixas e Recebimentos")
    st.caption("Dê baixa ou estorne pagamentos de Adiantamento, Saldo e Valores a Receber em 1 clique.")

    df = carregar_fretes()
    if df.empty:
        st.info("Nenhum frete cadastrado.")
        st.stop()

    f1, f2, f3, f4 = st.columns([1.3, 1.1, 1.6, 1.2])
    filtro_visao = f1.selectbox(
        "Mostrar:",
        ["Com Pendências (Pagar ou Receber)", "Todos os Fretes", "Só Adto Pendente", "Só Saldo Pendente", "Só A Receber", "🔴 Vencidos"]
    )
    f_filial_b = f2.multiselect("Filial", sorted(df["filial"].dropna().unique()))
    busca_b = f3.text_input("Buscar CTRC, Motorista ou Cliente", placeholder="Ex: 1482 ou DOUGLAS")
    data_padrao = f4.date_input("📅 Data para novas baixas", value=date.today())

    df_b = df.copy()
    if f_filial_b:
        df_b = df_b[df_b["filial"].isin(f_filial_b)]
    if busca_b:
        t = busca_b.strip().upper()
        df_b = df_b[
            df_b["motorista"].str.upper().str.contains(t, na=False)
            | df_b["ctrc"].astype(str).str.upper().str.contains(t, na=False)
            | df_b["cliente"].str.upper().str.contains(t, na=False)
        ]

    if filtro_visao == "Com Pendências (Pagar ou Receber)":
        df_b = df_b[
            (df_b["data_pgto_saldo"].isna())
            | ((df_b["vlr_adto"] > 0) & (df_b["data_pgto_adto"].isna()))
            | (df_b["data_recebimento"].isna())
        ]
    elif filtro_visao == "Só Adto Pendente":
        df_b = df_b[(df_b["vlr_adto"] > 0) & (df_b["data_pgto_adto"].isna())]
    elif filtro_visao == "Só Saldo Pendente":
        df_b = df_b[df_b["data_pgto_saldo"].isna()]
    elif filtro_visao == "Só A Receber":
        df_b = df_b[df_b["data_recebimento"].isna()]
    elif filtro_visao == "🔴 Vencidos":
        df_b = df_b[df_b.apply(esta_vencido, axis=1)]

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
        venc_txt = f" &nbsp;•&nbsp; ⏰ Venc: {fmt_data_br(r['data_vencimento'])}" if pd.notna(r["data_vencimento"]) and r["data_vencimento"] else ""

        with st.container(border=True):
            st.markdown(
                f"""
                <div class="card-title">
                    CTRC {r['ctrc'] or '-'} &nbsp;|&nbsp; {r['transportadora']} - {r['filial']} &nbsp;|&nbsp; {r['cliente']}
                    &nbsp;&nbsp;{badge_status}{badge_rec}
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
                        registrar_log(user["nome"], "ESTORNO_ADTO", fid, f"CTRC {r['ctrc']} | Estornou adiantamento de {fmt_moeda(r['vlr_adto'])}")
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
                    st.caption(f"✅ Recebido em {fmt_data_br(r['data_recebimento'])} ({r['recebido_por'] or '-'})")
                    if st.button("↩️ Retirar Recebimento", key=f"undo_rec_{fid}", disabled=travado, use_container_width=True):
                        atualizar_frete(fid, {"data_recebimento": None, "recebido_por": None})
                        registrar_log(user["nome"], "ESTORNO_RECEBIMENTO", fid, f"CTRC {r['ctrc']} | Estornou recebimento de {fmt_moeda(r['vlr_frete'])}")
                        st.rerun()
                else:
                    st.caption("🔴 Vencido!" if vencido else "⏳ Aguardando cliente pagar")
                    if st.button("✔️ Marcar Recebido", key=f"pay_rec_{fid}", type="primary", disabled=travado, use_container_width=True):
                        dt_str = data_padrao.strftime("%Y-%m-%d")
                        atualizar_frete(fid, {"data_recebimento": dt_str, "recebido_por": user["nome"]})
                        st.rerun()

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
        lista = df[df["status"] == "QUITADO"] if not df.empty else pd.DataFrame()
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
                st.markdown(f"**CTRC {r['ctrc'] or '-'} | {r['transportadora']} - {r['filial']} | {r['cliente']}**")
                st.caption(
                    f"📅 {fmt_data_br(r['data_frete'])} • 🚛 {r['motorista']} • "
                    f"Frete: {fmt_moeda(r['vlr_frete'])} | ICMS: {fmt_moeda(r['icms'])} | "
                    f"Adto: {fmt_moeda(r['vlr_adto'])} | Saldo: {fmt_moeda(r['vlr_saldo'])}"
                )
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
# 5. IMPORTADOR DE PLANILHAS .XLSM (ADMIN)
# ==========================================
elif pagina == "📥 Importar Planilha (.xlsm)":
    st.title("📥 Importar Planilhas Atuais (.xlsm / .xlsx)")
    c1, c2 = st.columns(2)
    transp_imp = c1.selectbox("Transportadora do arquivo", ["PAGNO", "VIDELOG"])
    filial_imp = c2.selectbox("Filial do arquivo", ["SC", "PR", "SP", "MG", "GO", "RS"])

    arquivo = st.file_uploader("Selecione a planilha", type=["xlsm", "xlsx"])
    if arquivo and st.button("🚀 Importar Dados", type="primary"):
        wb = openpyxl.load_workbook(arquivo, data_only=True, read_only=True)
        registros = []

        for aba in wb.sheetnames:
            ws = wb[aba]
            for idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
                if idx < 5 or not row or not row[0]:
                    continue
                dt = parse_date_str(row[0])
                cliente_val = str(row[1]).strip() if len(row) > 1 and row[1] else ""
                motorista_val = str(row[4]).strip() if len(row) > 4 and row[4] else ""
                if not dt or cliente_val in ("", "-") or motorista_val in ("", "-"):
                    continue

                dt_pgto_1 = parse_date_str(row[15]) if len(row) > 15 else None
                dt_pgto_2 = parse_date_str(row[16]) if len(row) > 16 else None
                adto = parse_float(row[13]) if len(row) > 13 else 0.0
                saldo = parse_float(row[14]) if len(row) > 14 else 0.0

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
                    "cliente": cliente_val.upper(),
                    "coleta": str(row[2]).strip().upper() if len(row) > 2 and row[2] else "",
                    "entrega": str(row[3]).strip().upper() if len(row) > 3 and row[3] else "",
                    "motorista": motorista_val.upper(),
                    "placa": str(row[5]).strip().upper() if len(row) > 5 and row[5] else "",
                    "ctrc": str(row[6]).strip() if len(row) > 6 and row[6] else "",
                    "vlr_frete": parse_float(row[8]) if len(row) > 8 else 0.0,
                    "icms": parse_float(row[9]) if len(row) > 9 else 0.0,
                    "icms_antecipado": parse_float(row[10]) if len(row) > 10 else 0.0,
                    "agenciamento": parse_float(row[11]) if len(row) > 11 else 0.0,
                    "vlr_adto": adto,
                    "vlr_saldo": saldo,
                    "status": status_imp,
                    "data_pgto_adto": dt_adto,
                    "data_pgto_saldo": dt_saldo,
                    "criado_por": f"Importação ({aba})"
                })

        if registros:
            for i in range(0, len(registros), 200):
                supabase.table("fretes").insert(registros[i:i+200]).execute()
            registrar_log(user["nome"], "IMPORTAR_PLANILHA", None, f"{len(registros)} fretes ({transp_imp}-{filial_imp})")
            st.success(f"{len(registros)} fretes importados com sucesso!")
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
