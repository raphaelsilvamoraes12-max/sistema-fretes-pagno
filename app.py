import hashlib
import io
from datetime import date, datetime
import openpyxl
import pandas as pd
import streamlit as st
from supabase import create_client, Client

# ==========================================
# CONFIGURAÇÃO DA PÁGINA E CONEXÃO
# ==========================================
st.set_page_config(
    page_title="Gestão de Fretes - Pagno & Videlog",
    page_icon="🚛",
    layout="wide"
)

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

# ==========================================
# AUTENTICAÇÃO
# ==========================================
if "usuario" not in st.session_state:
    st.session_state.usuario = None

def tela_login():
    st.title("🚛 Sistema de Gestão de Fretes")
    st.caption("Pagno Transportes & Videlog Logística")

    col1, col2, col3 = st.columns([1, 1.2, 1])
    with col2:
        with st.form("form_login"):
            st.subheader("Acesso ao Sistema")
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
# FUNÇÕES DE DADOS
# ==========================================
def carregar_fretes() -> pd.DataFrame:
    resp = supabase.table("fretes").select("*").order("data_frete", desc=True).limit(5000).execute()
    if not resp.data:
        return pd.DataFrame()
    df = pd.DataFrame(resp.data)
    df["data_frete"] = pd.to_datetime(df["data_frete"]).dt.date
    for col in ["vlr_frete", "icms", "icms_antecipado", "agenciamento", "vlr_adto", "vlr_saldo"]:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0)
    return df

def gerar_excel(df: pd.DataFrame) -> bytes:
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Relatorio_Fretes")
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

# ==========================================
# BARRA LATERAL (MENU E PERFIL)
# ==========================================
with st.sidebar:
    st.markdown(f"### 👤 {user['nome']}")
    st.caption(f"Perfil: **{perfil.upper()}**")
    if st.button("Sair", use_container_width=True):
        st.session_state.usuario = None
        st.rerun()
    st.divider()

    opcoes_menu = ["📊 Painel e Relatórios"]
    if perfil in ("admin", "operacional"):
        opcoes_menu.append("➕ Lançar Frete")
    if perfil in ("admin", "financeiro"):
        opcoes_menu.append("💰 Baixas Financeiras")
    if perfil in ("admin", "conferencia"):
        opcoes_menu.append("✅ Conferência")
    if perfil == "admin":
        opcoes_menu.append("📥 Importar Planilha (.xlsm)")

    pagina = st.radio("Navegação", opcoes_menu)

# ==========================================
# 1. PAINEL E RELATÓRIOS
# ==========================================
if pagina == "📊 Painel e Relatórios":
    st.title("📊 Painel de Fretes e Relatórios")
    df = carregar_fretes()

    if df.empty:
        st.info("Nenhum frete cadastrado ainda. Use 'Lançar Frete' ou 'Importar Planilha'.")
        st.stop()

    # Filtros
    with st.expander("🔍 Filtros", expanded=True):
        c1, c2, c3, c4, c5 = st.columns(5)
        f_transp = c1.multiselect("Transportadora", sorted(df["transportadora"].dropna().unique()))
        f_filial = c2.multiselect("Filial", sorted(df["filial"].dropna().unique()))
        f_status = c3.multiselect("Status", ["PENDENTE", "ADTO_PAGO", "QUITADO", "CONFERIDO"])
        f_cliente = c4.multiselect("Cliente", sorted(df["cliente"].dropna().unique()))
        f_motorista = c5.text_input("Buscar Motorista / Placa / CTRC")

        d1, d2 = st.columns(2)
        dt_ini = d1.date_input("Data Inicial", value=df["data_frete"].min())
        dt_fim = d2.date_input("Data Final", value=df["data_frete"].max())

    df_f = df[(df["data_frete"] >= dt_ini) & (df["data_frete"] <= dt_fim)]
    if f_transp:
        df_f = df_f[df_f["transportadora"].isin(f_transp)]
    if f_filial:
        df_f = df_f[df_f["filial"].isin(f_filial)]
    if f_status:
        df_f = df_f[df_f["status"].isin(f_status)]
    if f_cliente:
        df_f = df_f[df_f["cliente"].isin(f_cliente)]
    if f_motorista:
        termo = f_motorista.strip().upper()
        df_f = df_f[
            df_f["motorista"].str.upper().str.contains(termo, na=False)
            | df_f["placa"].str.upper().str.contains(termo, na=False)
            | df_f["ctrc"].astype(str).str.upper().str.contains(termo, na=False)
        ]

    # Cards de KPIs
    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("Qtd. Fretes", len(df_f))
    k2.metric("Frete Bruto", fmt_moeda(df_f["vlr_frete"].sum()))
    k3.metric("ICMS Total", fmt_moeda(df_f["icms"].sum()))
    k4.metric("Adiantamentos", fmt_moeda(df_f["vlr_adto"].sum()))
    k5.metric("Saldo Total", fmt_moeda(df_f["vlr_saldo"].sum()))

    st.divider()

    colunas_visiveis = [
        "id", "transportadora", "filial", "data_frete", "cliente",
        "coleta", "entrega", "motorista", "placa", "ctrc",
        "vlr_frete", "icms", "agenciamento", "vlr_adto", "vlr_saldo",
        "status", "data_pgto_adto", "data_pgto_saldo", "conferido_por"
    ]
    st.dataframe(df_f[colunas_visiveis], use_container_width=True, hide_index=True)

    st.download_button(
        label="⬇️ Exportar Relatório Filtrado (Excel)",
        data=gerar_excel(df_f[colunas_visiveis]),
        file_name=f"relatorio_fretes_{date.today().strftime('%Y%m%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary"
    )

# ==========================================
# 2. LANÇAR FRETE (OPERACIONAL / ADMIN)
# ==========================================
elif pagina == "➕ Lançar Frete":
    st.title("➕ Novo Lançamento de Frete")

    with st.form("form_novo_frete", clear_on_submit=True):
        c1, c2, c3, c4 = st.columns(4)
        transportadora = c1.selectbox("Transportadora", ["PAGNO", "VIDELOG"])
        filial = c2.selectbox("Filial", ["SC", "PR", "SP", "MG", "GO", "RS"])
        data_frete = c3.date_input("Data do Frete", value=date.today())
        ctrc = c4.text_input("CTRC / CT-e").strip()

        c5, c6, c7 = st.columns(3)
        cliente = c5.text_input("Empresa / Cliente").strip().upper()
        coleta = c6.text_input("Cidade de Coleta").strip().upper()
        entrega = c7.text_input("Cidade de Entrega").strip().upper()

        c8, c9 = st.columns([2, 1])
        motorista = c8.text_input("Motorista").strip().upper()
        placa = c9.text_input("Placa").strip().upper()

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

# ==========================================
# 3. BAIXAS FINANCEIRAS (FINANCEIRO / ADMIN)
# ==========================================
elif pagina == "💰 Baixas Financeiras":
    st.title("💰 Baixas de Adiantamento e Saldo")
    df = carregar_fretes()
    pendentes = df[df["status"].isin(["PENDENTE", "ADTO_PAGO"])] if not df.empty else pd.DataFrame()

    if pendentes.empty:
        st.success("Nenhum frete pendente de pagamento no momento.")
        st.stop()

    st.dataframe(
        pendentes[["id", "data_frete", "filial", "ctrc", "motorista", "vlr_adto", "vlr_saldo", "status"]],
        use_container_width=True,
        hide_index=True
    )

    st.subheader("Registrar Baixa")
    opcoes = {
        f"ID {r['id']} | CTRC {r['ctrc']} | {r['motorista']} | Status: {r['status']}": r["id"]
        for _, r in pendentes.iterrows()
    }
    escolhido = st.selectbox("Selecione o Frete", list(opcoes.keys()))
    frete_id = opcoes[escolhido]
    linha = pendentes[pendentes["id"] == frete_id].iloc[0]

    c1, c2 = st.columns(2)
    with c1:
        st.info(f"**Adiantamento:** {fmt_moeda(linha['vlr_adto'])} | **Saldo:** {fmt_moeda(linha['vlr_saldo'])}")
    with c2:
        data_baixa = st.date_input("Data do Pagamento", value=date.today())

    b1, b2 = st.columns(2)
    if b1.button("💸 Marcar Adiantamento Pago", use_container_width=True):
        supabase.table("fretes").update({
            "status": "ADTO_PAGO",
            "data_pgto_adto": data_baixa.strftime("%Y-%m-%d"),
            "pago_adto_por": user["nome"]
        }).eq("id", int(frete_id)).execute()
        st.success("Adiantamento baixado!")
        st.rerun()

    if b2.button("🏦 Marcar Saldo Pago (Quitar)", type="primary", use_container_width=True):
        supabase.table("fretes").update({
            "status": "QUITADO",
            "data_pgto_saldo": data_baixa.strftime("%Y-%m-%d"),
            "pago_saldo_por": user["nome"]
        }).eq("id", int(frete_id)).execute()
        st.success("Frete quitado e enviado para conferência!")
        st.rerun()

# ==========================================
# 4. CONFERÊNCIA (CONFERÊNCIA / ADMIN)
# ==========================================
elif pagina == "✅ Conferência":
    st.title("✅ Conferência e Fechamento")
    df = carregar_fretes()
    para_conferir = df[df["status"] == "QUITADO"] if not df.empty else pd.DataFrame()

    if para_conferir.empty:
        st.info("Nenhum frete quitado aguardando conferência.")
        st.stop()

    st.dataframe(
        para_conferir[[
            "id", "data_frete", "filial", "cliente", "ctrc", "motorista",
            "vlr_frete", "icms", "vlr_adto", "vlr_saldo", "data_pgto_adto", "data_pgto_saldo"
        ]],
        use_container_width=True,
        hide_index=True
    )

    opcoes = {
        f"ID {r['id']} | CTRC {r['ctrc']} | {r['motorista']} | Frete: {fmt_moeda(r['vlr_frete'])}": r["id"]
        for _, r in para_conferir.iterrows()
    }
    selecionados = st.multiselect("Selecione os fretes conferidos", list(opcoes.keys()))

    if st.button("✅ Aprovar e Travar Selecionados", type="primary"):
        if not selecionados:
            st.warning("Selecione ao menos um frete.")
        else:
            agora = datetime.now().isoformat()
            for item in selecionados:
                fid = int(opcoes[item])
                supabase.table("fretes").update({
                    "status": "CONFERIDO",
                    "data_conferencia": agora,
                    "conferido_por": user["nome"]
                }).eq("id", fid).execute()
            st.success(f"{len(selecionados)} frete(s) conferido(s) com sucesso!")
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
            # Insere em lotes de 200 linhas
            for i in range(0, len(registros), 200):
                supabase.table("fretes").insert(registros[i:i+200]).execute()
            st.success(f"{len(registros)} fretes importados com sucesso!")
        else:
            st.warning("Nenhum registro válido encontrado na planilha.")