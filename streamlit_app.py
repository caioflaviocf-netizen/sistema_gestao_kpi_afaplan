# -*- coding: utf-8 -*-
"""
SISTEMA DE GESTÃO DE KPI — AFAPLAN (GITHUB + STREAMLIT COMMUNITY CLOUD)
Projetos: 2041 - PARÁ (PA) | 2042 - AMAPÁ (AP) | 2043 - GOIÁS (GO)

Padrão 100% compatível com GitHub e Streamlit Community Cloud:
- Sem portas fixas, sem URLs locais e sem abertura automática de navegador.
- Banco SQLite local (gestao_kpi_afaplan.db) inicializado automaticamente.
"""

from datetime import date, datetime, timedelta
import streamlit as st
import pandas as pd

import sistema_gestao_kpi_afaplan as kpi

st.set_page_config(
    page_title="Sistema de Gestão de KPI — Afaplan",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Estilo visual alinhado ao padrão Afaplan
st.markdown(
    """
    <style>
        .stApp { background-color: #F1F5F9; }
        .kpi-card {
            background: #FFFFFF;
            border: 1px solid #CBD5E1;
            border-radius: 8px;
            padding: 12px 16px;
            box-shadow: 0 1px 3px rgba(14,40,65,0.06);
        }
        .kpi-lbl { font-size: 0.72rem; font-weight: 800; color: #475569; text-transform: uppercase; }
        .kpi-val { font-size: 1.35rem; font-weight: 800; color: #0E2841; margin: 2px 0; }
        .kpi-sub { font-size: 0.78rem; color: #475569; }
        .header-bar {
            background: #0E2841;
            color: #FFFFFF;
            padding: 14px 20px;
            border-radius: 8px;
            margin-bottom: 14px;
            font-weight: 800;
            font-size: 1.15rem;
        }
    </style>
    """,
    unsafe_allow_html=True,
)


@st.cache_resource
def _bootstrap_db():
    kpi.init_db()
    if hasattr(kpi, "_init_db_v8"):
        kpi._init_db_v8()
    return True


_bootstrap_db()


def _autenticar(username: str, senha: str):
    conn = kpi.get_conn()
    cur = conn.cursor()
    cur.execute(
        "SELECT username, nome_completo, iniciais, perfil FROM usuarios WHERE username = ? AND senha_hash = ?",
        (username.strip().lower(), kpi.hash_senha(senha)),
    )
    row = cur.fetchone()
    conn.close()
    return dict(row) if row else None


def _kpi_card(label: str, val: str, sub: str = ""):
    st.markdown(
        f"""
        <div class="kpi-card">
            <div class="kpi-lbl">{label}</div>
            <div class="kpi-val">{val}</div>
            <div class="kpi-sub">{sub}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def _fmt_int(n):
    return f"{int(round(n or 0)):,}".replace(",", ".")


def _fmt_dec(n, c=1):
    s = f"{float(n or 0):,.{c}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def _fmt_brl(v):
    s = f"{float(v or 0):,.2f}"
    return "R$ " + s.replace(",", "X").replace(".", ",").replace("X", ".")


# ------------------------------------------------------------------------------
# CONTROLE DE SESSÃO / LOGIN
# ------------------------------------------------------------------------------
if "user" not in st.session_state:
    st.session_state.user = None

if st.session_state.user is None:
    st.markdown('<div class="header-bar">AFAPLAN — SISTEMA DE GESTÃO DE KPI</div>', unsafe_allow_html=True)
    col1, col2, col3 = st.columns([1, 1.2, 1])
    with col2:
        with st.form("login_form"):
            st.subheader("Acesso ao Painel")
            u = st.text_input("Usuário", value="caio.santos")
            p = st.text_input("Senha", type="password", value="204120422043")
            ok = st.form_submit_button("Acessar Painel", use_container_width=True, type="primary")
            if ok:
                usr = _autenticar(u, p)
                if usr:
                    st.session_state.user = usr
                    st.rerun()
                else:
                    st.error("Login ou senha inválidos.")
    st.stop()


# ------------------------------------------------------------------------------
# SHELL PRINCIPAL
# ------------------------------------------------------------------------------
user = st.session_state.user
st.markdown(
    f'<div class="header-bar">📊 SISTEMA DE GESTÃO DE KPI — AFAPLAN &nbsp;|&nbsp; '
    f'<span style="font-size:0.86rem;font-weight:400;">{user["nome_completo"]} ({user["username"]})</span></div>',
    unsafe_allow_html=True,
)

with st.sidebar:
    st.markdown(f"**Usuário:** {user['nome_completo']}")
    pagina = st.radio(
        "Navegação",
        ["🏠 Tela Inicial", "📁 2041 - PARÁ", "📁 2042 - AMAPÁ", "📁 2043 - GOIÁS"],
    )
    if st.button("Sair", use_container_width=True):
        st.session_state.user = None
        st.rerun()


def render_panorama(cod: str):
    modo = st.radio("Modo de Análise", ["CONSOLIDADO", "PRODUCAO", "LEVANTAMENTO"], horizontal=True, key=f"pan_m_{cod}")
    data = kpi.montar_panorama_geral(cod, modo=modo)
    if not data.get("loaded"):
        st.warning(f"Sem dados registrados no SQLite para {data['projeto']['nome']}. Use a aba de Upload / Simulação.")
        return

    k = data["bloco"]["kpis"]
    e = data["estatisticas_calendario"]
    st.caption(f"Período Histórico Integral: **{data['periodo']}**")

    c1, c2, c3, c4 = st.columns(4)
    with c1:
        _kpi_card("Total de Entregas", f"{_fmt_int(k.get('tot_entregas'))}", f"{_fmt_int(k.get('tot_registros'))} registros • {k.get('atuantes',0)} atuantes")
    with c2:
        _kpi_card("Aproveitamento Geral", f"{_fmt_dec(k.get('aprov_geral'))}%", "Média vs Meta Diária")
    with c3:
        _kpi_card("Item / Disc. Líder", str(k.get("lider_nome", "-")), f"{_fmt_dec(k.get('lider_pct'))}% do volume")
    with c4:
        _kpi_card("Volume Acumulado", f"{_fmt_int(k.get('tot_entregas'))} Proj. • {_fmt_int(k.get('tot_postes'))} Post.", f"UCs: {_fmt_int(k.get('tot_ucs'))} • KM: {_fmt_dec(k.get('tot_km'),2)}")

    st.markdown("#### Estatísticas de Calendário")
    m1, m2, m3, m4, m5, m6 = st.columns(6)
    m1.metric("Dias Trabalhados", e["dias_trabalhados"])
    m2.metric("Dias Corridos", e["dias_corridos"])
    m3.metric("Feriados e FDS", e["fds_e_feriados"])
    m4.metric("Dias Sem Ativ.", e["dias_sem_atividade"])
    m5.metric("Maior Fluxo", e["maior_fluxo"]["qtd"], e["maior_fluxo"]["data"])
    m6.metric("Média Diária", _fmt_dec(e["media_dia_geral"]))

    if data.get("picos"):
        st.markdown("#### Picos Diários e Médias por Item")
        st.dataframe(pd.DataFrame(data["picos"]), use_container_width=True, hide_index=True)


def render_semanal(cod: str):
    modo = st.radio("Visualização", ["CONSOLIDADO", "PRODUCAO", "LEVANTAMENTO"], horizontal=True, key=f"sem_m_{cod}")
    base = kpi.montar_gestao_semanal(cod, modo=modo)
    if not base.get("loaded"):
        st.warning("Sem dados registrados para este projeto.")
        return

    sems = base["semanas_disponiveis"]
    sel_lbl = st.selectbox("Semana (Quinta a Quarta)", [s["label"] for s in sems], key=f"sem_s_{cod}")
    sel_qui = next(s["qui"] for s in sems if s["label"] == sel_lbl)
    data = kpi.montar_gestao_semanal(cod, semana_qui_iso=sel_qui, modo=modo)
    k = data["bloco"]["kpis"]

    c1, c2, c3, c4 = st.columns(4)
    with c1:
        _kpi_card("Entregas na Semana", _fmt_int(k.get("tot_entregas")), f"{k.get('atuantes',0)} atuantes ({_fmt_dec(k.get('pct_atuantes'))}%)")
    with c2:
        _kpi_card("Aproveitamento Geral", f"{_fmt_dec(k.get('aprov_geral'))}%", "Média vs Meta")
    with c3:
        _kpi_card("Item / Disc. Líder", str(k.get("lider_nome", "-")), f"{_fmt_dec(k.get('lider_pct'))}% do total")
    with c4:
        _kpi_card("Produção Total", f"{_fmt_int(k.get('vol_proj'))} Proj.", f"{_fmt_int(k.get('vol_postes'))} Postes • SMC UCs: {_fmt_int(k.get('smc_ucs'))}")

    if data.get("serie_diaria"):
        df_s = pd.DataFrame(data["serie_diaria"])
        st.markdown("#### Aproveitamento Diário (Qui a Qua)")
        st.bar_chart(df_s.set_index("data_curta")["pct"])

    if data.get("matriz"):
        rows = []
        for m in data["matriz"]:
            r = {"Colaborador": m["colaborador"]}
            for idx, d in enumerate(data["serie_diaria"]):
                cel = m["celulas"][idx]
                if cel["tipo"] == "ATIVO":
                    r[f"{d['dia']} ({d['data_curta']})"] = " | ".join(f"{t['badge']}: {t['metrica']}" for t in cel["tarefas"])
                else:
                    r[f"{d['dia']} ({d['data_curta']})"] = cel["tipo"]
            r["Dias Ativos"] = m["dias_ativos"]
            r["Resumo"] = m["resumo_metrica"]
            rows.append(r)
        st.markdown("#### Matriz Semanal Completa")
        st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)


def render_individual(cod: str):
    data0 = kpi.montar_aproveitamento_individual(cod)
    if not data0.get("loaded"):
        st.warning("Sem dados registrados para este projeto.")
        return

    colabs = [c["nome"] for c in data0["colaboradores"]]
    colab = st.selectbox("Colaborador", colabs, key=f"ind_c_{cod}")
    filtro = st.radio("Filtro", ["7d", "semana", "dia"], horizontal=True, key=f"ind_f_{cod}")
    sem_qui = None
    dia_iso = None
    if filtro == "semana" and data0.get("semanas"):
        lbl = st.selectbox("Semana", [s["label"] for s in data0["semanas"]], key=f"ind_sw_{cod}")
        sem_qui = next(s["qui"] for s in data0["semanas"] if s["label"] == lbl)
    elif filtro == "dia":
        dia_iso = st.date_input("Dia", value=date.today(), key=f"ind_dt_{cod}").strftime("%Y-%m-%d")

    data = kpi.montar_aproveitamento_individual(cod, colaborador=colab, tipo_filtro=filtro, semana_qui=sem_qui, dia_especifico=dia_iso)
    f = data["ficha"]
    st.info(f"**{f['nome']}** | 📞 {f['telefone']} | 💼 {f['funcao']} | 🏷️ {f['disciplina']} | Dias Produção: {data['dias_prod']} | Dias Lev.: {data['dias_lev']}")

    if data.get("atividades_periodo"):
        st.dataframe(pd.DataFrame(data["atividades_periodo"]), use_container_width=True, hide_index=True)

    st.markdown("#### Conversas / Justificativas de KPI")
    with st.form(f"form_conv_{cod}"):
        dt_c = st.date_input("Data da Conversa", value=date.today())
        txt_c = st.text_area("Anotação / Justificativa")
        if st.form_submit_button("Salvar Conversa") and txt_c.strip():
            conn = kpi.get_conn()
            cur = conn.cursor()
            cur.execute(
                "INSERT INTO conversas_kpi (projeto, colaborador, data_conversa, anotacao, registrado_por, registrado_em) VALUES (?, ?, ?, ?, ?, ?)",
                (cod, colab, dt_c.strftime("%Y-%m-%d"), txt_c.strip(), user["nome_completo"], datetime.now().strftime("%d/%m/%Y %H:%M:%S")),
            )
            conn.commit()
            conn.close()
            st.success("Conversa registrada!")
            st.rerun()

    for cv in data.get("conversas", []):
        with st.expander(f"📅 {cv['data_conversa']} — {cv['registrado_por']} ({cv['registrado_em']})"):
            st.write(cv["anotacao"])
            if st.button("Excluir", key=f"del_cv_{cv['id']}"):
                conn = kpi.get_conn()
                cur = conn.cursor()
                cur.execute("DELETE FROM conversas_kpi WHERE id = ?", (cv["id"],))
                conn.commit()
                conn.close()
                st.rerun()


def render_upload(cod: str):
    st.markdown(f"#### ⚙️ Upload, Extração e Banco de Dados — {kpi.PROJETOS_CONFIG[cod]['nome']}")
    st.caption("Envie suas planilhas ou gere dados de simulação para popular o SQLite.")
    arqs = st.file_uploader("Arquivos Base (.xlsx, .xlsm, .csv)", type=["xlsx", "xlsm", "csv"], accept_multiple_files=True, key=f"up_{cod}")
    col_a, col_b = st.columns(2)
    with col_a:
        if st.button("🚀 Processar e Gravar Arquivos Enviados", type="primary", key=f"btn_proc_{cod}"):
            if not arqs:
                st.warning("Selecione pelo menos um arquivo.")
            else:
                regs = []
                for f in arqs:
                    tmp = f"/tmp/{cod}_{f.name}"
                    with open(tmp, "wb") as out:
                        out.write(f.getbuffer())
                    regs.extend(kpi._ler_planilha_generica(tmp, cod))
                if regs:
                    n = kpi.salvar_lote_atividades(cod, regs, limpar_projeto=True)
                    st.success(f"{n} registro(s) gravado(s) no SQLite!")
                    st.rerun()
                else:
                    st.error("Não foram encontradas colunas de Data/Colaborador válidas.")
    with col_b:
        if st.button("🧪 Simular Extração de Teste", key=f"btn_sim_{cod}"):
            regs = kpi._gerar_dados_simulados(cod)
            n = kpi.salvar_lote_atividades(cod, regs, limpar_projeto=True)
            st.success(f"{n} registro(s) simulados gravados no SQLite!")
            st.rerun()


def render_financeiro(cod: str):
    st.markdown(f"#### 💰 Financeiro — {kpi.PROJETOS_CONFIG[cod]['nome']}")
    df = kpi.carregar_df_projeto(cod)
    if df.empty:
        st.info("Sem dados no SQLite para este projeto. Faça upload ou simule dados na aba Upload.")
        return
    df["mes"] = df["data_dt"].dt.strftime("%Y-%m")
    meses = sorted(df["mes"].dropna().unique(), reverse=True)
    mes_sel = st.selectbox("Mês de Referência", meses, key=f"fin_mes_{cod}")
    sub = df[df["mes"] == mes_sel]
    colabs_ativos = int(sub["colaborador"].nunique())
    dias_ativos = int(sub["data"].nunique())
    grp = sub.groupby(["item_contrato", "disciplina"], as_index=False).agg(
        Projetos=("qtd_projetos", "sum"),
        Postes=("qtd_postes", "sum"),
        UCs=("qtd_ucs", "sum"),
        KM=("qtd_km_amb", "sum"),
    )
    c1, c2, c3 = st.columns(3)
    with c1:
        _kpi_card("Projetos no Mês", _fmt_int(grp["Projetos"].sum()), f"{dias_ativos} dias ativos")
    with c2:
        _kpi_card("Postes no Mês", _fmt_int(grp["Postes"].sum()), f"{colabs_ativos} colaboradores ativos")
    with c3:
        _kpi_card("UCs / KM no Mês", f"{_fmt_int(grp['UCs'].sum())} UCs", f"{_fmt_dec(grp['KM'].sum(),2)} km")
    st.dataframe(grp, use_container_width=True, hide_index=True)


if pagina == "🏠 Tela Inicial":
    cod = st.selectbox("Selecione o Projeto", ["2041", "2042", "2043"], format_func=lambda c: kpi.PROJETOS_CONFIG[c]["nome"])
    render_panorama(cod)
else:
    cod = "2041" if "2041" in pagina else ("2042" if "2042" in pagina else "2043")
    t1, t2, t3, t4, t5 = st.tabs([
        "📋 Gestão Semanal",
        "👤 Aproveitamento Individual",
        "📊 Panorama Geral",
        "💰 Financeiro",
        "⚙️ Upload e Banco",
    ])
    with t1:
        render_semanal(cod)
    with t2:
        render_individual(cod)
    with t3:
        render_panorama(cod)
    with t4:
        render_financeiro(cod)
    with t5:
        render_upload(cod)
