# -*- coding: utf-8 -*-
"""
SISTEMA DE GESTÃO DE KPI — AFAPLAN (STREAMLIT v6 — CORRIGE CONTRASTE, BORDAS E BARRA DE ABAS)
Projetos: 2041 - PARÁ (PA) | 2042 - AMAPÁ (AP) | 2043 - GOIÁS (GO)
"""

import html
import io
import os
import tempfile
from datetime import date, datetime
import pandas as pd
import streamlit as st

try:
    import sistema_gestao_kpi_afaplan_4 as kpi
except ImportError:
    import sistema_gestao_kpi_afaplan as kpi

st.set_page_config(
    page_title="Sistema de Gestão de KPI — Afaplan",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="collapsed",
)

CORES_DISC = {
    "Projetos": "#1560BD",
    "Fiscalização": "#C55A11",
    "Ambiental": "#2E7D32",
    "SMC": "#5B3A70",
}


@st.cache_resource
def _bootstrap_db():
    kpi.init_db()
    if hasattr(kpi, "_init_db_v8"):
        try:
            kpi._init_db_v8()
        except Exception:
            pass
    return True


_bootstrap_db()


def _fmt_int(n):
    return f"{int(round(n or 0)):,}".replace(",", ".")


def _fmt_dec(n, c=1):
    s = f"{float(n or 0):,.{c}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def _status_projetos():
    conn = kpi.get_conn()
    cur = conn.cursor()
    loaded = {}
    for cod in kpi.PROJETOS_CONFIG:
        cur.execute("SELECT COUNT(1) FROM atividades WHERE projeto = ?", (cod,))
        loaded[cod] = cur.fetchone()[0] > 0
    conn.close()
    return loaded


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


def _inject_css():
    st.markdown(
        """
        <style>
          .stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"] {
            background-color: #EEF2F6 !important;
            color: #0E2841 !important;
            font-family: "Segoe UI", system-ui, -apple-system, Arial, sans-serif;
          }
          .block-container {
            max-width: 1360px !important;
            padding-top: 0.75rem !important;
            padding-bottom: 2.5rem !important;
          }
          [data-testid="stHeader"], [data-testid="stToolbar"], #MainMenu, footer {
            display: none !important;
          }

          /* Força texto escuro em labels e rádios do Streamlit (evita texto branco invisível) */
          label, .stRadio label, .stRadio div[role="radiogroup"] label,
          .stRadio div[role="radiogroup"] label p, .stRadio div[role="radiogroup"] label span,
          [data-testid="stWidgetLabel"] p, [data-testid="stWidgetLabel"] label {
            color: #0E2841 !important;
            font-weight: 700 !important;
          }

          /* Login card */
          .login-wrap {
            max-width: 440px;
            margin: 3.5rem auto 0 auto;
            background: #FFFFFF;
            border: 1px solid #CBD5E1;
            border-radius: 10px;
            box-shadow: 0 10px 28px rgba(14,40,65,0.12);
            overflow: hidden;
          }
          .login-head {
            background: #0E2841;
            color: #FFFFFF;
            padding: 24px 24px 20px 24px;
            text-align: center;
          }
          .login-head h2 { margin: 10px 0 4px 0; font-size: 1.18rem; font-weight: 800; color: #FFFFFF !important; }
          .login-head p { margin: 0; font-size: 0.82rem; color: #CBD5E1 !important; }

          /* Banner superior único sem caixa vazia colada */
          .top-banner {
            display: flex;
            align-items: center;
            justify-content: space-between;
            background: #FFFFFF;
            border: 1px solid #CBD5E1;
            border-radius: 8px 8px 0 0;
            padding: 10px 22px;
            gap: 12px;
            flex-wrap: wrap;
          }
          .brand-area { display: flex; align-items: center; gap: 20px; }
          .banner-title { font-size: 1.18rem; font-weight: 800; color: #0E2841; }
          .user-pill {
            display: flex; align-items: center; gap: 9px;
            background: #F8FAFC; border: 1px solid #CBD5E1;
            padding: 4px 12px; border-radius: 20px; font-size: 0.82rem; color: #0E2841;
          }
          .user-avatar {
            width: 28px; height: 28px; border-radius: 50%;
            background: #0E2841; color: #FFFFFF;
            display: flex; align-items: center; justify-content: center;
            font-weight: 800; font-size: 0.76rem;
          }

          /* Botões das abas principais (estilo pasta clara para inativos, navy para ativo) */
          div.stButton > button {
            border-radius: 6px !important;
            font-weight: 700 !important;
            border: 1px solid #94A3B8 !important;
            background-color: #F8FAFC !important;
            color: #0E2841 !important;
            min-height: 2.35rem !important;
          }
          div.stButton > button:hover {
            background-color: #E2E8F0 !important;
            border-color: #1560BD !important;
          }
          div.stButton > button[kind="primary"] {
            background-color: #0E2841 !important;
            border-color: #0E2841 !important;
            color: #FFFFFF !important;
          }

          /* Download button */
          div.stDownloadButton > button {
            border-radius: 6px !important;
            font-weight: 700 !important;
            background-color: #0E2841 !important;
            border-color: #0E2841 !important;
            color: #FFFFFF !important;
          }

          /* File uploader compacto e claro (sem bloco escuro gigante) */
          [data-testid="stFileUploader"] section {
            background-color: #FFFFFF !important;
            border: 1px solid #CBD5E1 !important;
            border-radius: 6px !important;
            padding: 6px 10px !important;
            color: #0E2841 !important;
          }
          [data-testid="stFileUploader"] section span,
          [data-testid="stFileUploader"] section small,
          [data-testid="stFileUploader"] button {
            color: #0E2841 !important;
            background-color: #F1F5F9 !important;
            border-color: #94A3B8 !important;
          }

          .panel-card {
            background: #FFFFFF;
            border: 1px solid #CBD5E1;
            border-top: 3px solid #0E2841;
            border-radius: 0 0 8px 8px;
            padding: 16px 22px 22px 22px;
            box-shadow: 0 2px 8px rgba(14,40,65,0.06);
          }
          .action-strip {
            background: #F8FAFC;
            border: 1px solid #CBD5E1;
            border-radius: 8px;
            padding: 10px 14px;
            margin: 8px 0 12px 0;
          }
          .action-strip-title { font-size: 0.84rem; font-weight: 700; color: #0E2841; }

          .sec-title { font-size: 1.06rem; font-weight: 800; color: #0E2841; margin: 10px 0 2px 0; }
          .sec-sub { font-size: 0.82rem; color: #475569; margin-bottom: 12px; }

          .kpi-grid { display: grid; grid-template-columns: repeat(4, 1fr); gap: 12px; margin-bottom: 12px; }
          .kpi-grid-6 { display: grid; grid-template-columns: repeat(6, 1fr); gap: 10px; margin-bottom: 16px; }
          .kpi-card { background: #FFFFFF; border: 1px solid #CBD5E1; border-radius: 8px; padding: 12px 14px; }
          .kpi-card .k-lbl { font-size: 0.70rem; font-weight: 800; color: #475569; text-transform: uppercase; }
          .kpi-card .k-val { font-size: 1.38rem; font-weight: 800; color: #0E2841; margin: 3px 0; line-height: 1.15; }
          .kpi-card .k-sub { font-size: 0.77rem; color: #64748B; }

          .charts-2col { display: grid; grid-template-columns: 1.15fr 1fr; gap: 16px; margin-bottom: 18px; }
          .chart-card { background: #FFFFFF; border: 1px solid #CBD5E1; border-radius: 8px; padding: 15px 17px; }
          .chart-title { font-size: 0.92rem; font-weight: 800; color: #0E2841; margin-bottom: 10px; }
          .dist-row { display: flex; align-items: center; justify-content: space-between; gap: 10px; margin-bottom: 8px; font-size: 0.80rem; }
          .dist-bar-bg { flex: 1; height: 11px; background: #E2E8F0; border-radius: 6px; overflow: hidden; }
          .dist-bar-fill { height: 100%; border-radius: 6px; }
          .badge-aprov { padding: 2px 8px; border-radius: 10px; font-size: 0.72rem; font-weight: 800; color: #FFFFFF; white-space: nowrap; }

          .table-wrap { width: 100%; overflow-x: auto; border: 1px solid #CBD5E1; border-radius: 8px; margin-bottom: 16px; }
          table.afa-table { width: 100%; border-collapse: collapse; font-size: 0.82rem; background: #FFFFFF; }
          table.afa-table thead th { background: #0E2841; color: #FFFFFF; font-weight: 700; padding: 9px 7px; border: 1px solid #1E3A5F; text-align: center; white-space: nowrap; }
          table.afa-table thead th.left { text-align: left; padding-left: 12px; }
          table.afa-table tbody td { padding: 7px; border: 1px solid #CBD5E1; text-align: center; vertical-align: middle; color: #0E2841; }
          table.afa-table tbody tr:nth-child(even) td { background: #F8FAFC; }
          table.afa-table tbody td.left { text-align: left; padding-left: 12px; }
          table.afa-table tbody td.colab-cell { background: #E6F0FA !important; text-align: left; font-weight: 700; padding-left: 12px; min-width: 210px; }
          table.afa-table tbody td.sem-acao { background: #FDE8DC !important; color: #9C1C1C; font-weight: 700; }
          table.afa-table tbody td.feriado { background: #FEF3C7 !important; color: #92400E; font-weight: 800; font-size: 0.75rem; }
          table.afa-table tbody td.acao-ok { background: #DCFCE7 !important; color: #166534; font-weight: 800; min-width: 135px; }
          table.afa-table tbody td.acao-zero { background: #FEE2E2 !important; color: #991B1B; font-weight: 800; }

          .task-stack { display: flex; flex-direction: column; gap: 4px; align-items: center; }
          .task-item { display: flex; flex-direction: column; align-items: center; width: 100%; }
          .pill { display: inline-block; padding: 2px 8px; border-radius: 12px; font-size: 0.72rem; font-weight: 800; border: 1px solid #94A3B8; white-space: nowrap; }
          .pill-Projetos { background: #DBEAFE; color: #0E2841; border-color: #1560BD; }
          .pill-Fiscalização { background: #FFEDD5; color: #9A3412; border-color: #C55A11; }
          .pill-Ambiental { background: #DCFCE7; color: #166534; border-color: #2E7D32; }
          .pill-SMC { background: #F3E8FF; color: #581C87; border-color: #5B3A70; }
          .pill-lev { background: #E0F2FE; color: #075985; border-color: #0284C7; }
          .task-met { font-size: 0.74rem; font-weight: 600; color: #1E293B; }

          .ficha-card { background: #F8FAFC; border: 1px solid #CBD5E1; border-left: 5px solid #1560BD; border-radius: 8px; padding: 14px 18px; margin-bottom: 14px; }
          .ficha-info { display: flex; gap: 22px; flex-wrap: wrap; font-size: 0.87rem; margin-top: 6px; }
          .ind-bar { background: #0E2841; color: #FFFFFF; padding: 9px 15px; border-radius: 8px 8px 0 0; display: flex; justify-content: space-between; font-weight: 700; font-size: 0.92rem; }
          .conv-card { background: #F8FAFC; border: 1px solid #CBD5E1; border-left: 4px solid #1560BD; border-radius: 6px; padding: 10px 14px; margin-bottom: 8px; }
          .conv-meta { font-size: 0.76rem; color: #1560BD; font-weight: 700; margin-bottom: 4px; }

          @media (max-width: 1000px) {
            .kpi-grid, .kpi-grid-6 { grid-template-columns: repeat(2, 1fr); }
            .charts-2col { grid-template-columns: 1fr; }
          }
        </style>
        """,
        unsafe_allow_html=True,
    )


def _logo_svg(dark_bg=False, width=148):
    stroke = "#60A5FA" if dark_bg else "#1560BD"
    fill_txt = "#FFFFFF" if dark_bg else "#0E2841"
    return (
        f'<svg width="{width}" height="38" viewBox="0 0 170 44" xmlns="http://www.w3.org/2000/svg">'
        f'<path d="M8 36 C8 16, 22 8, 40 8 L40 36 Z" fill="none" stroke="{stroke}" stroke-width="6"/>'
        f'<text x="50" y="30" font-family="Segoe UI, Arial, sans-serif" font-size="26" font-weight="700" fill="{fill_txt}">afaplan</text>'
        f'</svg>'
    )


def _build_donut_svg(dist):
    if not dist:
        return '<div style="color:#64748B;">Sem dados</div>'
    offset = 25.0
    segs = []
    for d in dist:
        cor = CORES_DISC.get(d["disciplina"], "#64748B")
        pct = float(d.get("pct", 0.0))
        segs.append(
            f'<circle cx="21" cy="21" r="15.915" fill="transparent" stroke="{cor}" '
            f'stroke-width="6.5" stroke-dasharray="{pct} {100 - pct}" stroke-dashoffset="{offset}"></circle>'
        )
        offset -= pct
    return f'<svg width="165" height="165" viewBox="0 0 42 42">{"".join(segs)}<text x="21" y="22.5" text-anchor="middle" font-size="4.4" font-weight="800" fill="#0E2841">100%</text></svg>'


def _build_distribuicao_html(dist):
    rows = []
    for d in dist or []:
        cor = CORES_DISC.get(d["disciplina"], "#64748B")
        aprov = int(d.get("aprov", 0))
        bg_aprov = "#2E7D32" if aprov >= 100 else "#64748B"
        extra = ""
        if d.get("postes", 0) > 0:
            extra += f' • {_fmt_int(d["postes"])} post.'
        if d.get("km", 0) > 0:
            extra += f' • {_fmt_dec(d["km"], 2)} km'
        rows.append(
            f'<div style="margin-bottom:10px;">'
            f'<div style="display:flex; justify-content:space-between; font-size:0.80rem; font-weight:700; margin-bottom:3px;">'
            f'<span>{html.escape(str(d["nome"]))}</span>'
            f'<span>{_fmt_int(d["proj"])} proj.{extra}</span>'
            f'</div>'
            f'<div class="dist-row">'
            f'<div class="dist-bar-bg"><div class="dist-bar-fill" style="width:{min(100, float(d["pct"]))}%; background:{cor};"></div></div>'
            f'<span style="min-width:44px; font-weight:800;">{_fmt_dec(d["pct"], 1)}%</span>'
            f'<span class="badge-aprov" style="background:{bg_aprov};">Aprov.: {aprov}%</span>'
            f'</div></div>'
        )
    return (
        f'<div class="chart-card">'
        f'<div class="chart-title">Distribuição e Aproveitamento (% do Volume)</div>'
        f'<div style="display:flex; gap:18px; align-items:center; flex-wrap:wrap;">'
        f'<div style="flex-shrink:0;">{_build_donut_svg(dist)}</div>'
        f'<div style="flex:1; min-width:240px;">{"".join(rows)}</div>'
        f'</div></div>'
    )


def _build_metas_svg(frentes):
    if not frentes:
        return ""
    step = int(360 / len(frentes))
    bars = []
    for i, f in enumerate(frentes):
        x0 = 48 + i * step
        cor = CORES_DISC.get(f["disciplina"], "#1560BD")
        h_real = min(115.0, (float(f["aprov"]) / 100.0) * 75.0)
        y_real = 148.0 - h_real
        bars.append(
            f'<rect x="{x0}" y="73" width="22" height="75" rx="3" fill="#475569"/>'
            f'<text x="{x0+11}" y="68" text-anchor="middle" font-size="9" fill="#475569">{_fmt_dec(f["meta"], 1)}</text>'
            f'<rect x="{x0+26}" y="{y_real:.1f}" width="22" height="{h_real:.1f}" rx="3" fill="{cor}"/>'
            f'<text x="{x0+37}" y="{y_real-5:.1f}" text-anchor="middle" font-size="9" font-weight="800" fill="{cor}">{_fmt_dec(f["real"], 1)} {f["unid"]}</text>'
            f'<text x="{x0+24}" y="165" text-anchor="middle" font-size="10.5" font-weight="700" fill="#0E2841">{html.escape(f["disciplina"])}</text>'
            f'<text x="{x0+24}" y="178" text-anchor="middle" font-size="8.5" fill="#475569">({_fmt_dec(f["aprov"], 0)}%)</text>'
        )
    return (
        f'<svg width="100%" height="195" viewBox="0 0 420 195">'
        f'<line x1="34" y1="33" x2="408" y2="33" stroke="#E2E8F0"/>'
        f'<line x1="34" y1="73" x2="408" y2="73" stroke="#CBD5E1" stroke-dasharray="3 3"/>'
        f'<line x1="34" y1="110" x2="408" y2="110" stroke="#E2E8F0"/>'
        f'<line x1="34" y1="148" x2="408" y2="148" stroke="#94A3B8"/>'
        f'<text x="28" y="76" text-anchor="end" font-size="9" fill="#475569">100%</text>'
        f'<text x="28" y="151" text-anchor="end" font-size="9" fill="#475569">0%</text>'
        f'{"".join(bars)}</svg>'
    )


def _build_line_svg(serie, feriados):
    if not serie:
        return ""
    pts = []
    for i, s in enumerate(serie):
        x = 44 + i * 58
        y = 138.0 - (float(s["pct"]) / 100.0) * 105.0
        pts.append((x, y, s))
    poly = " ".join(f"{x},{y:.1f}" for x, y, _ in pts)
    dots = []
    for x, y, s in pts:
        fer = s.get("feriado")
        fill = "#DC2626" if fer else "#0E2841"
        dots.append(
            f'<circle cx="{x}" cy="{y:.1f}" r="4.5" fill="{fill}"/>'
            f'<text x="{x}" y="{y-8:.1f}" text-anchor="middle" font-size="9.5" font-weight="700" fill="#0E2841">{s["pct"]}%</text>'
            f'<text x="{x}" y="154" text-anchor="middle" font-size="9.5" font-weight="700" fill="{fill}">{s["dia"]}</text>'
            f'<text x="{x}" y="166" text-anchor="middle" font-size="8.5" fill="{fill}">({s["data_curta"]}){" FER" if fer else ""}</text>'
        )
    nota = (
        f'<div style="font-size:0.77rem; color:#B91C1C; font-weight:700; margin-top:4px;">🔴 Feriado(s): {" | ".join(f["data"] + " - " + f["nome"] for f in feriados)}</div>'
        if feriados
        else '<div style="font-size:0.77rem; color:#475569; margin-top:4px;">Semana regular (Quinta a Quarta).</div>'
    )
    return (
        f'<svg width="100%" height="175" viewBox="0 0 430 175">'
        f'<line x1="30" y1="33" x2="415" y2="33" stroke="#E2E8F0"/>'
        f'<line x1="30" y1="85" x2="415" y2="85" stroke="#E2E8F0"/>'
        f'<line x1="30" y1="138" x2="415" y2="138" stroke="#94A3B8"/>'
        f'<polyline fill="none" stroke="#1560BD" stroke-width="2.5" points="{poly}"/>'
        f'{"".join(dots)}</svg>{nota}'
    )


def _build_tabela_picos_html(picos, mostrar_origem=False):
    if not picos:
        return '<div style="color:#64748B; padding:10px;">Sem registros históricos.</div>'
    rows = []
    for p in picos:
        pill_cls = "pill-lev" if p.get("origem") == "Levantamento" else f'pill-{p["disciplina"]}'
        orig_td = ""
        if mostrar_origem:
            cor_o = "#0284C7" if p.get("origem") == "Levantamento" else "#1560BD"
            orig_td = f'<td style="font-weight:700; color:{cor_o};">{html.escape(str(p.get("origem", "")))}</td>'
        rows.append(
            f'<tr>{orig_td}'
            f'<td class="left"><span class="pill {pill_cls}">{html.escape(str(p["badge"]))}</span> <strong>{html.escape(str(p["desc"]))}</strong></td>'
            f'<td><strong>{p["dias_reg"]}</strong></td>'
            f'<td>{html.escape(str(p["proj_txt"]))}</td>'
            f'<td>{html.escape(str(p["sec_txt"]))}</td>'
            f'<td>{html.escape(str(p["data_pico"]))}</td>'
            f'<td><strong>{html.escape(str(p["total_txt"]))}</strong></td></tr>'
        )
    th_orig = "<th>Origem</th>" if mostrar_origem else ""
    return (
        f'<div class="table-wrap"><table class="afa-table"><thead><tr>{th_orig}'
        f'<th class="left">Item / Disciplina</th><th>Dias Reg.</th><th>Projetos / Dia (Mín | Méd | Máx)</th>'
        f'<th>Métrica Secundária / Dia</th><th>Data Pico Máx.</th><th>Total Histórico</th>'
        f'</tr></thead><tbody>{"".join(rows)}</tbody></table></div>'
    )


def _build_matriz_semanal_html(sem_data):
    th_dias = "".join(
        f'<th>{d["dia"]} ({d["data_curta"]}){"<br>[FER]" if d.get("feriado") else ""}</th>'
        for d in sem_data["serie_diaria"]
    )
    trs = []
    for m in sem_data["matriz"]:
        tds = []
        for c in m["celulas"]:
            tipo = c["tipo"]
            if tipo == "FERIADO":
                tds.append(f'<td class="feriado" title="{html.escape(str(c.get("feriado", "")))}">FERIADO</td>')
            elif tipo == "SEM_ACAO":
                tds.append('<td class="sem-acao">Sem Ação</td>')
            elif tipo == "FDS":
                tds.append("<td>-</td>")
            else:
                itens = "".join(
                    f'<div class="task-item"><span class="pill {"pill-lev" if t["eh_lev"] else "pill-" + t["disciplina"]}">{html.escape(t["badge"])}</span>'
                    f'<span class="task-met">{html.escape(t["metrica"])}</span></div>'
                    for t in c["tarefas"]
                )
                tds.append(f'<td><div class="task-stack">{itens}</div></td>')
        if m["dias_ativos"] > 0:
            col_acao = (
                f'<td class="acao-ok"><div>{m["dias_ativos"]} dia(s)</div>'
                f'<div style="font-size:0.72rem; color:#0E2841;">{html.escape(m["origens"])}</div>'
                f'<div style="font-size:0.74rem; color:#166534;">{html.escape(m["resumo_metrica"])}</div></td>'
            )
        else:
            col_acao = '<td class="acao-zero">Sem Ação</td>'
        trs.append(f'<tr><td class="colab-cell">{html.escape(m["colaborador"])}</td>{"".join(tds)}{col_acao}</tr>')
    return (
        f'<div class="table-wrap"><table class="afa-table"><thead><tr>'
        f'<th class="left">Colaborador ({sem_data["projeto"]["uf"]})</th>{th_dias}'
        f'<th>Ação &amp; Soma Semana<br>(Proj. + Lev.)</th></tr></thead><tbody>{"".join(trs)}</tbody></table></div>'
    )


_inject_css()

if "user" not in st.session_state:
    st.session_state.user = None
if "active_tab" not in st.session_state:
    st.session_state.active_tab = "HOME"
if "home_proj" not in st.session_state:
    st.session_state.home_proj = "2041"
if "home_modo" not in st.session_state:
    st.session_state.home_modo = "CONSOLIDADO"

if st.session_state.user is None:
    st.markdown(
        f"""
        <div class="login-wrap">
          <div class="login-head">
            {_logo_svg(dark_bg=True, width=165)}
            <h2>SISTEMA DE GESTÃO DE KPI</h2>
            <p>Python + SQLite • Projetos 2041 (PA) • 2042 (AP) • 2043 (GO)</p>
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    _, col_l, _ = st.columns([1, 1.05, 1])
    with col_l:
        with st.form("login_form"):
            u = st.text_input("Login de Acesso", value="caio.santos")
            p = st.text_input("Senha", type="password", value="204120422043")
            if st.form_submit_button("Acessar Painel", use_container_width=True, type="primary"):
                usr = _autenticar(u, p)
                if usr:
                    st.session_state.user = usr
                    st.rerun()
                else:
                    st.error("Login ou senha inválidos.")
    st.stop()

user = st.session_state.user
status_proj = _status_projetos()

c_ban, c_out = st.columns([11, 1])
with c_ban:
    st.markdown(
        f"""
        <div class="top-banner">
          <div class="brand-area">
            {_logo_svg(dark_bg=False, width=148)}
            <div class="banner-title">SISTEMA DE GESTÃO DE KPI — AFAPLAN</div>
          </div>
          <div class="user-pill">
            <div class="user-avatar">{html.escape(user["iniciais"])}</div>
            <div>
              <strong>{html.escape(user["nome_completo"])}</strong>
              <div style="font-size:0.72rem; color:#64748B;">{html.escape(user["username"])}</div>
            </div>
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )
with c_out:
    st.markdown("<div style='padding-top:14px;'></div>", unsafe_allow_html=True)
    if st.button("Sair", use_container_width=True):
        st.session_state.user = None
        st.rerun()

dot_2041 = "🟢" if status_proj["2041"] else "🟡"
dot_2042 = "🟢" if status_proj["2042"] else "🟡"
dot_2043 = "🟢" if status_proj["2043"] else "🟡"
t_cols = st.columns(5)
tab_defs = [
    ("HOME", "🏠 Tela Inicial"),
    ("2041", f"📁 2041 - PARÁ {dot_2041}"),
    ("2042", f"📁 2042 - AMAPÁ {dot_2042}"),
    ("2043", f"📁 2043 - GOIÁS {dot_2043}"),
    ("FIN_CONS", "💰 Financeiro Consolidado"),
]
for i, (tid, tlbl) in enumerate(tab_defs):
    with t_cols[i]:
        if st.button(
            tlbl,
            key=f"tab_{tid}",
            use_container_width=True,
            type="primary" if st.session_state.active_tab == tid else "secondary",
        ):
            st.session_state.active_tab = tid
            st.rerun()

st.markdown('<div class="panel-card">', unsafe_allow_html=True)


def _render_panorama(cod: str, modo: str):
    data = kpi.montar_panorama_geral(cod, modo=modo)
    if not data.get("loaded"):
        st.warning(f"Sem dados registrados no banco SQLite para {data['projeto']['nome']}.")
        return
    k = data["bloco"]["kpis"]
    e = data["estatisticas_calendario"]
    p = data["projeto"]

    st.markdown(
        f'<div class="sec-title">Panorama Geral Completo do Projeto — {p["nome"]}</div>'
        f'<div class="sec-sub">Período Histórico Integral: <strong>{data["periodo"]}</strong> • Modo: <strong>{modo}</strong></div>'
        f'<div class="kpi-grid">'
        f'<div class="kpi-card"><div class="k-lbl">Total de Atividades / Registros</div><div class="k-val">{_fmt_int(k["tot_entregas"])} Entregas</div><div class="k-sub">{_fmt_int(k["tot_registros"])} registros • {k["atuantes"]} atuantes ({_fmt_dec(k["pct_atuantes"],1)}%)</div></div>'
        f'<div class="kpi-card"><div class="k-lbl">Aproveitamento Geral Histórico</div><div class="k-val">{_fmt_dec(k["aprov_geral"],1)}%</div><div class="k-sub">Média Geral vs Meta Diária</div></div>'
        f'<div class="kpi-card"><div class="k-lbl">Item / Disciplina Líder</div><div class="k-val" style="font-size:1.12rem;">{html.escape(str(k["lider_nome"]))}</div><div class="k-sub">{_fmt_dec(k["lider_pct"],1)}% do volume acumulado</div></div>'
        f'<div class="kpi-card"><div class="k-lbl">Volume Total Acumulado</div><div class="k-val" style="font-size:1.18rem;">{_fmt_int(k["tot_entregas"])} Proj. • {_fmt_int(k["tot_postes"])} Postes</div><div class="k-sub">UCs: {_fmt_int(k["tot_ucs"])} • KM: {_fmt_dec(k["tot_km"],2)}</div></div>'
        f'</div>'
        f'<div class="kpi-grid-6">'
        f'<div class="kpi-card"><div class="k-lbl">Dias Trabalhados</div><div class="k-val" style="font-size:1.2rem;">{e["dias_trabalhados"]}</div><div class="k-sub">de {e["dias_corridos"]} corridos</div></div>'
        f'<div class="kpi-card"><div class="k-lbl">Feriados e FDS</div><div class="k-val" style="font-size:1.2rem;">{e["fds_e_feriados"]}</div><div class="k-sub">no período</div></div>'
        f'<div class="kpi-card"><div class="k-lbl">Dias Sem Atividade</div><div class="k-val" style="font-size:1.2rem; color:#B91C1C;">{e["dias_sem_atividade"]}</div><div class="k-sub">dias úteis parados</div></div>'
        f'<div class="kpi-card"><div class="k-lbl">Maior Fluxo Diário</div><div class="k-val" style="font-size:1.2rem; color:#2E7D32;">{_fmt_int(e["maior_fluxo"]["qtd"])}</div><div class="k-sub">em {e["maior_fluxo"]["data"]}</div></div>'
        f'<div class="kpi-card"><div class="k-lbl">Menor Fluxo Diário</div><div class="k-val" style="font-size:1.2rem; color:#C55A11;">{_fmt_int(e["menor_fluxo"]["qtd"])}</div><div class="k-sub">em {e["menor_fluxo"]["data"]}</div></div>'
        f'<div class="kpi-card"><div class="k-lbl">Média Diária Geral</div><div class="k-val" style="font-size:1.2rem;">{_fmt_dec(e["media_dia_geral"],1)}</div><div class="k-sub">entregas / dia ativo</div></div>'
        f'</div>'
        f'<div class="charts-2col">{_build_distribuicao_html(data["bloco"]["distribuicao"])}'
        f'<div class="chart-card"><div class="chart-title">Aproveitamento Geral vs Meta Diária do Contrato</div>{_build_metas_svg(data["bloco"]["metas_vs_real"])}</div></div>'
        f'<div class="sec-title">📊 Controle de Desenvolvimento Histórico (Picos Diários e Médias por Item — Projeto Inteiro)</div>'
        f'{_build_tabela_picos_html(data["picos"], False)}',
        unsafe_allow_html=True,
    )


if st.session_state.active_tab == "HOME":
    st.session_state.home_proj = st.radio(
        "Selecione o Projeto:",
        ["2041", "2042", "2043"],
        horizontal=True,
        index=["2041", "2042", "2043"].index(st.session_state.home_proj),
        format_func=lambda c: kpi.PROJETOS_CONFIG[c]["nome"],
    )

    st.markdown(
        '<div class="action-strip"><div class="action-strip-title">'
        '💬 Conversas de Liderança &amp; Plano de Ação (Padrão EQTL): Exporte ou importe a planilha consolidada com todas as justificativas e ações divididas por data.'
        '</div></div>',
        unsafe_allow_html=True,
    )
    a1, a2, _ = st.columns([2.4, 2.0, 5.6])
    with a1:
        conn = kpi.get_conn()
        df_conv = pd.read_sql_query("SELECT * FROM conversas_kpi ORDER BY projeto, data_conversa DESC", conn)
        conn.close()
        buf_c = io.BytesIO()
        with pd.ExcelWriter(buf_c, engine="openpyxl") as writer:
            df_conv.to_excel(writer, sheet_name="CONVERSAS_ACOES", index=False)
        st.download_button(
            "📊 Baixar Excel Conversas & Ações (PA + GO + AP)",
            data=buf_c.getvalue(),
            file_name=f"{date.today().strftime('%Y_%m_%d')}_CONVERSAS_ACOES_EQTL.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    with a2:
        with st.popover("📥 Importar Conversas / RH (.xlsx)"):
            up_conv = st.file_uploader("Planilha Conversas (.xlsx)", type=["xlsx"], key="imp_conv_home")
            if up_conv:
                df_in = pd.read_excel(up_conv)
                if not df_in.empty and {"projeto", "colaborador", "anotacao"}.issubset(df_in.columns):
                    conn = kpi.get_conn()
                    cur = conn.cursor()
                    for _, r in df_in.iterrows():
                        cur.execute(
                            "INSERT INTO conversas_kpi (projeto, colaborador, data_conversa, anotacao, registrado_por, registrado_em) VALUES (?, ?, ?, ?, ?, ?)",
                            (
                                str(r["projeto"]),
                                str(r["colaborador"]),
                                str(r.get("data_conversa") or date.today().strftime("%Y-%m-%d")),
                                str(r["anotacao"]),
                                str(r.get("registrado_por") or user["nome_completo"]),
                                datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
                            ),
                        )
                    conn.commit()
                    conn.close()
                    st.success("Conversas importadas!")
            up_rh = st.file_uploader("Base RH (.xlsx)", type=["xlsx"], key="imp_rh_home")
            if up_rh:
                df_rh = pd.read_excel(up_rh)
                if not df_rh.empty and {"projeto", "nome"}.issubset(df_rh.columns):
                    conn = kpi.get_conn()
                    cur = conn.cursor()
                    for _, r in df_rh.iterrows():
                        cur.execute(
                            """
                            INSERT INTO colaboradores (projeto, nome, telefone, funcao, disciplina)
                            VALUES (?, ?, ?, ?, ?)
                            ON CONFLICT(projeto, nome) DO UPDATE SET
                                telefone = excluded.telefone,
                                funcao = excluded.funcao,
                                disciplina = excluded.disciplina
                            """,
                            (
                                str(r["projeto"]),
                                str(r["nome"]),
                                str(r.get("telefone") or ""),
                                str(r.get("funcao") or ""),
                                str(r.get("disciplina") or "Projetos"),
                            ),
                        )
                    conn.commit()
                    conn.close()
                    st.success("Base RH atualizada!")

    st.session_state.home_modo = st.radio(
        "Modo do Panorama",
        ["CONSOLIDADO", "PRODUCAO", "LEVANTAMENTO"],
        horizontal=True,
        index=["CONSOLIDADO", "PRODUCAO", "LEVANTAMENTO"].index(st.session_state.home_modo),
        format_func=lambda m: {
            "CONSOLIDADO": "Consolidado (Proj. + Lev.)",
            "PRODUCAO": "Produção (Por Item)",
            "LEVANTAMENTO": "Levantamento (Por Disciplina)",
        }[m],
    )
    _render_panorama(st.session_state.home_proj, st.session_state.home_modo)

elif st.session_state.active_tab == "FIN_CONS":
    st.markdown('<div class="sec-title">💰 Financeiro Consolidado (2041 • 2042 • 2043)</div>', unsafe_allow_html=True)
    frames = []
    for cod in ("2041", "2042", "2043"):
        df_p = kpi.carregar_df_projeto(cod)
        if not df_p.empty:
            frames.append(df_p)
    if not frames:
        st.info("Sem dados no SQLite para consolidar.")
    else:
        df_all = pd.concat(frames, ignore_index=True)
        grp = df_all.groupby(["projeto", "disciplina"], as_index=False).agg(
            Registros=("id", "count"),
            Projetos=("qtd_projetos", "sum"),
            Postes=("qtd_postes", "sum"),
            UCs=("qtd_ucs", "sum"),
            KM=("qtd_km_amb", "sum"),
        )
        st.dataframe(grp, use_container_width=True, hide_index=True)

else:
    cod = st.session_state.active_tab
    cfg = kpi.PROJETOS_CONFIG[cod]
    sub_tabs = st.tabs([
        "📋 GESTÃO SEMANAL (PROJ. + LEV.)",
        "👤 APROVEITAMENTO INDIVIDUAL",
        "📌 AÇÕES DO GRUPO",
        "📊 PANORAMA GERAL DO PROJETO",
        "⚙️ UPLOAD, EXTRAÇÃO E BANCO DE DADOS",
    ])
    with sub_tabs[0]:
        modo = st.radio("Visualização", ["CONSOLIDADO", "PRODUCAO", "LEVANTAMENTO"], horizontal=True, key=f"sm_{cod}")
        base = kpi.montar_gestao_semanal(cod, modo=modo)
        if not base.get("loaded"):
            st.warning("Sem dados registrados para este projeto.")
        else:
            sems = base["semanas_disponiveis"]
            sel_lbl = st.selectbox("Semana (Quinta a Quarta)", [s["label"] for s in sems], key=f"ss_{cod}")
            sel_qui = next(s["qui"] for s in sems if s["label"] == sel_lbl)
            data = kpi.montar_gestao_semanal(cod, semana_qui_iso=sel_qui, modo=modo)
            k = data["bloco"]["kpis"]
            st.markdown(
                f'<div class="kpi-grid">'
                f'<div class="kpi-card"><div class="k-lbl">Total de Atividades da Semana</div><div class="k-val">{_fmt_int(k["tot_entregas"])} Entregas</div><div class="k-sub">{k["atuantes"]} Colaboradores Atuantes ({_fmt_dec(k["pct_atuantes"],1)}%)</div></div>'
                f'<div class="kpi-card"><div class="k-lbl">Aproveitamento Geral</div><div class="k-val">{_fmt_dec(k["aprov_geral"],1)}%</div><div class="k-sub">Média vs Meta Semanal</div></div>'
                f'<div class="kpi-card"><div class="k-lbl">Item / Disciplina Líder</div><div class="k-val" style="font-size:1.1rem;">{html.escape(str(k["lider_nome"]))}</div><div class="k-sub">{_fmt_dec(k["lider_pct"],1)}% do total da semana</div></div>'
                f'<div class="kpi-card"><div class="k-lbl">Volume Total de Produção</div><div class="k-val" style="font-size:1.18rem;">{_fmt_int(k["vol_proj"])} Proj. • {_fmt_int(k["vol_postes"])} Postes</div><div class="k-sub">SMC: {_fmt_int(k["smc_proj"])} Proj. • {_fmt_int(k["smc_ucs"])} UCs</div></div>'
                f'</div>'
                f'<div class="charts-2col">{_build_distribuicao_html(data["bloco"]["distribuicao"])}'
                f'<div style="display:flex; flex-direction:column; gap:14px;">'
                f'<div class="chart-card"><div class="chart-title">Aproveitamento Diário de Atividades (Qui a Qua)</div>{_build_line_svg(data["serie_diaria"], data["feriados_semana"])}</div>'
                f'<div class="chart-card"><div class="chart-title">Aproveitamento vs Meta Diária do Contrato</div>{_build_metas_svg(data["bloco"]["metas_vs_real"])}</div>'
                f'</div></div>'
                f'<div class="sec-title">📋 Matriz Semanal Completa — Todos os Colaboradores ({data["semana_selecionada"]["label"]})</div>'
                f'{_build_matriz_semanal_html(data)}',
                unsafe_allow_html=True,
            )
    with sub_tabs[1]:
        data0 = kpi.montar_aproveitamento_individual(cod)
        if not data0.get("loaded"):
            st.info("Sem colaboradores ou dados cadastrados.")
        else:
            colab = st.selectbox("Selecione o Colaborador", [c["nome"] for c in data0["colaboradores"]], key=f"ic_{cod}")
            data = kpi.montar_aproveitamento_individual(cod, colaborador=colab, tipo_filtro="7d")
            f = data["ficha"]
            st.markdown(
                f'<div class="ficha-card"><div style="font-size:1.1rem; font-weight:800;">👤 {html.escape(f["nome"])}</div>'
                f'<div class="ficha-info"><span><strong>📞 Telefone:</strong> {html.escape(f["telefone"])}</span>'
                f'<span><strong>💼 Função:</strong> {html.escape(f["funcao"])}</span>'
                f'<span><strong>🏷️ Disciplina:</strong> <span class="pill pill-{f["disciplina"]}">{html.escape(f["disciplina"])}</span></span>'
                f'<span><strong>📁 Projeto:</strong> {cfg["nome"]}</span></div></div>'
                f'<div class="ind-bar"><span>{html.escape(f["nome"])}</span>'
                f'<span>Dias c/ Produção: {data["dias_prod"]} | Dias c/ Levantamento: {data["dias_lev"]}</span></div>'
                f'{_build_tabela_picos_html(data["picos"], True)}',
                unsafe_allow_html=True,
            )
            with st.form(f"fc_{cod}"):
                dt_c = st.date_input("Data da Conversa", value=date.today())
                txt_c = st.text_area("Justificativa / Alinhamento")
                if st.form_submit_button("💾 Salvar Conversa", type="primary") and txt_c.strip():
                    conn = kpi.get_conn()
                    cur = conn.cursor()
                    cur.execute(
                        "INSERT INTO conversas_kpi (projeto, colaborador, data_conversa, anotacao, registrado_por, registrado_em) VALUES (?, ?, ?, ?, ?, ?)",
                        (cod, colab, dt_c.strftime("%Y-%m-%d"), txt_c.strip(), user["nome_completo"], datetime.now().strftime("%d/%m/%Y %H:%M:%S")),
                    )
                    conn.commit()
                    conn.close()
                    st.rerun()
            for cv in data.get("conversas", []):
                st.markdown(
                    f'<div class="conv-card"><div class="conv-meta">📅 {cv["data_conversa"]} | {html.escape(cv["registrado_por"])} ({cv["registrado_em"]})</div>'
                    f'<div>{html.escape(cv["anotacao"])}</div></div>',
                    unsafe_allow_html=True,
                )
    with sub_tabs[2]:
        df_g = kpi.carregar_df_projeto(cod)
        if df_g.empty:
            st.info("Sem atividades.")
        else:
            st.dataframe(
                df_g.groupby(["disciplina", "item_contrato"], as_index=False).agg(
                    Registros=("id", "count"), Projetos=("qtd_projetos", "sum"), Postes=("qtd_postes", "sum"), UCs=("qtd_ucs", "sum")
                ),
                use_container_width=True,
                hide_index=True,
            )
    with sub_tabs[3]:
        _render_panorama(cod, "CONSOLIDADO")
    with sub_tabs[4]:
        base_files = st.file_uploader("Arquivos Base (.xlsx, .xlsm, .csv)", type=["xlsx", "xlsm", "csv"], accept_multiple_files=True, key=f"ub_{cod}")
        c1, c2 = st.columns(2)
        with c1:
            if st.button("🚀 Processar e Gravar", type="primary", key=f"bp_{cod}"):
                regs = []
                with tempfile.TemporaryDirectory() as td:
                    for bf in base_files or []:
                        p_tmp = os.path.join(td, bf.name)
                        with open(p_tmp, "wb") as out:
                            out.write(bf.getbuffer())
                        regs.extend(kpi._ler_planilha_generica(p_tmp, cod))
                if not regs:
                    regs = kpi._gerar_dados_simulados(cod)
                n = kpi.salvar_lote_atividades(cod, regs, limpar_projeto=True)
                st.success(f"✅ {n} registro(s) gravado(s).")
                st.rerun()
        with c2:
            if st.button("🧪 Simular Extração", key=f"bs_{cod}"):
                regs = kpi._gerar_dados_simulados(cod)
                n = kpi.salvar_lote_atividades(cod, regs, limpar_projeto=True)
                st.success(f"✅ {n} registro(s) simulados gravados.")
                st.rerun()

st.markdown("</div>", unsafe_allow_html=True)
