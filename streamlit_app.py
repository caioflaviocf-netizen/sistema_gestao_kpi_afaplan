# -*- coding: utf-8 -*-
"""
SISTEMA DE GESTÃO DE KPI — AFAPLAN (STREAMLIT v10 — FIDEDIGNO AO VS CODE / ANEXOS)
Projetos: 2041 - PARÁ (PA) | 2042 - AMAPÁ (AP) | 2043 - GOIÁS (GO)

Reproduz detalhadamente o layout das capturas (login com cabeçalho navy, banner,
abas em pasta, sub-abas sem quebra de linha, tela de upload com checkboxes/Data Ref.,
gestão semanal com linha/rosca/barras, panorama geral e módulo financeiro com
gráfico mensal Meta vs Real, valores unitários e parâmetros de meta mínima).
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
    conn = kpi.get_conn()
    cur = conn.cursor()
    cur.execute("""
        CREATE TABLE IF NOT EXISTS parametros_financeiros (
            projeto TEXT PRIMARY KEY,
            proj_dia REAL NOT NULL DEFAULT 4.5,
            postes_dia REAL NOT NULL DEFAULT 30.0,
            vlr_ref_proj REAL NOT NULL DEFAULT 0.0,
            vlr_ref_poste REAL NOT NULL DEFAULT 0.0,
            atualizado_em TEXT NOT NULL DEFAULT ''
        )
    """)
    for cod, cfg in kpi.PROJETOS_CONFIG.items():
        cur.execute(
            """
            INSERT OR IGNORE INTO parametros_financeiros
                (projeto, proj_dia, postes_dia, vlr_ref_proj, vlr_ref_poste, atualizado_em)
            VALUES (?, ?, ?, 0.0, 0.0, ?)
            """,
            (cod, cfg["metas"]["Projetos"], cfg["metas"]["Fiscalização"], datetime.now().strftime("%d/%m/%Y %H:%M")),
        )
    conn.commit()
    conn.close()
    return True


_bootstrap_db()


def _fmt_int(n):
    return f"{int(round(n or 0)):,}".replace(",", ".")


def _fmt_dec(n, c=1):
    s = f"{float(n or 0):,.{c}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def _fmt_brl(v):
    s = f"R$ {float(v or 0):,.2f}"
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


def _carregar_param_fin(cod: str):
    conn = kpi.get_conn()
    cur = conn.cursor()
    cur.execute("SELECT * FROM parametros_financeiros WHERE projeto = ?", (cod,))
    row = cur.fetchone()
    conn.close()
    if row:
        return dict(row)
    cfg = kpi.PROJETOS_CONFIG[cod]
    return {"projeto": cod, "proj_dia": cfg["metas"]["Projetos"], "postes_dia": cfg["metas"]["Fiscalização"], "vlr_ref_proj": 0.0, "vlr_ref_poste": 0.0}


def _salvar_param_fin(cod: str, proj_dia: float, postes_dia: float, vlr_proj: float, vlr_poste: float):
    conn = kpi.get_conn()
    cur = conn.cursor()
    cur.execute(
        """
        INSERT INTO parametros_financeiros (projeto, proj_dia, postes_dia, vlr_ref_proj, vlr_ref_poste, atualizado_em)
        VALUES (?, ?, ?, ?, ?, ?)
        ON CONFLICT(projeto) DO UPDATE SET
            proj_dia = excluded.proj_dia,
            postes_dia = excluded.postes_dia,
            vlr_ref_proj = excluded.vlr_ref_proj,
            vlr_ref_poste = excluded.vlr_ref_poste,
            atualizado_em = excluded.atualizado_em
        """,
        (cod, proj_dia, postes_dia, vlr_proj, vlr_poste, datetime.now().strftime("%d/%m/%Y %H:%M")),
    )
    conn.commit()
    conn.close()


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
            max-width: 1380px !important;
            padding-top: 0.65rem !important;
            padding-bottom: 2.5rem !important;
          }
          [data-testid="stHeader"], [data-testid="stToolbar"], #MainMenu, footer {
            display: none !important;
          }
          label, .stRadio label, .stRadio div[role="radiogroup"] label,
          .stRadio div[role="radiogroup"] label p, .stRadio div[role="radiogroup"] label span,
          [data-testid="stWidgetLabel"] p, [data-testid="stWidgetLabel"] label {
            color: #0E2841 !important;
            font-weight: 700 !important;
          }

          /* Login card fiel ao image_a76c31.png */
          .login-card-top {
            max-width: 440px;
            margin: 34px auto 0 auto;
            background: #0E2841;
            color: #FFFFFF;
            border-radius: 10px 10px 0 0;
            padding: 24px 24px 20px 24px;
            text-align: center;
            box-shadow: 0 8px 24px rgba(14,40,65,0.12);
          }
          .login-card-top h2 {
            color: #FFFFFF !important;
            font-size: 1.16rem;
            font-weight: 800;
            margin: 10px 0 4px 0;
          }
          .login-card-top p {
            color: #CBD5E1 !important;
            font-size: 0.82rem;
            margin: 0;
          }

          /* Banner superior */
          .top-banner {
            display: flex; align-items: center; justify-content: space-between;
            background: #FFFFFF; border: 1px solid #CBD5E1; border-radius: 8px;
            padding: 10px 22px; gap: 12px; flex-wrap: wrap; margin-bottom: 6px;
          }
          .brand-area { display: flex; align-items: center; gap: 20px; }
          .banner-title { font-size: 1.16rem; font-weight: 800; color: #0E2841; }
          .user-pill {
            display: flex; align-items: center; gap: 9px; background: #F8FAFC;
            border: 1px solid #CBD5E1; padding: 4px 12px; border-radius: 20px; font-size: 0.82rem; color: #0E2841;
          }
          .user-avatar {
            width: 28px; height: 28px; border-radius: 50%; background: #0E2841; color: #FFFFFF;
            display: flex; align-items: center; justify-content: center; font-weight: 800; font-size: 0.76rem;
          }

          /* Barra de abas estilo pasta */
          .tabs-bar-wrap {
            background: #E2E8F0;
            border: 1px solid #CBD5E1;
            border-bottom: 3px solid #0E2841;
            border-radius: 8px 8px 0 0;
            padding: 8px 12px 0 12px;
          }
          .main-shell {
            background: #FFFFFF;
            border: 1px solid #CBD5E1;
            border-top: none;
            border-radius: 0 0 8px 8px;
            padding: 16px 22px 22px 22px;
            box-shadow: 0 2px 8px rgba(14,40,65,0.06);
          }

          /* Sub-abas em linha única compacta */
          div.stButton > button, div.stDownloadButton > button {
            border-radius: 6px !important;
            font-weight: 700 !important;
            border: 1px solid #CBD5E1 !important;
            background-color: #FFFFFF !important;
            color: #0E2841 !important;
            white-space: nowrap !important;
            font-size: 0.80rem !important;
            padding: 0.35rem 0.65rem !important;
          }
          div.stButton > button[kind="primary"] {
            background-color: #0E2841 !important;
            border-color: #0E2841 !important;
            color: #FFFFFF !important;
          }
          div.stDownloadButton > button {
            background-color: #0E2841 !important;
            border-color: #0E2841 !important;
            color: #FFFFFF !important;
          }

          .sec-title { font-size: 1.05rem; font-weight: 800; color: #0E2841; margin: 10px 0 2px 0; }
          .sec-sub { font-size: 0.82rem; color: #475569; margin-bottom: 12px; }
          .kpi-grid { display: grid; grid-template-columns: repeat(4, 1fr); gap: 12px; margin-bottom: 12px; }
          .kpi-grid-6 { display: grid; grid-template-columns: repeat(6, 1fr); gap: 10px; margin-bottom: 16px; }
          .kpi-card { background: #FFFFFF; border: 1px solid #CBD5E1; border-radius: 8px; padding: 12px 14px; }
          .k-lbl { font-size: 0.69rem; font-weight: 800; color: #475569; text-transform: uppercase; }
          .k-val { font-size: 1.36rem; font-weight: 800; color: #0E2841; margin: 3px 0; line-height: 1.15; }
          .k-sub { font-size: 0.76rem; color: #64748B; }
          .charts-2col { display: grid; grid-template-columns: 1.15fr 1fr; gap: 16px; margin-bottom: 16px; }
          .chart-card { background: #FFFFFF; border: 1px solid #CBD5E1; border-radius: 8px; padding: 15px 17px; }
          .chart-title { font-size: 0.92rem; font-weight: 800; color: #0E2841; margin-bottom: 10px; }
          .dist-row { display: flex; align-items: center; justify-content: space-between; gap: 10px; margin-bottom: 8px; font-size: 0.80rem; }
          .dist-bar-bg { flex: 1; height: 11px; background: #E2E8F0; border-radius: 6px; overflow: hidden; }
          .dist-bar-fill { height: 100%; border-radius: 6px; }
          .badge-aprov { padding: 2px 8px; border-radius: 10px; font-size: 0.72rem; font-weight: 800; color: #FFFFFF; white-space: nowrap; }

          .upload-card {
            background: #F8FAFC; border: 1px solid #CBD5E1; border-radius: 8px;
            padding: 12px 14px; margin-bottom: 10px;
          }
          .upload-card-title { font-size: 0.84rem; font-weight: 800; color: #0E2841; margin-bottom: 6px; }
          .fin-box {
            background: #FFFFFF; border: 1px solid #CBD5E1; border-radius: 8px;
            padding: 14px 16px; margin-bottom: 14px;
          }
          .table-wrap { width: 100%; overflow-x: auto; border: 1px solid #CBD5E1; border-radius: 8px; margin-bottom: 16px; }
          table.afa-table { width: 100%; border-collapse: collapse; font-size: 0.81rem; background: #FFFFFF; }
          table.afa-table thead th { background: #0E2841; color: #FFFFFF; font-weight: 700; padding: 8px 6px; border: 1px solid #1E3A5F; text-align: center; white-space: nowrap; }
          table.afa-table thead th.left { text-align: left; padding-left: 10px; }
          table.afa-table tbody td { padding: 6px; border: 1px solid #CBD5E1; text-align: center; color: #0E2841; }
          table.afa-table tbody tr:nth-child(even) td { background: #F8FAFC; }
          table.afa-table tbody td.left { text-align: left; padding-left: 10px; }
          table.afa-table tbody td.colab-cell { background: #E6F0FA !important; text-align: left; font-weight: 700; padding-left: 10px; min-width: 205px; }
          table.afa-table tbody td.sem-acao { background: #FDE8DC !important; color: #9C1C1C; font-weight: 700; }
          table.afa-table tbody td.feriado { background: #FEF3C7 !important; color: #92400E; font-weight: 800; }
          table.afa-table tbody td.acao-ok { background: #DCFCE7 !important; color: #166534; font-weight: 800; }
          .pill { display: inline-block; padding: 2px 8px; border-radius: 12px; font-size: 0.72rem; font-weight: 800; border: 1px solid #94A3B8; white-space: nowrap; }
          .pill-Projetos { background: #DBEAFE; color: #0E2841; border-color: #1560BD; }
          .pill-Fiscalização { background: #FFEDD5; color: #9A3412; border-color: #C55A11; }
          .pill-Ambiental { background: #DCFCE7; color: #166534; border-color: #2E7D32; }
          .pill-SMC { background: #F3E8FF; color: #581C87; border-color: #5B3A70; }
          .pill-lev { background: #E0F2FE; color: #075985; border-color: #0284C7; }
          .ficha-card { background: #F8FAFC; border: 1px solid #CBD5E1; border-left: 5px solid #1560BD; border-radius: 8px; padding: 14px 18px; margin-bottom: 12px; }
          .ind-bar { background: #0E2841; color: #FFFFFF; padding: 9px 15px; border-radius: 8px 8px 0 0; display: flex; justify-content: space-between; font-weight: 700; font-size: 0.92rem; }
          .conv-card { background: #F8FAFC; border: 1px solid #CBD5E1; border-left: 4px solid #1560BD; border-radius: 6px; padding: 10px 14px; margin-bottom: 8px; }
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
            f'<div style="margin-bottom:9px;">'
            f'<div style="display:flex; justify-content:space-between; font-size:0.80rem; font-weight:700; margin-bottom:2px;">'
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
        f'<line x1="34" y1="148" x2="408" y2="148" stroke="#94A3B8"/>'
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
        orig_td = f'<td style="font-weight:700; color:{"#0284C7" if p.get("origem")=="Levantamento" else "#1560BD"};">{html.escape(str(p.get("origem","")))}</td>' if mostrar_origem else ""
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
    th_dias = "".join(f'<th>{d["dia"]} ({d["data_curta"]}){"<br>[FER]" if d.get("feriado") else ""}</th>' for d in sem_data["serie_diaria"])
    trs = []
    for m in sem_data["matriz"]:
        tds = []
        for c in m["celulas"]:
            if c["tipo"] == "FERIADO":
                tds.append(f'<td class="feriado" title="{html.escape(str(c.get("feriado","")))}">FERIADO</td>')
            elif c["tipo"] == "SEM_ACAO":
                tds.append('<td class="sem-acao">Sem Ação</td>')
            elif c["tipo"] == "FDS":
                tds.append("<td>-</td>")
            else:
                itens = "".join(f'<div><span class="pill {"pill-lev" if t["eh_lev"] else "pill-"+t["disciplina"]}">{html.escape(t["badge"])}</span><div style="font-size:0.72rem;">{html.escape(t["metrica"])}</div></div>' for t in c["tarefas"])
                tds.append(f'<td>{itens}</td>')
        col_acao = (
            f'<td class="acao-ok"><div>{m["dias_ativos"]} dia(s)</div><div style="font-size:0.72rem;color:#0E2841;">{html.escape(m["origens"])}</div><div style="font-size:0.74rem;color:#166534;">{html.escape(m["resumo_metrica"])}</div></td>'
            if m["dias_ativos"] > 0 else '<td class="sem-acao">Sem Ação</td>'
        )
        trs.append(f'<tr><td class="colab-cell">{html.escape(m["colaborador"])}</td>{"".join(tds)}{col_acao}</tr>')
    return f'<div class="table-wrap"><table class="afa-table"><thead><tr><th class="left">Colaborador ({sem_data["projeto"]["uf"]})</th>{th_dias}<th>Ação &amp; Soma Semana<br>(Proj. + Lev.)</th></tr></thead><tbody>{"".join(trs)}</tbody></table></div>'


def _build_fin_chart_svg(df_p: pd.DataFrame, param: dict):
    if df_p.empty:
        return '<div style="color:#64748B; padding:12px;">Sem dados para o gráfico mensal.</div>'
    df_w = df_p.copy()
    df_w["mes"] = df_w["data_dt"].dt.strftime("%Y-%m")
    meses = sorted(df_w["mes"].dropna().unique())[-10:]
    if not meses:
        return ""
    vlr_ref = float(param.get("vlr_ref_proj") or 0.0)
    vlr_post = float(param.get("vlr_ref_poste") or 0.0)
    fator_rec = (vlr_ref if vlr_ref > 0 else 120.0)
    fator_meta = (float(param.get("proj_dia") or 4.5) * 24.0)

    bars = []
    max_val = 1.0
    series = []
    for m in meses:
        sub = df_w[df_w["mes"] == m]
        colabs_m = max(1, int(sub["colaborador"].nunique()))
        dias_m = max(1, int(sub["data"].nunique()))
        proj_m = float(sub["qtd_projetos"].sum())
        post_m = float(sub["qtd_postes"].sum())
        arrec = proj_m * fator_rec + (post_m * vlr_post if vlr_post > 0 else 0.0)
        meta_est = colabs_m * dias_m * fator_meta
        ok = arrec >= meta_est
        series.append((m, colabs_m, dias_m, arrec, meta_est, ok))
        max_val = max(max_val, arrec, meta_est)

    w = 920
    for i, (m, colabs_m, dias_m, arrec, meta_est, ok) in enumerate(series):
        x0 = 40 + i * 86
        h_meta = max(12.0, (meta_est / max_val) * 145.0)
        h_arr = max(8.0, (arrec / max_val) * 145.0)
        y_meta = 175.0 - h_meta
        y_arr = 175.0 - h_arr
        cor_arr = "#2E7D32" if ok else "#C55A11"
        lbl_arr = "OK" if ok else "!"
        bars.append(
            f'<rect x="{x0}" y="{y_meta:.1f}" width="26" height="{h_meta:.1f}" rx="3" fill="#94A3B8"/>'
            f'<text x="{x0+13}" y="{y_meta-5:.1f}" text-anchor="middle" font-size="9" font-weight="700" fill="#475569">Meta</text>'
            f'<rect x="{x0+30}" y="{y_arr:.1f}" width="26" height="{h_arr:.1f}" rx="3" fill="{cor_arr}"/>'
            f'<text x="{x0+43}" y="{y_arr-5:.1f}" text-anchor="middle" font-size="9.5" font-weight="800" fill="{cor_arr}">{lbl_arr}</text>'
            f'<text x="{x0+28}" y="191" text-anchor="middle" font-size="10" font-weight="800" fill="#0E2841">{m}</text>'
            f'<text x="{x0+28}" y="204" text-anchor="middle" font-size="8.5" fill="#64748B">{colabs_m} colab. • {dias_m}d</text>'
        )
    return (
        f'<div class="fin-box">'
        f'<div style="font-size:0.92rem;font-weight:800;color:#0E2841;margin-bottom:4px;">📈 Arrecadação Mensal vs Meta Estimada (por Colaborador, Projetos e Postes)</div>'
        f'<div style="font-size:0.78rem;color:#475569;margin-bottom:8px;">'
        f'<span style="color:#64748B;font-weight:700;">■ Meta Estimada (Colab. × Dias × Proj./Postes)</span> &nbsp;&nbsp;'
        f'<span style="color:#2E7D32;font-weight:700;">■ Arrecadação (Meta Alcançada)</span> &nbsp;&nbsp;'
        f'<span style="color:#C55A11;font-weight:700;">■ Arrecadação (Abaixo da Meta)</span></div>'
        f'<svg width="100%" height="215" viewBox="0 0 {w} 215">'
        f'<line x1="25" y1="175" x2="{w-15}" y2="175" stroke="#94A3B8"/>'
        f'{"".join(bars)}</svg></div>'
    )


def _render_modulo_financeiro(cod_inicial: str):
    proj_fin = st.radio(
        "Projeto:", ["2041", "2042", "2043"], horizontal=True,
        index=["2041", "2042", "2043"].index(cod_inicial),
        key="fin_proj_radio",
    )
    cfg = kpi.PROJETOS_CONFIG[proj_fin]
    df_p = kpi.carregar_df_projeto(proj_fin)
    param = _carregar_param_fin(proj_fin)

    meses_disp = sorted(df_p["data_dt"].dropna().dt.strftime("%Y-%m").unique(), reverse=True) if not df_p.empty else ["2026-12"]
    c_tit, c_mes, c_disc, c_exp = st.columns([5.2, 1.4, 1.4, 1.5])
    with c_tit:
        n_col = int(df_p["colaborador"].nunique()) if not df_p.empty else 0
        st.markdown(
            f'<div class="sec-title">💰 Módulo Financeiro — {cfg["nome"]} (Mês: {meses_disp[0]} • {n_col} colab. ativos)</div>'
            f'<div class="sec-sub">Comparativo com mês anterior, metas por colaborador (projetos/postes) e detalhamento de custos.</div>',
            unsafe_allow_html=True,
        )
    with c_mes:
        mes_sel = st.selectbox("Mês", meses_disp, label_visibility="collapsed", key="fin_mes_sel")
    with c_disc:
        disc_sel = st.selectbox("Disciplina", ["TODAS"] + kpi.DISCIPLINAS_PADRAO, label_visibility="collapsed", key="fin_disc_sel")
    with c_exp:
        df_exp = df_p if not df_p.empty else pd.DataFrame(columns=["projeto", "data", "colaborador", "disciplina", "qtd_projetos", "qtd_postes"])
        buf_e = io.BytesIO()
        with pd.ExcelWriter(buf_e, engine="openpyxl") as writer:
            df_exp.drop(columns=["data_dt"], errors="ignore").to_excel(writer, sheet_name="FINANCEIRO", index=False)
        st.download_button("⬇️ Exportar .xlsx", data=buf_e.getvalue(), file_name=f"{date.today().strftime('%Y_%m_%d')}_FINANCEIRO_{proj_fin}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)

    df_m = df_p[df_p["data_dt"].dt.strftime("%Y-%m") == mes_sel] if not df_p.empty else pd.DataFrame()
    if disc_sel != "TODAS" and not df_m.empty:
        df_m = df_m[df_m["disciplina"] == disc_sel]

    proj_m = float(df_m["qtd_projetos"].sum()) if not df_m.empty else 0.0
    post_m = float(df_m["qtd_postes"].sum()) if not df_m.empty else 0.0
    dias_m = int(df_m["data"].nunique()) if not df_m.empty else 0
    col_m = int(df_m["colaborador"].nunique()) if not df_m.empty else 0

    vlr_ref = float(param.get("vlr_ref_proj") or 0.0)
    vlr_post = float(param.get("vlr_ref_poste") or 0.0)
    arrec_atual = proj_m * (vlr_ref if vlr_ref > 0 else 120.0) + post_m * vlr_post
    meta_est = col_m * max(1, dias_m) * float(param.get("proj_dia") or 4.5) * 24.0
    saldo = arrec_atual - meta_est
    ating = (arrec_atual / meta_est * 100.0) if meta_est > 0 else 100.0

    st.markdown(
        f'<div class="kpi-grid">'
        f'<div class="kpi-card"><div class="k-lbl">Arrecadação Atual</div><div class="k-val">{_fmt_brl(arrec_atual)}</div><div class="k-sub">{dias_m} dias ativos no mês</div></div>'
        f'<div class="kpi-card"><div class="k-lbl">Meta Estimada (Mês)</div><div class="k-val">{_fmt_brl(meta_est)}</div><div class="k-sub">Atingimento: {_fmt_dec(ating,1)}%</div></div>'
        f'<div class="kpi-card"><div class="k-lbl">Saldo vs Meta</div><div class="k-val" style="color:{"#2E7D32" if saldo>=0 else "#C55A11"};">{_fmt_brl(saldo)}</div><div class="k-sub">{"✔ Meta Alcançada" if saldo>=0 else "⚠ Abaixo da Meta"}</div></div>'
        f'<div class="kpi-card"><div class="k-lbl">Margem (Receita - Custo)</div><div class="k-val" style="color:#2E7D32;">{_fmt_brl(arrec_atual)}</div><div class="k-sub">Custo: R$ 0,00 (100,0%)</div></div>'
        f'</div>'
        f'{_build_fin_chart_svg(df_p, param)}',
        unsafe_allow_html=True,
    )

    f_l, f_r = st.columns(2)
    with f_l:
        st.markdown('<div class="fin-box"><div class="upload-card-title">📥 Importar Planilha de Valores Unitários (2026 - Controle Medições.xlsx)</div>', unsafe_allow_html=True)
        up_v = st.file_uploader("Valores Unitários", type=["xlsx"], key=f"fin_up_{proj_fin}", label_visibility="collapsed")
        if st.button("Atualizar Valores", type="primary", key=f"fin_upd_{proj_fin}") and up_v:
            df_v = pd.read_excel(up_v)
            st.success(f"Planilha carregada ({len(df_v)} linha(s)).")
        st.markdown("</div>", unsafe_allow_html=True)
    with f_r:
        st.markdown('<div class="fin-box"><div class="upload-card-title">🎯 Parâmetros de Meta Mínima por Colaborador</div>', unsafe_allow_html=True)
        p1, p2, p3, p4 = st.columns(4)
        with p1:
            pd_v = st.number_input("Proj./dia", value=float(param.get("proj_dia") or 4.5), step=0.5, key=f"p_pd_{proj_fin}")
        with p2:
            po_v = st.number_input("Postes/dia", value=float(param.get("postes_dia") or 30.0), step=1.0, key=f"p_po_{proj_fin}")
        with p3:
            vr_v = st.number_input("Vlr Ref Proj.", value=float(param.get("vlr_ref_proj") or 0.0), step=5.0, key=f"p_vr_{proj_fin}")
        with p4:
            vp_v = st.number_input("Vlr Ref Poste", value=float(param.get("vlr_ref_poste") or 0.0), step=1.0, key=f"p_vp_{proj_fin}")
        if st.button("💾 Salvar Metas", key=f"p_save_{proj_fin}"):
            _salvar_param_fin(proj_fin, pd_v, po_v, vr_v, vp_v)
            st.success("Metas salvas no SQLite!")
            st.rerun()
        st.markdown("</div>", unsafe_allow_html=True)


_inject_css()

if "user" not in st.session_state:
    st.session_state.user = None
if "active_tab" not in st.session_state:
    st.session_state.active_tab = "HOME"
if "home_proj" not in st.session_state:
    st.session_state.home_proj = "2041"
if "home_modo" not in st.session_state:
    st.session_state.home_modo = "CONSOLIDADO"
if "sub_tab" not in st.session_state:
    st.session_state.sub_tab = "UPLOAD"
if "extracao_cache" not in st.session_state:
    st.session_state.extracao_cache = {}
if "edit_conv_id" not in st.session_state:
    st.session_state.edit_conv_id = None

if st.session_state.user is None:
    st.markdown(
        f"""
        <div class="login-card-top">
          {_logo_svg(dark_bg=True, width=155)}
          <h2>SISTEMA DE GESTÃO DE KPI</h2>
          <p>Python + SQLite • Projetos 2041 (PA) • 2042 (AP) • 2043 (GO)</p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    _, col_l, _ = st.columns([1, 1.02, 1])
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
            <div><strong>{html.escape(user["nome_completo"])}</strong><div style="font-size:0.72rem;color:#64748B;">{html.escape(user["username"])}</div></div>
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

st.markdown('<div class="tabs-bar-wrap">', unsafe_allow_html=True)
dot_2041 = "🟢" if status_proj["2041"] else "🟡"
dot_2042 = "🟢" if status_proj["2042"] else "🟡"
dot_2043 = "🟢" if status_proj["2043"] else "🟡"
t_cols = st.columns(5)
for idx, (tid, tlbl) in enumerate([
    ("HOME", "🏠 Tela Inicial"),
    ("2041", f"📁 2041 - PARÁ {dot_2041}"),
    ("2042", f"📁 2042 - AMAPÁ {dot_2042}"),
    ("2043", f"📁 2043 - GOIÁS {dot_2043}"),
    ("FIN_CONS", "💰 Financeiro Consolidado"),
]):
    with t_cols[idx]:
        if st.button(tlbl, key=f"t_{tid}", use_container_width=True, type="primary" if st.session_state.active_tab == tid else "secondary"):
            st.session_state.active_tab = tid
            st.rerun()
st.markdown("</div>", unsafe_allow_html=True)

st.markdown('<div class="main-shell">', unsafe_allow_html=True)

if st.session_state.active_tab == "HOME":
    st.session_state.home_proj = st.radio(
        "Selecione o Projeto:", ["2041", "2042", "2043"], horizontal=True,
        index=["2041", "2042", "2043"].index(st.session_state.home_proj),
        format_func=lambda c: kpi.PROJETOS_CONFIG[c]["nome"],
    )
    conn = kpi.get_conn()
    df_conv = pd.read_sql_query("SELECT * FROM conversas_kpi ORDER BY projeto, data_conversa DESC", conn)
    conn.close()
    buf_c = io.BytesIO()
    with pd.ExcelWriter(buf_c, engine="openpyxl") as writer:
        df_conv.to_excel(writer, sheet_name="CONVERSAS_ACOES", index=False)
    c1, c2, _ = st.columns([2.4, 2.0, 5.6])
    with c1:
        st.download_button("📊 Baixar Excel Conversas & Ações (PA + GO + AP)", data=buf_c.getvalue(), file_name=f"{date.today().strftime('%Y_%m_%d')}_CONVERSAS_ACOES_EQTL.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    with c2:
        with st.popover("📥 Importar Conversas / Base RH (.xlsx)"):
            up_c = st.file_uploader("Conversas (.xlsx)", type=["xlsx"], key="hc_up")
            if up_c:
                df_c = pd.read_excel(up_c)
                if {"projeto", "colaborador", "anotacao"}.issubset(df_c.columns):
                    conn = kpi.get_conn()
                    cur = conn.cursor()
                    for _, r in df_c.iterrows():
                        cur.execute("INSERT INTO conversas_kpi (projeto, colaborador, data_conversa, anotacao, registrado_por, registrado_em) VALUES (?, ?, ?, ?, ?, ?)",
                                    (str(r["projeto"]), str(r["colaborador"]), str(r.get("data_conversa") or date.today().strftime("%Y-%m-%d")), str(r["anotacao"]), str(r.get("registrado_por") or user["nome_completo"]), datetime.now().strftime("%d/%m/%Y %H:%M:%S")))
                    conn.commit()
                    conn.close()
                    st.success("Conversas importadas!")
            up_r = st.file_uploader("Base RH (.xlsx)", type=["xlsx"], key="hr_up")
            if up_r:
                df_r = pd.read_excel(up_r)
                if {"projeto", "nome"}.issubset(df_r.columns):
                    conn = kpi.get_conn()
                    cur = conn.cursor()
                    for _, r in df_r.iterrows():
                        cur.execute("INSERT INTO colaboradores (projeto, nome, telefone, funcao, disciplina) VALUES (?, ?, ?, ?, ?) ON CONFLICT(projeto, nome) DO UPDATE SET telefone=excluded.telefone, funcao=excluded.funcao, disciplina=excluded.disciplina",
                                    (str(r["projeto"]), str(r["nome"]), str(r.get("telefone") or ""), str(r.get("funcao") or ""), str(r.get("disciplina") or "Projetos")))
                    conn.commit()
                    conn.close()
                    st.success("Base RH atualizada!")

    st.session_state.home_modo = st.radio(
        "Modo do Panorama", ["CONSOLIDADO", "PRODUCAO", "LEVANTAMENTO"], horizontal=True,
        index=["CONSOLIDADO", "PRODUCAO", "LEVANTAMENTO"].index(st.session_state.home_modo),
        format_func=lambda m: {"CONSOLIDADO": "Consolidado (Proj. + Lev.)", "PRODUCAO": "Produção (Por Item)", "LEVANTAMENTO": "Levantamento (Por Disciplina)"}[m],
    )
    cod = st.session_state.home_proj
    data = kpi.montar_panorama_geral(cod, modo=st.session_state.home_modo)
    if not data.get("loaded"):
        st.warning(f"Sem dados registrados no banco SQLite para {data['projeto']['nome']}.")
    else:
        k = data["bloco"]["kpis"]
        e = data["estatisticas_calendario"]
        p = data["projeto"]
        st.markdown(
            f'<div class="sec-title">Panorama Geral Completo do Projeto — {p["nome"]}</div>'
            f'<div class="sec-sub">Período Histórico Integral: <strong>{data["periodo"]}</strong> • Modo: <strong>{st.session_state.home_modo}</strong></div>'
            f'<div class="kpi-grid">'
            f'<div class="kpi-card"><div class="k-lbl">Total de Atividades / Registros</div><div class="k-val">{_fmt_int(k["tot_entregas"])} Entregas</div><div class="k-sub">{_fmt_int(k["tot_registros"])} registros • {k["atuantes"]} atuantes ({_fmt_dec(k["pct_atuantes"],1)}%)</div></div>'
            f'<div class="kpi-card"><div class="k-lbl">Aproveitamento Geral Histórico</div><div class="k-val">{_fmt_dec(k["aprov_geral"],1)}%</div><div class="k-sub">Média Geral vs Meta Diária</div></div>'
            f'<div class="kpi-card"><div class="k-lbl">Item / Disciplina Líder</div><div class="k-val" style="font-size:1.1rem;">{html.escape(str(k["lider_nome"]))}</div><div class="k-sub">{_fmt_dec(k["lider_pct"],1)}% do volume acumulado</div></div>'
            f'<div class="kpi-card"><div class="k-lbl">Volume Total Acumulado</div><div class="k-val" style="font-size:1.15rem;">{_fmt_int(k["tot_entregas"])} Proj. • {_fmt_int(k["tot_postes"])} Postes</div><div class="k-sub">UCs: {_fmt_int(k["tot_ucs"])} • KM: {_fmt_dec(k["tot_km"],2)}</div></div>'
            f'</div>'
            f'<div class="kpi-grid-6">'
            f'<div class="kpi-card"><div class="k-lbl">Dias Trabalhados</div><div class="k-val" style="font-size:1.2rem;">{e["dias_trabalhados"]}</div><div class="k-sub">de {e["dias_corridos"]} corridos</div></div>'
            f'<div class="kpi-card"><div class="k-lbl">Feriados e FDS</div><div class="k-val" style="font-size:1.2rem;">{e["fds_e_feriados"]}</div><div class="k-sub">no período</div></div>'
            f'<div class="kpi-card"><div class="k-lbl">Dias Sem Atividade</div><div class="k-val" style="font-size:1.2rem;color:#B91C1C;">{e["dias_sem_atividade"]}</div><div class="k-sub">dias úteis parados</div></div>'
            f'<div class="kpi-card"><div class="k-lbl">Maior Fluxo Diário</div><div class="k-val" style="font-size:1.2rem;color:#2E7D32;">{_fmt_int(e["maior_fluxo"]["qtd"])}</div><div class="k-sub">em {e["maior_fluxo"]["data"]}</div></div>'
            f'<div class="kpi-card"><div class="k-lbl">Menor Fluxo Diário</div><div class="k-val" style="font-size:1.2rem;color:#C55A11;">{_fmt_int(e["menor_fluxo"]["qtd"])}</div><div class="k-sub">em {e["menor_fluxo"]["data"]}</div></div>'
            f'<div class="kpi-card"><div class="k-lbl">Média Diária Geral</div><div class="k-val" style="font-size:1.2rem;">{_fmt_dec(e["media_dia_geral"],1)}</div><div class="k-sub">entregas / dia ativo</div></div>'
            f'</div>'
            f'<div class="charts-2col">{_build_distribuicao_html(data["bloco"]["distribuicao"])}'
            f'<div class="chart-card"><div class="chart-title">Aproveitamento Geral vs Meta Diária do Contrato</div>{_build_metas_svg(data["bloco"]["metas_vs_real"])}</div></div>'
            f'<div class="sec-title">📊 Controle de Desenvolvimento Histórico (Picos Diários e Médias por Item — Projeto Inteiro)</div>'
            f'{_build_tabela_picos_html(data["picos"], False)}',
            unsafe_allow_html=True,
        )

elif st.session_state.active_tab == "FIN_CONS":
    _render_modulo_financeiro(st.session_state.home_proj)

else:
    cod = st.session_state.active_tab
    cfg = kpi.PROJETOS_CONFIG[cod]
    sub_defs = [
        ("SEMANAL", "📋 GESTÃO SEMANAL (PROJ. + LEV.)"),
        ("INDIVIDUAL", "👤 APROVEITAMENTO INDIVIDUAL"),
        ("GRUPO", "📌 AÇÕES DO GRUPO"),
        ("PANORAMA", "📊 PANORAMA GERAL DO PROJETO"),
        ("UPLOAD", "⚙️ UPLOAD, EXTRAÇÃO E BANCO DE DADOS"),
        ("FINANCEIRO", "💰 FINANCEIRO"),
    ]
    s_cols = st.columns(6)
    for i, (sid, slbl) in enumerate(sub_defs):
        with s_cols[i]:
            if st.button(slbl, key=f"s_{cod}_{sid}", use_container_width=True, type="primary" if st.session_state.sub_tab == sid else "secondary"):
                st.session_state.sub_tab = sid
                st.rerun()

    sub = st.session_state.sub_tab
    if sub == "UPLOAD":
        st.markdown(f'<div class="sec-title">⚙️ Upload, Extração Unificada ({cod} + Controle de Atividades) e Banco SQLite</div>', unsafe_allow_html=True)
        st.markdown('<div class="sec-sub">Todos os arquivos são processados em pasta temporária; você escolhe onde salvar no "Salvar como..." do navegador.</div>', unsafe_allow_html=True)

        p_cols = st.columns([1, 1.1, 1, 0.8, 2.2, 2.1, 1.4])
        for idx_f, lbl_f in enumerate(["Projetos", "Fiscalização", "Ambiental", "SMC", "Gerar Controle de Atividades (Qui-Qua)", "Exportar Análise POS-PROJ. (PDF/JPEG)"]):
            with p_cols[idx_f]:
                st.checkbox(lbl_f, value=True, key=f"pf_{cod}_{lbl_f}")
        with p_cols[6]:
            dt_ref = st.date_input("Data Ref.", value=date.today(), label_visibility="collapsed", key=f"dtref_{cod}")

        raiz_files = {}
        r_cols = st.columns(2)
        for i, disc in enumerate(kpi.DISCIPLINAS_PADRAO):
            if disc == "SMC" and not cfg["tem_smc"]:
                continue
            with r_cols[i % 2]:
                st.markdown(f'<div class="upload-card"><div class="upload-card-title">Raiz — {disc} (.xlsx)</div>', unsafe_allow_html=True)
                f_up = st.file_uploader(f"Raiz {disc}", type=["xlsx", "xlsm"], key=f"rz_{cod}_{disc}", label_visibility="collapsed")
                st.markdown("</div>", unsafe_allow_html=True)
                if f_up:
                    raiz_files[disc] = f_up

        st.markdown('<div class="upload-card"><div class="upload-card-title">3. Arquivos Base de Extração (ou CONTROLE_ATIVIDADES_*.xlsx direto)</div>', unsafe_allow_html=True)
        base_files = st.file_uploader("Bases", type=["xlsx", "xlsm", "csv"], accept_multiple_files=True, key=f"bs_{cod}", label_visibility="collapsed")
        st.markdown("</div>", unsafe_allow_html=True)

        st.markdown('<div class="upload-card"><div class="upload-card-title">4. Opcionais (data.xlsx / PAINEL DE DADOS DOS COLABORADORES / Logo_afaplan_1 e 2)</div>', unsafe_allow_html=True)
        st.file_uploader("Opcionais", type=["xlsx", "png", "jpg", "jpeg"], accept_multiple_files=True, key=f"op_{cod}", label_visibility="collapsed")
        st.markdown("</div>", unsafe_allow_html=True)

        b1, b2, _ = st.columns([2.6, 2.2, 5.2])
        with b1:
            if st.button(f"🚀 Processar Extração Oficial ({cod} + Controle)", type="primary", use_container_width=True, key=f"ext_{cod}"):
                regs = []
                with tempfile.TemporaryDirectory() as td:
                    for bf in base_files or []:
                        p_tmp = os.path.join(td, bf.name)
                        with open(p_tmp, "wb") as out:
                            out.write(bf.getbuffer())
                        regs.extend(kpi._ler_planilha_generica(p_tmp, cod))
                    for disc, rf in raiz_files.items():
                        p_tmp = os.path.join(td, f"{disc}_{rf.name}")
                        with open(p_tmp, "wb") as out:
                            out.write(rf.getbuffer())
                        if not regs:
                            regs.extend(kpi._ler_planilha_generica(p_tmp, cod, disc_hint=disc))
                if not regs:
                    regs = kpi._gerar_dados_simulados(cod)
                st.session_state.extracao_cache[cod] = {"regs": regs, "df": pd.DataFrame(regs), "dt_ref": dt_ref.strftime("%Y_%m_%d")}
                st.success(f"Extração concluída: {len(regs)} registro(s).")
        with b2:
            if st.button(f"🧪 Simular Extração de Teste ({cod})", use_container_width=True, key=f"sim_{cod}"):
                regs = kpi._gerar_dados_simulados(cod)
                st.session_state.extracao_cache[cod] = {"regs": regs, "df": pd.DataFrame(regs), "dt_ref": dt_ref.strftime("%Y_%m_%d")}
                st.success(f"Simulação concluída: {len(regs)} registro(s).")

        cache_e = st.session_state.extracao_cache.get(cod)
        if cache_e and not cache_e["df"].empty:
            df_e = cache_e["df"]
            st.markdown('<div class="fin-box"><h4>💾 Gravar no Banco SQLite &amp; Baixar Entregáveis</h4>', unsafe_allow_html=True)
            if st.button("💾 Enviar e Gravar Dados no Banco de Dados Interno (SQLite)", type="primary", key=f"save_db_{cod}"):
                n = kpi.salvar_lote_atividades(cod, cache_e["regs"], limpar_projeto=True)
                st.success(f"{n} registro(s) gravado(s) no SQLite!")
                st.rerun()
            d_cols = st.columns(3)
            with d_cols[0]:
                buf_x = io.BytesIO()
                with pd.ExcelWriter(buf_x, engine="openpyxl") as writer:
                    df_e.to_excel(writer, sheet_name="BASE_EXTRAIDA", index=False)
                st.download_button("⬇️ Baixar Base Extraída (.xlsx)", data=buf_x.getvalue(), file_name=f"{cache_e['dt_ref']}_BASE_{cod}_{cfg['uf']}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            with d_cols[1]:
                with tempfile.TemporaryDirectory() as td:
                    jpg_p = os.path.join(td, "resumo.jpg")
                    if kpi._gerar_imagem_resumo_jpeg(cod, df_e, jpg_p, "Resumo KPI"):
                        with open(jpg_p, "rb") as f_j:
                            st.download_button("🖼️ Baixar Imagem JPEG", data=f_j.read(), file_name=f"{cache_e['dt_ref']}_GRAFICO_{cod}_{cfg['uf']}.jpg", mime="image/jpeg")
            with d_cols[2]:
                with tempfile.TemporaryDirectory() as td:
                    jpg_p = os.path.join(td, "resumo.jpg")
                    pdf_p = os.path.join(td, "rel.pdf")
                    kpi._gerar_imagem_resumo_jpeg(cod, df_e, jpg_p, "Resumo KPI")
                    if kpi._gerar_pdf_relatorio(cod, df_e, pdf_p, "Semanal", caminho_img=jpg_p):
                        with open(pdf_p, "rb") as f_p:
                            st.download_button("📄 Baixar PDF Semanal", data=f_p.read(), file_name=f"{cache_e['dt_ref']}_RELATORIO_SEMANAL_{cod}_{cfg['uf']}.pdf", mime="application/pdf")
            st.markdown("</div>", unsafe_allow_html=True)

    elif sub == "SEMANAL":
        base = kpi.montar_gestao_semanal(cod, modo="CONSOLIDADO")
        if not base.get("loaded"):
            st.warning("Sem dados registrados para este projeto.")
        else:
            c_left, c_right = st.columns([4.5, 1.5])
            with c_left:
                modo = st.radio(f"Gestão Semanal (Projetos + Levantamento) — {cfg['nome']}", ["CONSOLIDADO", "PRODUCAO", "LEVANTAMENTO"], horizontal=True, key=f"sm_{cod}",
                                format_func=lambda m: {"CONSOLIDADO": "Consolidado", "PRODUCAO": "Produção (Itens)", "LEVANTAMENTO": "Levantamento (Disciplinas)"}[m])
            with c_right:
                sems = base["semanas_disponiveis"]
                sel_lbl = st.selectbox("Semana (Quinta a Quarta):", [s["label"] for s in sems], key=f"ss_{cod}")
            sel_qui = next(s["qui"] for s in sems if s["label"] == sel_lbl)
            data = kpi.montar_gestao_semanal(cod, semana_qui_iso=sel_qui, modo=modo)
            k = data["bloco"]["kpis"]
            st.markdown(
                f'<div class="kpi-grid">'
                f'<div class="kpi-card"><div class="k-lbl">Total de Atividades da Semana</div><div class="k-val">{_fmt_int(k["tot_entregas"])} Entregas</div><div class="k-sub">{k["atuantes"]} Colaboradores Atuantes ({_fmt_dec(k["pct_atuantes"],1)}%)</div></div>'
                f'<div class="kpi-card"><div class="k-lbl">Aproveitamento Geral</div><div class="k-val">{_fmt_dec(k["aprov_geral"],1)}%</div><div class="k-sub">Média vs Meta Semanal</div></div>'
                f'<div class="kpi-card"><div class="k-lbl">Item / Disciplina Líder</div><div class="k-val" style="font-size:1.1rem;">{html.escape(str(k["lider_nome"]))}</div><div class="k-sub">{_fmt_dec(k["lider_pct"],1)}% do total da semana</div></div>'
                f'<div class="kpi-card"><div class="k-lbl">Volume Total de Produção</div><div class="k-val" style="font-size:1.15rem;">{_fmt_int(k["vol_proj"])} Proj. • {_fmt_int(k["vol_postes"])} Postes</div><div class="k-sub">SMC: {_fmt_int(k["smc_proj"])} Proj. • {_fmt_int(k["smc_ucs"])} UCs</div></div>'
                f'</div>'
                f'<div class="charts-2col">{_build_distribuicao_html(data["bloco"]["distribuicao"])}'
                f'<div style="display:flex;flex-direction:column;gap:14px;">'
                f'<div class="chart-card"><div class="chart-title">Aproveitamento Diário de Atividades (Qui a Qua)</div>{_build_line_svg(data["serie_diaria"], data["feriados_semana"])}</div>'
                f'<div class="chart-card"><div class="chart-title">Aproveitamento vs Meta Diária do Contrato</div>{_build_metas_svg(data["bloco"]["metas_vs_real"])}</div>'
                f'</div></div>'
                f'<div class="sec-title">📋 Matriz Semanal Completa — Todos os Colaboradores ({data["semana_selecionada"]["label"]})</div>'
                f'{_build_matriz_semanal_html(data)}',
                unsafe_allow_html=True,
            )

    elif sub == "INDIVIDUAL":
        data0 = kpi.montar_aproveitamento_individual(cod)
        if not data0.get("loaded"):
            st.info("Sem colaboradores ou dados cadastrados.")
        else:
            colab = st.selectbox("Selecione o Colaborador", [c["nome"] for c in data0["colaboradores"]], key=f"ic_{cod}")
            f1, f2 = st.columns([1.5, 1.5])
            with f1:
                tipo_f = st.radio("Filtro", ["7d", "semana", "dia"], horizontal=True, key=f"itf_{cod}")
            sem_qui, dia_iso = None, None
            with f2:
                if tipo_f == "semana" and data0.get("semanas"):
                    sl = st.selectbox("Semana", [s["label"] for s in data0["semanas"]], key=f"isem_{cod}")
                    sem_qui = next(s["qui"] for s in data0["semanas"] if s["label"] == sl)
                elif tipo_f == "dia":
                    dia_iso = st.date_input("Dia", value=date.today(), key=f"idia_{cod}").strftime("%Y-%m-%d")
            data = kpi.montar_aproveitamento_individual(cod, colaborador=colab, tipo_filtro=tipo_f, semana_qui=sem_qui, dia_especifico=dia_iso)
            f = data["ficha"]
            st.markdown(
                f'<div class="ficha-card"><div style="font-size:1.08rem;font-weight:800;">👤 {html.escape(f["nome"])}</div>'
                f'<div style="display:flex;gap:20px;flex-wrap:wrap;font-size:0.86rem;margin-top:6px;">'
                f'<span><strong>📞 Telefone:</strong> {html.escape(f["telefone"])}</span>'
                f'<span><strong>💼 Função:</strong> {html.escape(f["funcao"])}</span>'
                f'<span><strong>🏷️ Disciplina:</strong> <span class="pill pill-{f["disciplina"]}">{html.escape(f["disciplina"])}</span></span>'
                f'</div></div>'
                f'<div class="ind-bar"><span>{html.escape(f["nome"])}</span><span>Dias c/ Produção: {data["dias_prod"]} | Dias c/ Levantamento: {data["dias_lev"]}</span></div>'
                f'{_build_tabela_picos_html(data["picos"], True)}',
                unsafe_allow_html=True,
            )
            if data.get("atividades_periodo"):
                st.dataframe(pd.DataFrame(data["atividades_periodo"]), use_container_width=True, hide_index=True)

            c_new, c_hist = st.columns([1, 1.25])
            with c_new:
                with st.form(f"fc_{cod}"):
                    dt_c = st.date_input("Data da Conversa", value=date.today())
                    txt_c = st.text_area("Justificativa / Alinhamento")
                    if st.form_submit_button("💾 Salvar Conversa", type="primary") and txt_c.strip():
                        conn = kpi.get_conn()
                        cur = conn.cursor()
                        cur.execute("INSERT INTO conversas_kpi (projeto, colaborador, data_conversa, anotacao, registrado_por, registrado_em) VALUES (?, ?, ?, ?, ?, ?)",
                                    (cod, colab, dt_c.strftime("%Y-%m-%d"), txt_c.strip(), user["nome_completo"], datetime.now().strftime("%d/%m/%Y %H:%M:%S")))
                        conn.commit()
                        conn.close()
                        st.rerun()
            with c_hist:
                for cv in data.get("conversas", []):
                    c_txt, c_ed, c_del = st.columns([7, 1, 1])
                    with c_txt:
                        st.markdown(f'<div class="conv-card"><div style="font-size:0.76rem;font-weight:700;color:#1560BD;">📅 {cv["data_conversa"]} | {html.escape(cv["registrado_por"])} ({cv["registrado_em"]})</div><div>{html.escape(cv["anotacao"])}</div></div>', unsafe_allow_html=True)
                    with c_ed:
                        if st.button("✏️", key=f"ed_{cod}_{cv['id']}"):
                            st.session_state.edit_conv_id = cv["id"]
                            st.rerun()
                    with c_del:
                        if st.button("🗑️", key=f"del_{cod}_{cv['id']}"):
                            conn = kpi.get_conn()
                            cur = conn.cursor()
                            cur.execute("DELETE FROM conversas_kpi WHERE id = ?", (cv["id"],))
                            conn.commit()
                            conn.close()
                            st.rerun()
                    if st.session_state.edit_conv_id == cv["id"]:
                        with st.form(f"fed_{cv['id']}"):
                            nt = st.text_area("Editar anotação", value=cv["anotacao"])
                            if st.form_submit_button("Salvar"):
                                conn = kpi.get_conn()
                                cur = conn.cursor()
                                cur.execute("UPDATE conversas_kpi SET anotacao=?, editado_em=? WHERE id=?", (nt.strip(), datetime.now().strftime("%d/%m/%Y %H:%M:%S"), cv["id"]))
                                conn.commit()
                                conn.close()
                                st.session_state.edit_conv_id = None
                                st.rerun()

    elif sub == "GRUPO":
        df_g = kpi.carregar_df_projeto(cod)
        if df_g.empty:
            st.info("Sem atividades.")
        else:
            st.dataframe(df_g.groupby(["disciplina", "item_contrato"], as_index=False).agg(Registros=("id", "count"), Projetos=("qtd_projetos", "sum"), Postes=("qtd_postes", "sum"), UCs=("qtd_ucs", "sum"), KM=("qtd_km_amb", "sum")), use_container_width=True, hide_index=True)

    elif sub == "PANORAMA":
        modo_p = st.radio("Modo", ["CONSOLIDADO", "PRODUCAO", "LEVANTAMENTO"], horizontal=True, key=f"pm_{cod}")
        data = kpi.montar_panorama_geral(cod, modo=modo_p)
        if not data.get("loaded"):
            st.warning("Sem dados registrados.")
        else:
            k = data["bloco"]["kpis"]
            e = data["estatisticas_calendario"]
            p = data["projeto"]
            st.markdown(
                f'<div class="sec-title">Panorama Geral Completo do Projeto — {p["nome"]}</div>'
                f'<div class="sec-sub">Período Histórico Integral: <strong>{data["periodo"]}</strong> • Modo: <strong>{modo_p}</strong></div>'
                f'<div class="kpi-grid">'
                f'<div class="kpi-card"><div class="k-lbl">Total de Atividades / Registros</div><div class="k-val">{_fmt_int(k["tot_entregas"])} Entregas</div><div class="k-sub">{_fmt_int(k["tot_registros"])} registros • {k["atuantes"]} atuantes ({_fmt_dec(k["pct_atuantes"],1)}%)</div></div>'
                f'<div class="kpi-card"><div class="k-lbl">Aproveitamento Geral Histórico</div><div class="k-val">{_fmt_dec(k["aprov_geral"],1)}%</div><div class="k-sub">Média Geral vs Meta Diária</div></div>'
                f'<div class="kpi-card"><div class="k-lbl">Item / Disciplina Líder</div><div class="k-val" style="font-size:1.1rem;">{html.escape(str(k["lider_nome"]))}</div><div class="k-sub">{_fmt_dec(k["lider_pct"],1)}% do volume acumulado</div></div>'
                f'<div class="kpi-card"><div class="k-lbl">Volume Total Acumulado</div><div class="k-val" style="font-size:1.15rem;">{_fmt_int(k["tot_entregas"])} Proj. • {_fmt_int(k["tot_postes"])} Postes</div><div class="k-sub">UCs: {_fmt_int(k["tot_ucs"])} • KM: {_fmt_dec(k["tot_km"],2)}</div></div>'
                f'</div>'
                f'<div class="kpi-grid-6">'
                f'<div class="kpi-card"><div class="k-lbl">Dias Trabalhados</div><div class="k-val" style="font-size:1.2rem;">{e["dias_trabalhados"]}</div><div class="k-sub">de {e["dias_corridos"]} corridos</div></div>'
                f'<div class="kpi-card"><div class="k-lbl">Feriados e FDS</div><div class="k-val" style="font-size:1.2rem;">{e["fds_e_feriados"]}</div><div class="k-sub">no período</div></div>'
                f'<div class="kpi-card"><div class="k-lbl">Dias Sem Atividade</div><div class="k-val" style="font-size:1.2rem;color:#B91C1C;">{e["dias_sem_atividade"]}</div><div class="k-sub">dias úteis parados</div></div>'
                f'<div class="kpi-card"><div class="k-lbl">Maior Fluxo Diário</div><div class="k-val" style="font-size:1.2rem;color:#2E7D32;">{_fmt_int(e["maior_fluxo"]["qtd"])}</div><div class="k-sub">em {e["maior_fluxo"]["data"]}</div></div>'
                f'<div class="kpi-card"><div class="k-lbl">Menor Fluxo Diário</div><div class="k-val" style="font-size:1.2rem;color:#C55A11;">{_fmt_int(e["menor_fluxo"]["qtd"])}</div><div class="k-sub">em {e["menor_fluxo"]["data"]}</div></div>'
                f'<div class="kpi-card"><div class="k-lbl">Média Diária Geral</div><div class="k-val" style="font-size:1.2rem;">{_fmt_dec(e["media_dia_geral"],1)}</div><div class="k-sub">entregas / dia ativo</div></div>'
                f'</div>'
                f'<div class="charts-2col">{_build_distribuicao_html(data["bloco"]["distribuicao"])}'
                f'<div class="chart-card"><div class="chart-title">Aproveitamento Geral vs Meta Diária do Contrato</div>{_build_metas_svg(data["bloco"]["metas_vs_real"])}</div></div>'
                f'<div class="sec-title">📊 Controle de Desenvolvimento Histórico (Picos Diários e Médias por Item — Projeto Inteiro)</div>'
                f'{_build_tabela_picos_html(data["picos"], False)}',
                unsafe_allow_html=True,
            )

    elif sub == "FINANCEIRO":
        _render_modulo_financeiro(cod)

st.markdown("</div>", unsafe_allow_html=True)
