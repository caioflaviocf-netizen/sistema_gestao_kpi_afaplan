# -*- coding: utf-8 -*-
"""
SISTEMA DE GESTÃO DE KPI — AFAPLAN (STREAMLIT v8 — LAYOUT EXATO + 100% FUNCIONAL)
Projetos: 2041 - PARÁ (PA) | 2042 - AMAPÁ (AP) | 2043 - GOIÁS (GO)
"""

import base64
import html
import io
import json
import os
import tempfile
from datetime import date, datetime
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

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


def _build_excel_conversas_bytes() -> bytes:
    conn = kpi.get_conn()
    df_conv = pd.read_sql_query("SELECT * FROM conversas_kpi ORDER BY projeto, data_conversa DESC", conn)
    conn.close()
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_conv.to_excel(writer, sheet_name="CONVERSAS_ACOES", index=False)
    return buf.getvalue()


def _build_payload(user: dict, active_tab: str, home_proj: str, home_modo: str, sub_tab: str, sem_modo: str, sem_sel: str, ind_colab: str):
    status = _status_projetos()
    payload = {
        "user": user,
        "status": status,
        "active_tab": active_tab,
        "home_proj": home_proj,
        "home_modo": home_modo,
        "sub_tab": sub_tab,
        "sem_modo": sem_modo,
        "panorama": {},
        "semanal": {},
        "individual": {},
        "financeiro": [],
    }
    for cod in ("2041", "2042", "2043"):
        modo_p = home_modo if (active_tab == "HOME" and cod == home_proj) else "CONSOLIDADO"
        payload["panorama"][cod] = kpi.montar_panorama_geral(cod, modo=modo_p)
        payload["semanal"][cod] = kpi.montar_gestao_semanal(
            cod,
            semana_qui_iso=(sem_sel or None) if active_tab == cod else None,
            modo=sem_modo if active_tab == cod else "CONSOLIDADO",
        )
        payload["individual"][cod] = kpi.montar_aproveitamento_individual(
            cod,
            colaborador=(ind_colab or None) if active_tab == cod else None,
            tipo_filtro="7d",
        )
        df_p = kpi.carregar_df_projeto(cod)
        if not df_p.empty:
            grp = df_p.groupby(["projeto", "disciplina"], as_index=False).agg(
                registros=("id", "count"),
                projetos=("qtd_projetos", "sum"),
                postes=("qtd_postes", "sum"),
                ucs=("qtd_ucs", "sum"),
                km=("qtd_km_amb", "sum"),
            )
            payload["financeiro"].extend(grp.to_dict(orient="records"))
    return payload


st.markdown(
    """
    <style>
      .stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"] {
        background-color: #E8EEF5 !important;
      }
      .block-container {
        max-width: 1400px !important;
        padding-top: 0.4rem !important;
        padding-bottom: 1.5rem !important;
      }
      [data-testid="stHeader"], [data-testid="stToolbar"], #MainMenu, footer {
        display: none !important;
      }
      .stExpander {
        background: #FFFFFF !important;
        border: 1px solid #CBD5E1 !important;
        border-radius: 8px !important;
        margin-top: 8px !important;
      }
    </style>
    """,
    unsafe_allow_html=True,
)

if "user" not in st.session_state:
    st.session_state.user = None
if "active_tab" not in st.session_state:
    st.session_state.active_tab = "HOME"
if "home_proj" not in st.session_state:
    st.session_state.home_proj = "2041"
if "home_modo" not in st.session_state:
    st.session_state.home_modo = "CONSOLIDADO"
if "sub_tab" not in st.session_state:
    st.session_state.sub_tab = "SEMANAL"
if "sem_modo" not in st.session_state:
    st.session_state.sem_modo = "CONSOLIDADO"
if "sem_sel" not in st.session_state:
    st.session_state.sem_sel = ""
if "ind_colab" not in st.session_state:
    st.session_state.ind_colab = ""

if st.session_state.user is None:
    st.markdown(
        """
        <div style="max-width:430px; margin:42px auto 0 auto; background:#FFFFFF; border:1px solid #CBD5E1; border-radius:10px; overflow:hidden; box-shadow:0 10px 26px rgba(14,40,65,0.12);">
          <div style="background:#0E2841; color:#FFFFFF; padding:22px 24px; text-align:center;">
            <svg width="155" height="38" viewBox="0 0 170 44" xmlns="http://www.w3.org/2000/svg">
              <path d="M8 36 C8 16, 22 8, 40 8 L40 36 Z" fill="none" stroke="#60A5FA" stroke-width="6"/>
              <text x="50" y="30" font-family="Segoe UI, Arial, sans-serif" font-size="26" font-weight="700" fill="#FFFFFF">afaplan</text>
            </svg>
            <div style="font-size:1.15rem; font-weight:800; margin-top:8px;">SISTEMA DE GESTÃO DE KPI</div>
            <div style="font-size:0.80rem; color:#CBD5E1; margin-top:3px;">Python + SQLite • Projetos 2041 (PA) • 2042 (AP) • 2043 (GO)</div>
          </div>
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

payload = _build_payload(
    st.session_state.user,
    st.session_state.active_tab,
    st.session_state.home_proj,
    st.session_state.home_modo,
    st.session_state.sub_tab,
    st.session_state.sem_modo,
    st.session_state.sem_sel,
    st.session_state.ind_colab,
)
payload_b64 = base64.b64encode(json.dumps(payload, default=str).encode("utf-8")).decode("ascii")

html_doc = f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<style>
  :root {{
    --navy: #0E2841; --blue: #1560BD; --bg: #E8EEF5; --card: #FFFFFF;
    --border: #CBD5E1; --muted: #475569; --green: #2E7D32; --orange: #C55A11;
    --purple: #5B3A70; --cyan: #0284C7;
  }}
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{ font-family: "Segoe UI", system-ui, Arial, sans-serif; background: var(--bg); color: var(--navy); padding: 6px 8px 18px 8px; }}
  .shell {{ max-width: 1360px; margin: 0 auto; background: var(--card); border: 1px solid var(--border); border-radius: 10px; overflow: hidden; box-shadow: 0 3px 12px rgba(14,40,65,0.08); }}
  .top-banner {{ display: flex; align-items: center; justify-content: space-between; background: #FFFFFF; padding: 12px 22px; border-bottom: 1px solid #E2E8F0; gap: 12px; flex-wrap: wrap; }}
  .brand-area {{ display: flex; align-items: center; gap: 20px; }}
  .banner-title {{ font-size: 1.16rem; font-weight: 800; color: var(--navy); letter-spacing: 0.2px; }}
  .user-area {{ display: flex; align-items: center; gap: 10px; }}
  .user-pill {{ display: flex; align-items: center; gap: 9px; background: #F8FAFC; border: 1px solid var(--border); padding: 4px 12px; border-radius: 20px; font-size: 0.82rem; }}
  .user-avatar {{ width: 28px; height: 28px; border-radius: 50%; background: var(--navy); color: #fff; display: flex; align-items: center; justify-content: center; font-weight: 800; font-size: 0.76rem; }}
  .btn {{ display: inline-flex; align-items: center; gap: 6px; padding: 6px 12px; border-radius: 6px; font-size: 0.80rem; font-weight: 700; cursor: pointer; border: 1px solid #94A3B8; background: #F8FAFC; color: var(--navy); text-decoration: none; }}
  .btn:hover {{ background: #E2E8F0; }}
  .btn-navy {{ background: var(--navy); color: #fff; border-color: var(--navy); }}
  .tabs-bar {{ display: flex; gap: 6px; padding: 10px 16px 0 16px; background: #E2E8F0; border-bottom: 3px solid var(--navy); flex-wrap: wrap; }}
  .tab-btn {{ padding: 9px 18px; border-radius: 8px 8px 0 0; border: 1px solid #94A3B8; border-bottom: none; background: #FFFFFF; color: var(--navy); font-weight: 700; font-size: 0.86rem; cursor: pointer; display: inline-flex; align-items: center; gap: 6px; }}
  .tab-btn.active {{ background: var(--navy); color: #FFFFFF; border-color: var(--navy); }}
  .dot {{ width: 7px; height: 7px; border-radius: 50%; background: #22C55E; display: inline-block; }}
  .content {{ padding: 16px 22px 22px 22px; }}
  .radio-line {{ display: flex; align-items: center; gap: 16px; flex-wrap: wrap; font-size: 0.86rem; font-weight: 600; margin-bottom: 12px; }}
  .radio-line label {{ display: inline-flex; align-items: center; gap: 5px; cursor: pointer; }}
  .action-box {{ background: #F8FAFC; border: 1px solid var(--border); border-radius: 8px; padding: 11px 14px; margin-bottom: 16px; }}
  .action-title {{ font-size: 0.84rem; font-weight: 700; color: #334155; margin-bottom: 8px; }}
  .sec-title {{ font-size: 1.06rem; font-weight: 800; color: var(--navy); margin-bottom: 2px; margin-top: 12px; }}
  .sec-sub {{ font-size: 0.81rem; color: var(--muted); margin-bottom: 12px; display: flex; align-items: center; gap: 12px; flex-wrap: wrap; }}
  .kpi-grid {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 12px; margin-bottom: 12px; }}
  .kpi-grid-6 {{ display: grid; grid-template-columns: repeat(6, 1fr); gap: 10px; margin-bottom: 16px; }}
  .kpi-card {{ background: #FFFFFF; border: 1px solid var(--border); border-radius: 8px; padding: 12px 14px; }}
  .k-lbl {{ font-size: 0.69rem; font-weight: 800; color: var(--muted); text-transform: uppercase; }}
  .k-val {{ font-size: 1.38rem; font-weight: 800; color: var(--navy); margin: 3px 0; line-height: 1.15; }}
  .k-sub {{ font-size: 0.76rem; color: #64748B; }}
  .charts-2col {{ display: grid; grid-template-columns: 1.18fr 1fr; gap: 16px; margin-bottom: 16px; }}
  .chart-card {{ background: #FFFFFF; border: 1px solid var(--border); border-radius: 8px; padding: 15px 17px; }}
  .chart-title {{ font-size: 0.92rem; font-weight: 800; color: var(--navy); margin-bottom: 10px; }}
  .dist-row {{ display: flex; align-items: center; justify-content: space-between; gap: 10px; margin-bottom: 8px; font-size: 0.80rem; }}
  .dist-bar-bg {{ flex: 1; height: 11px; background: #E2E8F0; border-radius: 6px; overflow: hidden; }}
  .dist-bar-fill {{ height: 100%; border-radius: 6px; }}
  .badge-aprov {{ padding: 2px 8px; border-radius: 10px; font-size: 0.72rem; font-weight: 800; color: #fff; white-space: nowrap; }}
  .table-wrap {{ width: 100%; overflow-x: auto; border: 1px solid var(--border); border-radius: 8px; margin-top: 10px; }}
  table.afa-table {{ width: 100%; border-collapse: collapse; font-size: 0.81rem; background: #fff; }}
  table.afa-table thead th {{ background: var(--navy); color: #fff; font-weight: 700; padding: 8px 6px; border: 1px solid #1E3A5F; text-align: center; white-space: nowrap; }}
  table.afa-table thead th.left {{ text-align: left; padding-left: 10px; }}
  table.afa-table tbody td {{ padding: 6px; border: 1px solid var(--border); text-align: center; color: var(--navy); }}
  table.afa-table tbody td.left {{ text-align: left; padding-left: 10px; }}
  table.afa-table tbody td.colab-cell {{ background: #E6F0FA !important; text-align: left; font-weight: 700; padding-left: 10px; min-width: 200px; }}
  table.afa-table tbody td.sem-acao {{ background: #FDE8DC !important; color: #9C1C1C; font-weight: 700; }}
  table.afa-table tbody td.feriado {{ background: #FEF3C7 !important; color: #92400E; font-weight: 800; }}
  table.afa-table tbody td.acao-ok {{ background: #DCFCE7 !important; color: #166534; font-weight: 800; }}
  .pill {{ display: inline-block; padding: 2px 8px; border-radius: 12px; font-size: 0.72rem; font-weight: 800; border: 1px solid #94A3B8; }}
  .pill-Projetos {{ background: #DBEAFE; color: #0E2841; border-color: var(--blue); }}
  .pill-Fiscalização {{ background: #FFEDD5; color: #9A3412; border-color: var(--orange); }}
  .pill-Ambiental {{ background: #DCFCE7; color: #166534; border-color: var(--green); }}
  .pill-SMC {{ background: #F3E8FF; color: #581C87; border-color: var(--purple); }}
  .pill-lev {{ background: #E0F2FE; color: #075985; border-color: var(--cyan); }}
  .ficha-card {{ background: #F8FAFC; border: 1px solid var(--border); border-left: 5px solid var(--blue); border-radius: 8px; padding: 14px 18px; margin-bottom: 14px; }}
  .conv-card {{ background: #F8FAFC; border: 1px solid var(--border); border-left: 4px solid var(--blue); border-radius: 6px; padding: 10px 14px; margin-bottom: 8px; }}
</style>
</head>
<body>
<div class="shell" id="app"></div>
<script>
const CORES = {{ "Projetos": "#1560BD", "Fiscalização": "#C55A11", "Ambiental": "#2E7D32", "SMC": "#5B3A70" }};
const rawB64 = "{payload_b64}";
const data = JSON.parse(new TextDecoder().decode(Uint8Array.from(atob(rawB64), c => c.charCodeAt(0))));
let state = {{
  tab: data.active_tab || "HOME",
  homeProj: data.home_proj || "2041",
  homeModo: data.home_modo || "CONSOLIDADO",
  subTab: data.sub_tab || "SEMANAL",
  semModo: data.sem_modo || "CONSOLIDADO"
}};

function fmtInt(n) {{ return Math.round(n || 0).toLocaleString("pt-BR"); }}
function fmtDec(n, c=1) {{ return Number(n || 0).toLocaleString("pt-BR", {{ minimumFractionDigits: c, maximumFractionDigits: c }}); }}

function donutSVG(dist) {{
  if (!dist || !dist.length) return "";
  let off = 25;
  const segs = dist.map(d => {{
    const c = CORES[d.disciplina] || "#64748B";
    const s = `<circle cx="21" cy="21" r="15.915" fill="transparent" stroke="${{c}}" stroke-width="6.5" stroke-dasharray="${{d.pct}} ${{100-d.pct}}" stroke-dashoffset="${{off}}"></circle>`;
    off -= d.pct;
    return s;
  }}).join("");
  return `<svg width="168" height="168" viewBox="0 0 42 42">${{segs}}<text x="21" y="22.5" text-anchor="middle" font-size="4.4" font-weight="800" fill="#0E2841">100%</text></svg>`;
}}

function distCard(dist) {{
  const rows = (dist || []).map(d => {{
    const c = CORES[d.disciplina] || "#64748B";
    const bg = d.aprov >= 100 ? "#2E7D32" : "#64748B";
    return `<div style="margin-bottom:9px;">
      <div style="display:flex;justify-content:space-between;font-size:0.80rem;font-weight:700;margin-bottom:2px;">
        <span>${{d.nome}}</span>
        <span>${{fmtInt(d.proj)}} proj. ${{d.postes>0 ? "• "+fmtInt(d.postes)+" post." : ""}}</span>
      </div>
      <div class="dist-row">
        <div class="dist-bar-bg"><div class="dist-bar-fill" style="width:${{Math.min(100,d.pct)}}%;background:${{c}};"></div></div>
        <span style="min-width:44px;font-weight:800;">${{fmtDec(d.pct,1)}}%</span>
        <span class="badge-aprov" style="background:${{bg}};">Aprov.: ${{d.aprov}}%</span>
      </div>
    </div>`;
  }}).join("");
  return `<div class="chart-card"><div class="chart-title">Distribuição e Aproveitamento (% do Volume)</div><div style="display:flex;gap:18px;align-items:center;flex-wrap:wrap;"><div>${{donutSVG(dist)}}</div><div style="flex:1;min-width:240px;">${{rows}}</div></div></div>`;
}}

function metasSVG(frentes) {{
  if (!frentes || !frentes.length) return "";
  const step = Math.floor(360 / frentes.length);
  const bars = frentes.map((f, i) => {{
    const x0 = 48 + i * step;
    const c = CORES[f.disciplina] || "#1560BD";
    const hR = Math.min(115, (f.aprov / 100.0) * 75);
    const yR = 148 - hR;
    return `<rect x="${{x0}}" y="73" width="22" height="75" rx="3" fill="#475569"/>
      <text x="${{x0+11}}" y="68" text-anchor="middle" font-size="9" fill="#475569">${{fmtDec(f.meta,1)}}</text>
      <rect x="${{x0+26}}" y="${{yR}}" width="22" height="${{hR}}" rx="3" fill="${{c}}"/>
      <text x="${{x0+37}}" y="${{yR-5}}" text-anchor="middle" font-size="9" font-weight="800" fill="${{c}}">${{fmtDec(f.real,1)}} ${{f.unid}}</text>
      <text x="${{x0+24}}" y="165" text-anchor="middle" font-size="10.5" font-weight="700" fill="#0E2841">${{f.disciplina}}</text>
      <text x="${{x0+24}}" y="178" text-anchor="middle" font-size="8.5" fill="#475569">(${{fmtDec(f.aprov,0)}}%)</text>`;
  }}).join("");
  return `<svg width="100%" height="195" viewBox="0 0 420 195"><line x1="34" y1="33" x2="408" y2="33" stroke="#E2E8F0"/><line x1="34" y1="73" x2="408" y2="73" stroke="#CBD5E1" stroke-dasharray="3 3"/><line x1="34" y1="148" x2="408" y2="148" stroke="#94A3B8"/>${{bars}}</svg>`;
}}

function picosHTML(picos) {{
  if (!picos || !picos.length) return "";
  const rows = picos.map(p => `<tr>
    <td class="left"><span class="pill pill-${{p.disciplina}}">${{p.badge}}</span> <strong>${{p.desc}}</strong></td>
    <td><strong>${{p.dias_reg}}</strong></td>
    <td>${{p.proj_txt}}</td>
    <td>${{p.sec_txt}}</td>
    <td>${{p.data_pico}}</td>
    <td><strong>${{p.total_txt}}</strong></td>
  </tr>`).join("");
  return `<div class="sec-title">📊 Controle de Desenvolvimento Histórico (Picos Diários e Médias por Item)</div>
    <div class="table-wrap"><table class="afa-table"><thead><tr><th class="left">Item / Disciplina</th><th>Dias Reg.</th><th>Projetos / Dia</th><th>Métrica Secundária</th><th>Data Pico</th><th>Total Histórico</th></tr></thead><tbody>${{rows}}</tbody></table></div>`;
}}

function panoramaHTML(cod, modo) {{
  const d = data.panorama[cod];
  if (!d || !d.loaded) return `<div class="action-box">Sem dados gravados no SQLite para o projeto ${{cod}}. Abra o painel operacional abaixo para simular ou enviar planilhas.</div>`;
  const k = d.bloco.kpis, e = d.estatisticas_calendario, p = d.projeto;
  return `
    <div class="sec-title">Panorama Geral Completo do Projeto — ${{p.nome}}</div>
    <div class="sec-sub">
      <span>Período Histórico Integral: <strong>${{d.periodo}}</strong></span> |
      <label><input type="radio" name="m" ${{modo==="CONSOLIDADO"?"checked":""}} onchange="state.homeModo='CONSOLIDADO';render();"> Consolidado (Proj. + Lev.)</label>
      <label><input type="radio" name="m" ${{modo==="PRODUCAO"?"checked":""}} onchange="state.homeModo='PRODUCAO';render();"> Produção (Por Item)</label>
      <label><input type="radio" name="m" ${{modo==="LEVANTAMENTO"?"checked":""}} onchange="state.homeModo='LEVANTAMENTO';render();"> Levantamento (Por Disciplina)</label>
    </div>
    <div class="kpi-grid">
      <div class="kpi-card"><div class="k-lbl">Total de Atividades / Registros</div><div class="k-val">${{fmtInt(k.tot_entregas)}} Entregas</div><div class="k-sub">${{fmtInt(k.tot_registros)}} registros • ${{k.atuantes}} atuantes (${{fmtDec(k.pct_atuantes,1)}}%)</div></div>
      <div class="kpi-card"><div class="k-lbl">Aproveitamento Geral Histórico</div><div class="k-val">${{fmtDec(k.aprov_geral,1)}}%</div><div class="k-sub">Média Geral vs Meta Diária</div></div>
      <div class="kpi-card"><div class="k-lbl">Item / Disciplina Líder</div><div class="k-val" style="font-size:1.08rem;">${{k.lider_nome}}</div><div class="k-sub">${{fmtDec(k.lider_pct,1)}}% do volume acumulado</div></div>
      <div class="kpi-card"><div class="k-lbl">Volume Total Acumulado</div><div class="k-val" style="font-size:1.15rem;">${{fmtInt(k.tot_entregas)}} Proj. • ${{fmtInt(k.tot_postes)}} Postes</div><div class="k-sub">UCs: ${{fmtInt(k.tot_ucs)}} • KM: ${{fmtDec(k.tot_km,2)}}</div></div>
    </div>
    <div class="kpi-grid-6">
      <div class="kpi-card"><div class="k-lbl">Dias Trabalhados</div><div class="k-val" style="font-size:1.2rem;">${{e.dias_trabalhados}}</div><div class="k-sub">de ${{e.dias_corridos}} corridos</div></div>
      <div class="kpi-card"><div class="k-lbl">Feriados e FDS</div><div class="k-val" style="font-size:1.2rem;">${{e.fds_e_feriados}}</div><div class="k-sub">no período</div></div>
      <div class="kpi-card"><div class="k-lbl">Dias Sem Atividade</div><div class="k-val" style="font-size:1.2rem;color:#B91C1C;">${{e.dias_sem_atividade}}</div><div class="k-sub">dias úteis parados</div></div>
      <div class="kpi-card"><div class="k-lbl">Maior Fluxo Diário</div><div class="k-val" style="font-size:1.2rem;color:#2E7D32;">${{fmtInt(e.maior_fluxo.qtd)}}</div><div class="k-sub">em ${{e.maior_fluxo.data}}</div></div>
      <div class="kpi-card"><div class="k-lbl">Menor Fluxo Diário</div><div class="k-val" style="font-size:1.2rem;color:#C55A11;">${{fmtInt(e.menor_fluxo.qtd)}}</div><div class="k-sub">em ${{e.menor_fluxo.data}}</div></div>
      <div class="kpi-card"><div class="k-lbl">Média Diária Geral</div><div class="k-val" style="font-size:1.2rem;">${{fmtDec(e.media_dia_geral,1)}}</div><div class="k-sub">entregas / dia ativo</div></div>
    </div>
    <div class="charts-2col">
      ${{distCard(d.bloco.distribuicao)}}
      <div class="chart-card"><div class="chart-title">Aproveitamento Geral vs Meta Diária do Contrato</div>${{metasSVG(d.bloco.metas_vs_real)}}</div>
    </div>
    ${{picosHTML(d.picos)}}`;
}}

function semanalHTML(cod) {{
  const s = data.semanal[cod];
  if (!s || !s.loaded) return `<div class="action-box">Sem dados semanais para o projeto ${{cod}}.</div>`;
  const th = s.serie_diaria.map(d => `<th>${{d.dia}} (${{d.data_curta}})</th>`).join("");
  const trs = s.matriz.map(m => {{
    const tds = m.celulas.map(c => {{
      if (c.tipo === "FERIADO") return `<td class="feriado">FERIADO</td>`;
      if (c.tipo === "SEM_ACAO") return `<td class="sem-acao">Sem Ação</td>`;
      if (c.tipo === "FDS") return `<td>-</td>`;
      const ts = c.tarefas.map(t => `<div><span class="pill ${{t.eh_lev?'pill-lev':'pill-'+t.disciplina}}">${{t.badge}}</span><div style="font-size:0.72rem;">${{t.metrica}}</div></div>`).join("");
      return `<td>${{ts}}</td>`;
    }}).join("");
    const ac = m.dias_ativos > 0 ? `<td class="acao-ok">${{m.dias_ativos}} dia(s)<br><span style="font-size:0.72rem;">${{m.resumo_metrica}}</span></td>` : `<td class="sem-acao">Sem Ação</td>`;
    return `<tr><td class="colab-cell">${{m.colaborador}}</td>${{tds}}${{ac}}</tr>`;
  }}).join("");
  return `<div class="sec-title">📋 Matriz Semanal Completa — ${{s.semana_selecionada.label}}</div>
    <div class="table-wrap"><table class="afa-table"><thead><tr><th class="left">Colaborador</th>${{th}}<th>Ação &amp; Soma Semana</th></tr></thead><tbody>${{trs}}</tbody></table></div>`;
}}

function individualHTML(cod) {{
  const ind = data.individual[cod];
  if (!ind || !ind.loaded) return `<div class="action-box">Sem dados individuais para o projeto ${{cod}}.</div>`;
  const f = ind.ficha;
  const convs = (ind.conversas || []).map(cv => `<div class="conv-card"><div style="font-size:0.76rem;font-weight:700;color:#1560BD;">📅 ${{cv.data_conversa}} • ${{cv.registrado_por}} (${{cv.registrado_em}})</div><div>${{cv.anotacao}}</div></div>`).join("") || `<div style="color:#64748B;">Nenhuma conversa registrada.</div>`;
  return `
    <div class="ficha-card">
      <div style="font-size:1.06rem;font-weight:800;">👤 ${{f.nome}}</div>
      <div style="display:flex;gap:20px;flex-wrap:wrap;font-size:0.85rem;margin-top:6px;">
        <span><strong>📞 Telefone:</strong> ${{f.telefone}}</span>
        <span><strong>💼 Função:</strong> ${{f.funcao}}</span>
        <span><strong>🏷️ Disciplina:</strong> <span class="pill pill-${{f.disciplina}}">${{f.disciplina}}</span></span>
      </div>
    </div>
    ${{picosHTML(ind.picos)}}
    <div class="sec-title">💬 Conversas de KPI Registradas</div>
    ${{convs}}`;
}}

function render() {{
  const u = data.user;
  const stMap = data.status;
  const tabs = [
    ["HOME", "🏠 Tela Inicial", false],
    ["2041", "📁 2041 - PARÁ", stMap["2041"]],
    ["2042", "📁 2042 - AMAPÁ", stMap["2042"]],
    ["2043", "📁 2043 - GOIÁS", stMap["2043"]],
    ["FIN_CONS", "💰 Financeiro Consolidado", false]
  ];
  const tabsHTML = tabs.map(([id, lbl, ok]) =>
    `<button class="tab-btn ${{state.tab===id?'active':''}}" onclick="state.tab='${{id}}';render();">${{lbl}} ${{ok?'<span class="dot"></span>':''}}</button>`
  ).join("");

  let bodyHTML = "";
  if (state.tab === "HOME") {{
    bodyHTML = `
      <div class="radio-line">
        <span>Selecione o Projeto:</span>
        <label><input type="radio" name="hp" ${{state.homeProj==="2041"?"checked":""}} onchange="state.homeProj='2041';render();"> 2041 - PARÁ</label>
        <label><input type="radio" name="hp" ${{state.homeProj==="2042"?"checked":""}} onchange="state.homeProj='2042';render();"> 2042 - AMAPÁ</label>
        <label><input type="radio" name="hp" ${{state.homeProj==="2043"?"checked":""}} onchange="state.homeProj='2043';render();"> 2043 - GOIÁS</label>
      </div>
      <div class="action-box">
        <div class="action-title">💬 Conversas de Liderança &amp; Plano de Ação (Padrão EQTL): Use o painel operacional abaixo para exportar/importar Excel, simular dados, gerenciar conversas e sair.</div>
      </div>
      ${{panoramaHTML(state.homeProj, state.homeModo)}}`;
  }} else if (state.tab === "FIN_CONS") {{
    const rows = (data.financeiro || []).map(r => `<tr><td>${{r.projeto}}</td><td class="left">${{r.disciplina}}</td><td>${{r.registros}}</td><td>${{fmtInt(r.projetos)}}</td><td>${{fmtInt(r.postes)}}</td><td>${{fmtInt(r.ucs)}}</td><td>${{fmtDec(r.km,2)}}</td></tr>`).join("");
    bodyHTML = `<div class="sec-title">Financeiro Consolidado (2041 • 2042 • 2043)</div><div class="table-wrap"><table class="afa-table"><thead><tr><th>Projeto</th><th class="left">Disciplina</th><th>Registros</th><th>Projetos</th><th>Postes</th><th>UCs</th><th>KM</th></tr></thead><tbody>${{rows}}</tbody></table></div>`;
  }} else {{
    const cod = state.tab;
    bodyHTML = `
      <div style="display:flex;gap:8px;flex-wrap:wrap;margin-bottom:14px;">
        <button class="btn ${{state.subTab==='SEMANAL'?'btn-navy':''}}" onclick="state.subTab='SEMANAL';render();">📋 GESTÃO SEMANAL (PROJ. + LEV.)</button>
        <button class="btn ${{state.subTab==='INDIVIDUAL'?'btn-navy':''}}" onclick="state.subTab='INDIVIDUAL';render();">👤 APROVEITAMENTO INDIVIDUAL</button>
        <button class="btn ${{state.subTab==='PANORAMA'?'btn-navy':''}}" onclick="state.subTab='PANORAMA';render();">📊 PANORAMA GERAL DO PROJETO</button>
      </div>
      ${{state.subTab === "SEMANAL" ? semanalHTML(cod) : (state.subTab === "INDIVIDUAL" ? individualHTML(cod) : panoramaHTML(cod, "CONSOLIDADO"))}}`;
  }}

  document.getElementById("app").innerHTML = `
    <div class="top-banner">
      <div class="brand-area">
        <svg width="148" height="36" viewBox="0 0 170 44" xmlns="http://www.w3.org/2000/svg">
          <path d="M8 36 C8 16, 22 8, 40 8 L40 36 Z" fill="none" stroke="#1560BD" stroke-width="6"/>
          <text x="50" y="30" font-family="Segoe UI, Arial, sans-serif" font-size="26" font-weight="700" fill="#0E2841">afaplan</text>
        </svg>
        <div class="banner-title">SISTEMA DE GESTÃO DE KPI — AFAPLAN</div>
      </div>
      <div class="user-area">
        <div class="user-pill">
          <div class="user-avatar">${{u.iniciais}}</div>
          <div><strong>${{u.nome_completo}}</strong><div style="font-size:0.70rem;color:#64748B;">${{u.username}}</div></div>
        </div>
      </div>
    </div>
    <div class="tabs-bar">${{tabsHTML}}</div>
    <div class="content">${{bodyHTML}}</div>`;
}}
render();
</script>
</body>
</html>
"""

components.html(html_doc, height=1220, scrolling=True)

with st.expander("⚙️ Funcionalidades Completas (Navegação, Upload Raiz/Base, Conversas CRUD, Exportações e Sair)"):
    t_nav, t_up, t_conv, t_fin = st.tabs(["🧭 Navegação e Projeto", "📤 Upload / Simulação", "💬 Conversas KPI (CRUD)", "📊 Exportações e Sessão"])

    with t_nav:
        c1, c2, c3 = st.columns(3)
        with c1:
            st.session_state.active_tab = st.selectbox(
                "Aba Principal",
                ["HOME", "2041", "2042", "2043", "FIN_CONS"],
                index=["HOME", "2041", "2042", "2043", "FIN_CONS"].index(st.session_state.active_tab),
                format_func=lambda x: {"HOME": "Tela Inicial", "2041": "2041 - PARÁ", "2042": "2042 - AMAPÁ", "2043": "2043 - GOIÁS", "FIN_CONS": "Financeiro Consolidado"}[x],
            )
        with c2:
            st.session_state.home_proj = st.selectbox("Projeto (Tela Inicial)", ["2041", "2042", "2043"], index=["2041", "2042", "2043"].index(st.session_state.home_proj))
            st.session_state.home_modo = st.selectbox("Modo Panorama", ["CONSOLIDADO", "PRODUCAO", "LEVANTAMENTO"], index=["CONSOLIDADO", "PRODUCAO", "LEVANTAMENTO"].index(st.session_state.home_modo))
        with c3:
            st.session_state.sub_tab = st.selectbox("Sub-aba Projeto", ["SEMANAL", "INDIVIDUAL", "PANORAMA"], index=["SEMANAL", "INDIVIDUAL", "PANORAMA"].index(st.session_state.sub_tab))
            cod_s = st.session_state.active_tab if st.session_state.active_tab in ("2041", "2042", "2043") else st.session_state.home_proj
            base_s = kpi.montar_gestao_semanal(cod_s)
            if base_s.get("loaded"):
                sems_lbl = [s["label"] for s in base_s["semanas_disponiveis"]]
                sel_l = st.selectbox("Semana (Qui-Qua)", sems_lbl)
                st.session_state.sem_sel = next(s["qui"] for s in base_s["semanas_disponiveis"] if s["label"] == sel_l)
        if st.button("🔄 Aplicar Visualização", type="primary"):
            st.rerun()

    with t_up:
        proj_up = st.selectbox("Projeto Alvo", ["2041", "2042", "2043"], format_func=lambda c: kpi.PROJETOS_CONFIG[c]["nome"], key="up_proj")
        up_files = st.file_uploader("Arquivos Raiz / Base (.xlsx, .xlsm, .csv)", type=["xlsx", "xlsm", "csv"], accept_multiple_files=True, key="up_files_v8")
        u1, u2 = st.columns(2)
        with u1:
            if st.button("🚀 Extrair e Gravar no SQLite", type="primary", use_container_width=True):
                regs = []
                with tempfile.TemporaryDirectory() as td:
                    for f in up_files or []:
                        p_tmp = os.path.join(td, f.name)
                        with open(p_tmp, "wb") as out:
                            out.write(f.getbuffer())
                        regs.extend(kpi._ler_planilha_generica(p_tmp, proj_up))
                if not regs:
                    regs = kpi._gerar_dados_simulados(proj_up)
                n = kpi.salvar_lote_atividades(proj_up, regs, limpar_projeto=True)
                st.success(f"{n} registro(s) gravado(s).")
                st.rerun()
        with u2:
            if st.button("🧪 Simular Extração Completa", use_container_width=True):
                regs = kpi._gerar_dados_simulados(proj_up)
                n = kpi.salvar_lote_atividades(proj_up, regs, limpar_projeto=True)
                st.success(f"{n} registro(s) simulados gravados.")
                st.rerun()

    with t_conv:
        proj_c = st.selectbox("Projeto", ["2041", "2042", "2043"], key="conv_proj_v8")
        colabs_c = [c["nome"] for c in kpi.listar_colaboradores_projeto(proj_c)]
        colab_c = st.selectbox("Colaborador", colabs_c or ["Sem colaborador"], key="conv_colab_v8")
        with st.form("form_conv_v8"):
            dt_c = st.date_input("Data", value=date.today())
            txt_c = st.text_area("Anotação / Justificativa")
            if st.form_submit_button("💾 Salvar Conversa", type="primary") and txt_c.strip():
                conn = kpi.get_conn()
                cur = conn.cursor()
                cur.execute(
                    "INSERT INTO conversas_kpi (projeto, colaborador, data_conversa, anotacao, registrado_por, registrado_em) VALUES (?, ?, ?, ?, ?, ?)",
                    (proj_c, colab_c, dt_c.strftime("%Y-%m-%d"), txt_c.strip(), st.session_state.user["nome_completo"], datetime.now().strftime("%d/%m/%Y %H:%M:%S")),
                )
                conn.commit()
                conn.close()
                st.success("Conversa salva!")
                st.rerun()
        ind_c = kpi.montar_aproveitamento_individual(proj_c, colaborador=colab_c)
        for cv in ind_c.get("conversas", []):
            cc1, cc2 = st.columns([8, 1])
            with cc1:
                st.write(f"**{cv['data_conversa']}** — {cv['anotacao']} *({cv['registrado_por']})*")
            with cc2:
                if st.button("🗑️", key=f"del_v8_{cv['id']}"):
                    conn = kpi.get_conn()
                    cur = conn.cursor()
                    cur.execute("DELETE FROM conversas_kpi WHERE id = ?", (cv["id"],))
                    conn.commit()
                    conn.close()
                    st.rerun()

    with t_fin:
        st.download_button(
            "📊 Baixar Excel Conversas & Ações (EQTL)",
            data=_build_excel_conversas_bytes(),
            file_name=f"{date.today().strftime('%Y_%m_%d')}_CONVERSAS_ACOES_EQTL.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
        if st.button("🚪 Sair da Sessão", use_container_width=True):
            st.session_state.user = None
            st.rerun()
