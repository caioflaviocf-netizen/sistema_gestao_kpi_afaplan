# -*- coding: utf-8 -*-
"""
Entrypoint para GitHub + Streamlit Community Cloud.
Sem portas fixas, sem URLs locais e sem abertura automática de navegador.
"""

import streamlit as st
import streamlit.components.v1 as components

import sistema_gestao_kpi_afaplan as kpi_app

st.set_page_config(
    page_title="Sistema de Gestão de KPI — Afaplan",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# Garante que o banco SQLite e as tabelas financeiras V8 existam no startup
@st.cache_resource
def _bootstrap_db():
    kpi_app.init_db()
    if hasattr(kpi_app, "_init_db_v8"):
        kpi_app._init_db_v8()
    return True

_bootstrap_db()

# Remove padding excessivo do container do Streamlit
st.markdown(
    """
    <style>
        .block-container { padding: 0.5rem 1rem 1rem 1rem; max-width: 100%; }
        header[data-testid="stHeader"] { display: none; }
    </style>
    """,
    unsafe_allow_html=True,
)

# Renderiza o frontend HTML/JS completo dentro do Streamlit (sem portas/URLs fixas)
html_content = kpi_app.HTML_FRONTEND
if hasattr(kpi_app, "_PATCH_V8_JS") and "injetarAbasV8" not in html_content:
    if "</body>" in html_content:
        html_content = html_content.replace("</body>", kpi_app._PATCH_V8_JS + "\n</body>")
    else:
        html_content = html_content + "\n" + kpi_app._PATCH_V8_JS

components.html(html_content, height=1100, scrolling=True)
