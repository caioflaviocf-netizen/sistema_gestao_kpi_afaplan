# -*- coding: utf-8 -*-
"""
SISTEMA DE GESTÃO DE KPI — AFAPLAN (APLICAÇÃO COMPLETA EM PYTHON + FLASK + SQLITE)
Projetos: 2041 - PARÁ (PA) | 2042 - AMAPÁ (AP) | 2043 - GOIÁS (GO)

Layout 100% fiel ao protótipo web aprovado, agora rodando em Python puro com:
- Banco de dados SQLite local (gestao_kpi_afaplan.db)
- Tela Inicial & Panorama Geral do Projeto (métricas completas: registros, projetos, postes, UCs,
  dias trabalhados, feriados/fins de semana corridos, dias sem atividades, maior/menor fluxo, médias)
- Gestão Semanal (Proj. + Lev.) com todos os colaboradores, feriados regionais/nacionais e gráficos padrão Afaplan
- Aproveitamento Individual com filtro por semana OU dia específico + CRUD completo (criar, editar, excluir) de conversas KPI
- Upload separado de Arquivos Raiz (Projetos, Fiscalização, Ambiental, SMC) + Arquivos Base de Extração,
  processamento de extração, gravação no banco SQLite e download ("Salvar como...") dos arquivos raiz atualizados,
  imagens JPEG pré-configuradas e relatórios PDF (semanal, mensal e diário).

Dependências:
    pip install flask pandas openpyxl matplotlib reportlab pillow

Como executar:
    Clique no botão Play do VS Code ou rode: python sistema_gestao_kpi_afaplan.py
    O navegador abrirá automaticamente em http://127.0.0.1:5000

Acessos padrão:
    - Usuário: caio.santos  | Senha: 204120422043
    - Usuário: admin        | Senha: afaplan2026
"""

import os
import sys
import shutil
import random
import sqlite3
import hashlib
import zipfile
import threading
import webbrowser
from datetime import date, datetime, timedelta

import pandas as pd
from flask import Flask, request, jsonify, send_file, Response

try:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    HAS_MPL = True
except Exception:
    HAS_MPL = False

try:
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.pdfgen import canvas as rl_canvas
    from reportlab.lib import colors as rl_colors
    from reportlab.lib.utils import ImageReader
    HAS_RL = True
except Exception:
    HAS_RL = False


# ==============================================================================
# 1. CONFIGURAÇÕES GERAIS, FERIADOS E METADADOS DOS PROJETOS
# ==============================================================================

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "gestao_kpi_afaplan.db")
WORKSPACE_DIR = os.path.join(BASE_DIR, "workspace_runs")
os.makedirs(WORKSPACE_DIR, exist_ok=True)

DISCIPLINAS_PADRAO = ["Projetos", "Fiscalização", "Ambiental", "SMC"]

DESCRICOES_ITEM = {
    "Item 01": "Rel. Visita / Expurgo",
    "Item 02": "Pré-Cadastro UC",
    "Item 03": "Cadastro UC",
    "Item 04": "Conversão CAD",
    "Item 05": "Expansão RD",
    "Item 06": "Especif. Equipamento",
    "Item 07": "Lev. Resp. Cliente",
    "Item 08": "Análise Subestação",
    "Item 09": "Análise Centro Med.",
    "Item 10": "Análise Constr. Rede",
    "Item 13": "RD Subterrânea",
    "Item 14": "Subter. Área Tomb.",
    "Item 15": "Travessia Rio Poste",
    "Item 16": "Travessia Rio Torre",
    "Item 17": "Sist. Ribeirinho",
    "Item 18": "SMC (Projetos & UCs)",
    "Item 19": "Anteproj. / Orçamento",
    "Item 20": "Atualiz. Cadastro",
    "Item 21": "Estudos Ambientais",
    "Item 22": "Dispensa Ambiental",
    "Item 23": "Admin. Comissionam.",
    "Item 24": "Obra Não Executada",
    "Item 25": "Comp. Infraestrutura",
    "Item 26": "Fisc. Obras Urbanas",
    "Item 27": "Fisc. Obras Rurais",
    "Item 28": "Estratificação Solo",
    "Item 29": "Fisc. SMC",
    "Item 30": "Base Cadastral",
}

FERIADOS_NACIONAIS = {
    (1, 1): "Confraternização Universal",
    (2, 16): "Carnaval",
    (2, 17): "Carnaval",
    (4, 3): "Sexta-feira Santa",
    (4, 21): "Tiradentes",
    (5, 1): "Dia do Trabalhador",
    (6, 4): "Corpus Christi",
    (9, 7): "Independência do Brasil",
    (10, 12): "Nossa Sr.ª Aparecida",
    (11, 2): "Finados",
    (11, 15): "Proclamação da República",
    (11, 20): "Consciência Negra",
    (12, 25): "Natal",
}

FERIADOS_REGIONAIS = {
    "PA": {
        (8, 15): "Adesão do Pará à Independência",
        (12, 8): "Nossa Sr.ª da Conceição (PA)",
    },
    "AP": {
        (3, 19): "Dia de São José (AP)",
        (5, 15): "Dia de Cabralzinho (AP)",
        (7, 25): "Dia de São Tiago (AP)",
        (9, 13): "Criação do Ex-Território do Amapá",
        (10, 4): "Criação do Estado do Amapá",
    },
    "GO": {
        (7, 26): "Fundação da Cidade de Goiás (GO)",
        (10, 24): "Pedra Fundamental de Goiânia (GO)",
        (10, 28): "Dia do Servidor Público (GO)",
    },
}

PROJETOS_CONFIG = {
    "2041": {
        "cod": "2041",
        "nome": "2041 - PARÁ",
        "uf": "PA",
        "metas": {"Projetos": 4.5, "Fiscalização": 30.0, "Ambiental": 5.0, "SMC": 30.0},
        "tem_smc": True,
        "quadro_ref": 114,
        "padroes_raiz": {
            "Projetos": "PRODUTIVIDADE PA REV.06.xlsx",
            "Fiscalização": "PRODUTIVIDADE FISCALIZAÇÃO PA.xlsx",
            "Ambiental": "PRODUTIVIDADE AMBIENTAL PA Rev.00.xlsx",
            "SMC": "SMC PARÁ.xlsx",
        },
        "colabs_seed": [
            ("Adivaldo Gabriel Albuquerque dos Santos", "(91) 99100-0718", "Analista Administrativo Junior, IV", "Projetos"),
            ("Adryano Miranda Bastos", "(91) 99100-1398", "Apontador(a) de Produção Júnior, I", "Projetos"),
            ("Alan Robin Bezerra dos Santos", "(91) 99100-1445", "Analista Administrativo Junior, IV", "SMC"),
            ("Alana Cristina Rocha Menezes", "(91) 99100-8902", "Técnico(a) de Meio Ambiente Junior, I", "Ambiental"),
            ("Anderson dos Santos Mendes", "(91) 99100-2153", "Apontador(a) de Produção Júnior, I", "Projetos"),
            ("Antonio Luis Carneiro Correa", "(91) 99100-0451", "Técnico(a) Eletrotécnica Junior, I", "Fiscalização"),
            ("Fabio Bruno Medeiros de Barros", "(91) 99100-0894", "Apontador(a) de Produção Júnior, I", "Projetos"),
            ("Jhon Kennedy Andrade Lima", "(91) 99100-2241", "Apontador(a) de Produção Júnior, I", "Projetos"),
            ("Nilson Ubirajara Dias Nascimento", "(91) 99100-0139", "Técnico(a) de Meio Ambiente Pleno, V", "Ambiental"),
            ("Sheyla Fialho de Oliveira", "(91) 99100-0836", "Analista Administrativo Junior, IV", "Projetos"),
        ],
    },
    "2042": {
        "cod": "2042",
        "nome": "2042 - AMAPÁ",
        "uf": "AP",
        "metas": {"Projetos": 4.5, "Fiscalização": 30.0, "Ambiental": 5.0, "SMC": 30.0},
        "tem_smc": False,
        "quadro_ref": 19,
        "padroes_raiz": {
            "Projetos": "PRODUTIVIDADE PROJETOS AP.xlsx",
            "Fiscalização": "PRODUTIVIDADE FISCALIZAÇÃO AP.xlsx",
            "Ambiental": "PRODUTIVIDADE AMBIENTAL AP Rev.00.xlsx",
        },
        "colabs_seed": [
            ("Andre Luiz da Silva Jacaranda", "(96) 99100-0478", "Apontador(a) de Produção Júnior, I", "Projetos"),
            ("Bruno Barbosa Rodrigues", "(96) 99100-3740", "Coordenador(a) de Projetos Junior, I", "Projetos"),
            ("Iara Melissa Barbosa Ferreira", "(96) 99100-6445", "Analista Administrativo Junior, IV", "Projetos"),
            ("Marcelo Tavares Almeida", "(96) 99100-2976", "Técnico(a) Eletrotécnica Junior, I", "Fiscalização"),
            ("Tabita Moura de Farias", "(96) 99100-1091", "Técnico(a) de Meio Ambiente Pleno, VIII", "Ambiental"),
        ],
    },
    "2043": {
        "cod": "2043",
        "nome": "2043 - GOIÁS",
        "uf": "GO",
        "metas": {"Projetos": 5.0, "Fiscalização": 30.0, "Ambiental": 5.0, "SMC": 30.0},
        "tem_smc": False,
        "quadro_ref": 82,
        "padroes_raiz": {
            "Projetos": "PRODUTIVIDADE GO REV.02.xlsx",
            "Fiscalização": "PRODUTIVIDADE FISCALIZAÇÃO GO.xlsx",
            "Ambiental": "PRODUTIVIDADE AMBIENTAL GO.xlsx",
        },
        "colabs_seed": [
            ("Alessandro Mendes Pinto", "(62) 99100-2881", "Técnico(a) Eletrotécnica Pleno, V", "Fiscalização"),
            ("Amanda Silva Reis Machado", "(62) 99100-2155", "Analista Administrativo Pleno, VI", "Projetos"),
            ("Douglas Leonardo Toledo Rocha", "(62) 99100-4405", "Supervisor(a) Eletricista Junior, I", "Fiscalização"),
            ("Jocasta Souza Prado", "(62) 99100-2048", "PS - Engenheiro(a) Florestal, PJ", "Ambiental"),
            ("Monize Kozue Fukurozaki", "(62) 99100-9512", "PS - Coordenador(a) Ambiental, PJ", "Ambiental"),
            ("Weudes Simoes Gontijo", "(62) 99100-5049", "Técnico(a) Eletrotécnica Pleno, V", "Fiscalização"),
        ],
    },
}

ITENS_DEMO = [
    ("Item 01", "PROJETO", "Expurgo"),
    ("Item 05", "PROJETO", "Projeto"),
    ("Item 18", "PROJETO", "SMC Proj. RD"),
    ("Item 19", "PROJETO", "Orçamento"),
    ("Item 21", "ESTUDOS AMBIENTAIS", "Amb. Campo"),
    ("Item 22", "ESTUDOS AMBIENTAIS", "Amb. Dispensa"),
    ("Item 26", "FISCALIZAÇÃO", "Fisc. Campo"),
    ("Item 27", "FISCALIZAÇÃO", "Fisc. BackOffice"),
    ("Item 29", "FISCALIZAÇÃO", "SMC Fisc."),
]


# ==============================================================================
# 2. UTILITÁRIOS DE DATA, FERIADOS E CATEGORIAS
# ==============================================================================

def nome_feriado(dt: date, uf: str):
    ch = (dt.month, dt.day)
    if ch in FERIADOS_NACIONAIS:
        return f"{FERIADOS_NACIONAIS[ch]} (Nacional)"
    reg = FERIADOS_REGIONAIS.get(uf, {})
    if ch in reg:
        return reg[ch]
    return None


def obter_categoria_item(cod_projeto: str, item_cod: str, tipo_serv: str = "") -> str:
    if cod_projeto == "2041" and item_cod in ("Item 18", "Item 29"):
        return "SMC"
    t = str(tipo_serv or "").upper()
    if "AMBIENT" in t or item_cod in ("Item 21", "Item 22"):
        return "Ambiental"
    if "FISCAL" in t or item_cod in ("Item 24", "Item 25", "Item 26", "Item 27"):
        return "Fiscalização"
    return "Projetos"


def obter_semana_qui_qua(dt_ref: date):
    dias_desde_qui = (dt_ref.weekday() - 3) % 7
    qui = dt_ref - timedelta(days=dias_desde_qui)
    return qui, qui + timedelta(days=6)


# ==============================================================================
# 3. BANCO DE DADOS SQLITE
# ==============================================================================

def get_conn():
    conn = sqlite3.connect(DB_PATH, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    return conn


def hash_senha(senha: str) -> str:
    return hashlib.sha256(senha.encode("utf-8")).hexdigest()


def init_db():
    conn = get_conn()
    cur = conn.cursor()

    cur.execute("""
        CREATE TABLE IF NOT EXISTS usuarios (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            senha_hash TEXT NOT NULL,
            nome_completo TEXT NOT NULL,
            iniciais TEXT NOT NULL DEFAULT 'US',
            perfil TEXT NOT NULL DEFAULT 'admin'
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS colaboradores (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            projeto TEXT NOT NULL,
            nome TEXT NOT NULL,
            telefone TEXT NOT NULL DEFAULT '',
            funcao TEXT NOT NULL DEFAULT '',
            disciplina TEXT NOT NULL DEFAULT 'Projetos',
            UNIQUE(projeto, nome)
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS atividades (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            projeto TEXT NOT NULL,
            data TEXT NOT NULL,
            colaborador TEXT NOT NULL,
            tipo_servico TEXT NOT NULL,
            item_contrato TEXT NOT NULL,
            disciplina TEXT NOT NULL,
            etapa TEXT NOT NULL,
            origem_tipo TEXT NOT NULL DEFAULT 'PRODUCAO',
            qtd_projetos INTEGER NOT NULL DEFAULT 0,
            qtd_postes REAL NOT NULL DEFAULT 0,
            qtd_ucs REAL NOT NULL DEFAULT 0,
            qtd_km_amb REAL NOT NULL DEFAULT 0,
            qtd_km_fisc REAL NOT NULL DEFAULT 0,
            arquivo_origem TEXT NOT NULL DEFAULT '',
            atualizado_em TEXT NOT NULL
        )
    """)
    cur.execute("CREATE INDEX IF NOT EXISTS idx_ativ_proj_data ON atividades (projeto, data)")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_ativ_proj_colab ON atividades (projeto, colaborador)")

    cur.execute("""
        CREATE TABLE IF NOT EXISTS conversas_kpi (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            projeto TEXT NOT NULL,
            colaborador TEXT NOT NULL,
            data_conversa TEXT NOT NULL,
            anotacao TEXT NOT NULL,
            registrado_por TEXT NOT NULL,
            registrado_em TEXT NOT NULL,
            editado_em TEXT DEFAULT ''
        )
    """)

    for u, sh, nm, ini, pf in [
        ("caio.santos", hash_senha("204120422043"), "Caio Santos", "CS", "admin"),
        ("admin", hash_senha("afaplan2026"), "Administrador Geral", "AD", "admin"),
    ]:
        cur.execute(
            "INSERT OR IGNORE INTO usuarios (username, senha_hash, nome_completo, iniciais, perfil) VALUES (?, ?, ?, ?, ?)",
            (u, sh, nm, ini, pf),
        )

    for cod_p, cfg in PROJETOS_CONFIG.items():
        for nm, tel, func, disc in cfg["colabs_seed"]:
            cur.execute(
                "INSERT OR IGNORE INTO colaboradores (projeto, nome, telefone, funcao, disciplina) VALUES (?, ?, ?, ?, ?)",
                (cod_p, nm, tel, func, disc),
            )

    conn.commit()
    conn.close()


def salvar_lote_atividades(cod_projeto: str, registros: list, limpar_projeto: bool = True) -> int:
    if not registros:
        return 0
    conn = get_conn()
    cur = conn.cursor()
    agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    if limpar_projeto:
        cur.execute("DELETE FROM atividades WHERE projeto = ?", (cod_projeto,))

    colabs_vistos = set()
    rows_ins = []
    for r in registros:
        disc = r.get("disciplina") or obter_categoria_item(cod_projeto, str(r["item_contrato"]), str(r["tipo_servico"]))
        colabs_vistos.add((r["colaborador"], disc))
        rows_ins.append((
            cod_projeto,
            r["data"],
            r["colaborador"],
            r.get("tipo_servico", "PROJETO"),
            r.get("item_contrato", "Item 05"),
            disc,
            r.get("etapa", "Produção"),
            r.get("origem_tipo", "PRODUCAO"),
            int(r.get("qtd_projetos", 0)),
            float(r.get("qtd_postes", 0.0)),
            float(r.get("qtd_ucs", 0.0)),
            float(r.get("qtd_km_amb", 0.0)),
            float(r.get("qtd_km_fisc", 0.0)),
            r.get("arquivo_origem", ""),
            agora,
        ))

    cur.executemany(
        """
        INSERT INTO atividades (
            projeto, data, colaborador, tipo_servico, item_contrato, disciplina, etapa,
            origem_tipo, qtd_projetos, qtd_postes, qtd_ucs, qtd_km_amb, qtd_km_fisc,
            arquivo_origem, atualizado_em
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        rows_ins,
    )

    for nm, disc in colabs_vistos:
        cur.execute(
            "INSERT OR IGNORE INTO colaboradores (projeto, nome, telefone, funcao, disciplina) VALUES (?, ?, ?, ?, ?)",
            (cod_projeto, nm, "Não informado", "Não informada", disc),
        )

    conn.commit()
    total = len(rows_ins)
    conn.close()
    return total


def carregar_df_projeto(cod_projeto: str) -> pd.DataFrame:
    conn = get_conn()
    df = pd.read_sql_query("SELECT * FROM atividades WHERE projeto = ?", conn, params=(cod_projeto,))
    conn.close()
    if not df.empty:
        df["data_dt"] = pd.to_datetime(df["data"], errors="coerce")
    return df


def listar_colaboradores_projeto(cod_projeto: str) -> list:
    conn = get_conn()
    cur = conn.cursor()
    cur.execute(
        "SELECT nome, telefone, funcao, disciplina FROM colaboradores WHERE projeto = ? ORDER BY nome ASC",
        (cod_projeto,),
    )
    rows = [dict(r) for r in cur.fetchall()]
    conn.close()
    return rows


# ==============================================================================
# 4. MOTOR DE ANALYTICS (PANORAMA GERAL, SEMANAL E INDIVIDUAL)
# ==============================================================================

def _calcular_tabela_picos(df_base: pd.DataFrame, cod_projeto: str, por_disciplina: bool = False, mostrar_origem: bool = False):
    if df_base.empty:
        return []
    df_w = df_base.copy()
    if por_disciplina:
        df_w["grupo"] = df_w["disciplina"]
        df_w["badge"] = df_w["disciplina"]
        df_w["desc"] = ""
    else:
        df_w["grupo"] = df_w["item_contrato"]
        df_w["badge"] = df_w["item_contrato"]
        df_w["desc"] = df_w["item_contrato"].apply(lambda x: DESCRICOES_ITEM.get(x, "Atividade"))

    chaves_dia = ["origem_tipo", "grupo", "data"] if mostrar_origem else ["grupo", "data"]
    grp = df_w.groupby(chaves_dia, as_index=False).agg(
        proj=("qtd_projetos", "sum"),
        postes=("qtd_postes", "sum"),
        ucs=("qtd_ucs", "sum"),
        km_amb=("qtd_km_amb", "sum"),
        disc=("disciplina", "first"),
        badge=("badge", "first"),
        desc=("desc", "first"),
    )

    chaves_loop = ["origem_tipo", "grupo"] if mostrar_origem else ["grupo"]
    saida = []
    for chv, sub in grp.groupby(chaves_loop):
        orig = ("Levantamento" if chv[0] == "LEVANTAMENTO" else "Produção") if mostrar_origem else ""
        sub_p = sub[sub["proj"] > 0]
        dias_reg = len(sub)
        if not sub_p.empty:
            p_min = int(sub_p["proj"].min())
            p_med = round(float(sub_p["proj"].mean()), 1)
            p_max = int(sub_p["proj"].max())
            dt_pico = pd.to_datetime(sub_p.loc[sub_p["proj"].idxmax(), "data"]).strftime("%d/%m/%Y")
        else:
            p_min, p_med, p_max, dt_pico = 0, 0.0, 0, "-"

        disc = str(sub["disc"].iloc[0])
        tot_p = int(sub["proj"].sum())
        tot_po = int(round(float(sub["postes"].sum())))
        tot_uc = int(round(float(sub["ucs"].sum())))
        tot_ka = round(float(sub["km_amb"].sum()), 2)

        if disc == "Ambiental":
            sk = sub[sub["km_amb"] > 0]
            sec_txt = f"KM: Mín: {sk['km_amb'].min():.2f} | Méd: {sk['km_amb'].mean():.2f} | Máx: {sk['km_amb'].max():.2f}".replace(".", ",") if not sk.empty else "-"
            tot_txt = f"{tot_p:,} proj. • {tot_ka:,.2f} km".replace(",", "X").replace(".", ",").replace("X", ".")
        elif disc == "SMC":
            su = sub[sub["ucs"] > 0] if (sub["ucs"] > 0).any() else sub[sub["postes"] > 0]
            col_u = "ucs" if (sub["ucs"] > 0).any() else "postes"
            val_u = tot_uc if tot_uc > 0 else tot_po
            sec_txt = f"UCs: Mín: {int(su[col_u].min())} | Méd: {su[col_u].mean():.1f} | Máx: {int(su[col_u].max())}".replace(".", ",") if not su.empty else "-"
            tot_txt = f"{tot_p:,} proj. • {val_u:,} UCs".replace(",", ".")
        else:
            sp = sub[sub["postes"] > 0]
            sec_txt = f"Postes: Mín: {int(sp['postes'].min())} | Méd: {sp['postes'].mean():.1f} | Máx: {int(sp['postes'].max())}".replace(".", ",") if not sp.empty else "-"
            tot_txt = f"{tot_p:,} proj. • {tot_po:,} post.".replace(",", ".") if tot_po > 0 else f"{tot_p:,} proj.".replace(",", ".")

        saida.append({
            "origem": orig,
            "badge": str(sub["badge"].iloc[0]),
            "desc": str(sub["desc"].iloc[0]),
            "disciplina": disc,
            "dias_reg": dias_reg,
            "proj_txt": f"Mín: {p_min} | Méd: {str(p_med).replace('.', ',')} | Máx: {p_max}",
            "sec_txt": sec_txt,
            "data_pico": dt_pico,
            "total_txt": tot_txt,
            "total_proj": tot_p,
        })

    saida.sort(key=lambda x: x["total_proj"], reverse=True)
    return saida


def _calcular_bloco_graficos(df_slice: pd.DataFrame, cod_projeto: str, por_disciplina: bool = False):
    cfg = PROJETOS_CONFIG[cod_projeto]
    if df_slice.empty:
        return {"kpis": {}, "distribuicao": [], "metas_vs_real": []}

    tot_proj = int(df_slice["qtd_projetos"].sum())
    tot_postes = int(round(float(df_slice["qtd_postes"].sum())))
    tot_ucs = int(round(float(df_slice["qtd_ucs"].sum())))
    tot_km = round(float(df_slice["qtd_km_amb"].sum() + df_slice["qtd_km_fisc"].sum()), 2)
    atuantes = int(df_slice["colaborador"].nunique())
    quadro = max(cfg["quadro_ref"], atuantes)
    pct_atuantes = round((atuantes / max(1, quadro)) * 100.0, 1)

    frentes = []
    aprovs_ativos = []
    for disc, col_v, unid in [
        ("Projetos", "qtd_projetos", "proj"),
        ("Fiscalização", "qtd_postes", "pos"),
        ("SMC", "qtd_ucs", "UCs"),
        ("Ambiental", "qtd_km_amb", "km"),
    ]:
        if disc == "SMC" and not cfg["tem_smc"]:
            continue
        sub_f = df_slice[df_slice["disciplina"] == disc]
        cd = sub_f[["colaborador", "data"]].drop_duplicates().shape[0]
        val_sum = float(sub_f[col_v].sum())
        if disc == "SMC" and val_sum == 0:
            val_sum = float(sub_f["qtd_postes"].sum())
        real_dia = (val_sum / cd) if cd > 0 else 0.0
        meta_v = cfg["metas"][disc]
        aprov = (real_dia / meta_v * 100.0) if meta_v > 0 else 0.0
        if cd > 0:
            aprovs_ativos.append(min(120.0, aprov))
        frentes.append({
            "disciplina": disc,
            "meta": meta_v,
            "real": round(real_dia, 1),
            "aprov": round(aprov, 1),
            "unid": unid,
            "tot_proj": int(sub_f["qtd_projetos"].sum()),
            "tot_postes": int(round(float(sub_f["qtd_postes"].sum()))),
            "tot_ucs": int(round(float(sub_f["qtd_ucs"].sum()))),
            "tot_km": round(float(sub_f["qtd_km_amb"].sum()), 2),
        })

    aprov_geral = round(sum(aprovs_ativos) / len(aprovs_ativos), 1) if aprovs_ativos else 0.0

    df_w = df_slice.copy()
    if por_disciplina:
        df_w["grp_nm"] = df_w["disciplina"]
    else:
        df_w["grp_nm"] = df_w["item_contrato"].apply(lambda x: f"{x} — {DESCRICOES_ITEM.get(x, 'Atividade')}")

    grp_d = df_w.groupby(["grp_nm", "disciplina"], as_index=False).agg(
        proj=("qtd_projetos", "sum"),
        postes=("qtd_postes", "sum"),
        ucs=("qtd_ucs", "sum"),
        km=("qtd_km_amb", "sum"),
    ).sort_values("proj", ascending=False)

    dist = []
    for _, r in grp_d.head(6).iterrows():
        pct = round((r["proj"] / max(1, tot_proj)) * 100.0, 1)
        disc_r = str(r["disciplina"])
        meta_r = cfg["metas"].get(disc_r, 4.5)
        cd_r = max(1, df_w[df_w["grp_nm"] == r["grp_nm"]][["colaborador", "data"]].drop_duplicates().shape[0])
        aprov_r = round(min(350.0, (r["proj"] / cd_r) / meta_r * 100.0), 0)
        dist.append({
            "nome": str(r["grp_nm"]),
            "disciplina": disc_r,
            "proj": int(r["proj"]),
            "postes": int(round(float(r["postes"]))),
            "ucs": int(round(float(r["ucs"]))),
            "km": round(float(r["km"]), 2),
            "pct": pct,
            "aprov": int(aprov_r),
        })

    lider = dist[0] if dist else {"nome": "Sem demanda", "pct": 0.0}
    f_proj = next((f for f in frentes if f["disciplina"] == "Projetos"), {"tot_proj": 0, "tot_postes": 0})
    f_smc = next((f for f in frentes if f["disciplina"] == "SMC"), {"tot_proj": 0, "tot_ucs": 0, "tot_postes": 0})

    return {
        "kpis": {
            "tot_entregas": tot_proj,
            "tot_registros": int(len(df_slice)),
            "tot_postes": tot_postes,
            "tot_ucs": tot_ucs,
            "tot_km": tot_km,
            "atuantes": atuantes,
            "quadro": quadro,
            "pct_atuantes": pct_atuantes,
            "aprov_geral": aprov_geral,
            "lider_nome": lider["nome"],
            "lider_pct": lider["pct"],
            "vol_proj": f_proj["tot_proj"],
            "vol_postes": f_proj["tot_postes"],
            "smc_proj": f_smc["tot_proj"],
            "smc_ucs": f_smc["tot_ucs"] if f_smc["tot_ucs"] > 0 else f_smc["tot_postes"],
        },
        "distribuicao": dist,
        "metas_vs_real": frentes,
    }


def montar_panorama_geral(cod_projeto: str, modo: str = "CONSOLIDADO"):
    cfg = PROJETOS_CONFIG[cod_projeto]
    df_all = carregar_df_projeto(cod_projeto)
    if df_all.empty:
        return {"loaded": False, "projeto": cfg}

    if modo == "PRODUCAO":
        df_base = df_all[df_all["origem_tipo"] == "PRODUCAO"].copy()
        por_disc = False
    elif modo == "LEVANTAMENTO":
        df_base = df_all[df_all["origem_tipo"] == "LEVANTAMENTO"].copy()
        por_disc = True
    else:
        df_base = df_all.copy()
        por_disc = False

    if df_base.empty:
        df_base = df_all.copy()

    dt_min = df_all["data_dt"].min().date()
    dt_max = df_all["data_dt"].max().date()
    total_dias_corridos = (dt_max - dt_min).days + 1
    datas_com_atv = set(df_base["data_dt"].dropna().dt.date.unique())

    dias_trabalhados = len(datas_com_atv)
    fds_e_feriados = 0
    dias_sem_atividade = 0
    for i in range(total_dias_corridos):
        d = dt_min + timedelta(days=i)
        eh_fds = d.weekday() >= 5
        eh_fer = nome_feriado(d, cfg["uf"]) is not None
        if eh_fds or eh_fer:
            fds_e_feriados += 1
        elif d not in datas_com_atv:
            dias_sem_atividade += 1

    fluxo_dia = df_base.groupby("data", as_index=False)["qtd_projetos"].sum()
    if not fluxo_dia.empty:
        r_max = fluxo_dia.loc[fluxo_dia["qtd_projetos"].idxmax()]
        r_min = fluxo_dia.loc[fluxo_dia["qtd_projetos"].idxmin()]
        maior_fluxo = {"data": pd.to_datetime(r_max["data"]).strftime("%d/%m/%Y"), "qtd": int(r_max["qtd_projetos"])}
        menor_fluxo = {"data": pd.to_datetime(r_min["data"]).strftime("%d/%m/%Y"), "qtd": int(r_min["qtd_projetos"])}
        media_dia_geral = round(float(fluxo_dia["qtd_projetos"].mean()), 1)
    else:
        maior_fluxo = {"data": "-", "qtd": 0}
        menor_fluxo = {"data": "-", "qtd": 0}
        media_dia_geral = 0.0

    bloco = _calcular_bloco_graficos(df_base, cod_projeto, por_disciplina=por_disc)
    picos = _calcular_tabela_picos(df_base, cod_projeto, por_disciplina=por_disc, mostrar_origem=False)

    qui_atual, _ = obter_semana_qui_qua(dt_max)
    semanal_atual = montar_gestao_semanal(cod_projeto, qui_atual.strftime("%Y-%m-%d"), modo="CONSOLIDADO")

    return {
        "loaded": True,
        "projeto": cfg,
        "periodo": f"{dt_min.strftime('%d/%m/%Y')} a {dt_max.strftime('%d/%m/%Y')}",
        "estatisticas_calendario": {
            "dias_corridos": total_dias_corridos,
            "dias_trabalhados": dias_trabalhados,
            "fds_e_feriados": fds_e_feriados,
            "dias_sem_atividade": dias_sem_atividade,
            "maior_fluxo": maior_fluxo,
            "menor_fluxo": menor_fluxo,
            "media_dia_geral": media_dia_geral,
        },
        "bloco": bloco,
        "picos": picos,
        "semana_atual": semanal_atual,
    }


def montar_gestao_semanal(cod_projeto: str, semana_qui_iso: str = None, modo: str = "CONSOLIDADO"):
    cfg = PROJETOS_CONFIG[cod_projeto]
    df_all = carregar_df_projeto(cod_projeto)
    if df_all.empty:
        return {"loaded": False, "projeto": cfg}

    datas_u = df_all["data_dt"].dropna().dt.date.unique()
    semanas = sorted({obter_semana_qui_qua(d) for d in datas_u}, reverse=True)
    semanas_fmt = [{"qui": s[0].strftime("%Y-%m-%d"), "qua": s[1].strftime("%Y-%m-%d"), "label": f"{s[0].strftime('%d/%m/%Y')} a {s[1].strftime('%d/%m/%Y')}"} for s in semanas]

    if semana_qui_iso:
        qui_ini = datetime.strptime(semana_qui_iso, "%Y-%m-%d").date()
        qua_fim = qui_ini + timedelta(days=6)
    else:
        qui_ini, qua_fim = semanas[0]

    df_sem_all = df_all[(df_all["data_dt"].dt.date >= qui_ini) & (df_all["data_dt"].dt.date <= qua_fim)].copy()

    if modo == "PRODUCAO":
        df_sem_graf = df_sem_all[df_sem_all["origem_tipo"] == "PRODUCAO"].copy()
        por_disc = False
    elif modo == "LEVANTAMENTO":
        df_sem_graf = df_sem_all[df_sem_all["origem_tipo"] == "LEVANTAMENTO"].copy()
        por_disc = True
    else:
        df_sem_graf = df_sem_all.copy()
        por_disc = False

    bloco = _calcular_bloco_graficos(df_sem_graf if not df_sem_graf.empty else df_sem_all, cod_projeto, por_disciplina=por_disc)

    dias_lbl = ["Qui", "Sex", "Sáb", "Dom", "Seg", "Ter", "Qua"]
    datas_sem = [qui_ini + timedelta(days=i) for i in range(7)]
    base_atuantes = max(1, int(df_sem_all["colaborador"].nunique()))
    serie_diaria = []
    feriados_sem = []

    for i, d in enumerate(datas_sem):
        d_iso = d.strftime("%Y-%m-%d")
        fer = nome_feriado(d, cfg["uf"])
        if fer:
            feriados_sem.append({"data": d.strftime("%d/%m"), "nome": fer})
        qtd_c = int(df_sem_all[df_sem_all["data"] == d_iso]["colaborador"].nunique())
        pct = round(min(100.0, (qtd_c / base_atuantes) * 100.0), 0)
        serie_diaria.append({
            "dia": dias_lbl[i],
            "data_curta": d.strftime("%d/%m"),
            "data_iso": d_iso,
            "pct": int(pct),
            "feriado": fer,
            "eh_fds": d.weekday() >= 5,
        })

    colabs_db = [c["nome"] for c in listar_colaboradores_projeto(cod_projeto)]
    colabs_df = df_all["colaborador"].dropna().unique().tolist()
    todos_colabs = sorted(set(colabs_db + colabs_df))

    matriz = []
    for nm in todos_colabs:
        sub_c = df_sem_all[df_sem_all["colaborador"] == nm]
        celulas = []
        dias_atv = 0
        fez_prod = False
        fez_lev = False
        s_proj = 0
        s_post = 0
        s_ucs = 0
        s_km = 0.0

        for d in datas_sem:
            d_iso = d.strftime("%Y-%m-%d")
            fer = nome_feriado(d, cfg["uf"])
            if fer:
                celulas.append({"tipo": "FERIADO", "feriado": fer, "tarefas": []})
                continue
            sub_d = sub_c[sub_c["data"] == d_iso]
            if sub_d.empty:
                celulas.append({"tipo": "SEM_ACAO" if d.weekday() < 5 else "FDS", "tarefas": []})
                continue

            dias_atv += 1
            tarefas = []
            for (orig_t, item_c, disc_c), sg in sub_d.groupby(["origem_tipo", "item_contrato", "disciplina"]):
                qp = int(sg["qtd_projetos"].sum())
                qpo = int(round(float(sg["qtd_postes"].sum())))
                quc = int(round(float(sg["qtd_ucs"].sum())))
                qka = round(float(sg["qtd_km_amb"].sum()), 2)
                qkf = round(float(sg["qtd_km_fisc"].sum()), 2)
                s_proj += qp
                s_post += qpo
                s_ucs += quc
                s_km += (qka + qkf)
                eh_l = (orig_t == "LEVANTAMENTO")
                if eh_l:
                    fez_lev = True
                else:
                    fez_prod = True

                partes = [f"{qp} proj."]
                if disc_c == "Ambiental" and qka > 0:
                    partes.append(f"{str(qka).replace('.', ',')} km")
                elif disc_c == "SMC" and (quc > 0 or qpo > 0):
                    partes.append(f"{quc if quc > 0 else qpo} UCs")
                elif qpo > 0:
                    partes.append(f"{qpo} post.")
                elif qkf > 0:
                    partes.append(f"{str(qkf).replace('.', ',')} km")

                tarefas.append({
                    "origem": "Levantamento" if eh_l else "Projetos",
                    "badge": f"Lev. • {disc_c}" if eh_l else f"Proj. • {item_c}",
                    "disciplina": disc_c,
                    "eh_lev": eh_l,
                    "metrica": " • ".join(partes),
                })
            celulas.append({"tipo": "ATIVO", "tarefas": tarefas})

        origs = []
        if fez_prod:
            origs.append("Projetos")
        if fez_lev:
            origs.append("Levantamento")
        resumo_met = f"{s_proj} proj."
        if s_post > 0:
            resumo_met += f" • {s_post} post."
        if s_ucs > 0:
            resumo_met += f" • {s_ucs} UCs"
        if s_km > 0:
            resumo_met += f" • {s_km:.1f} km".replace(".", ",")

        matriz.append({
            "colaborador": nm,
            "celulas": celulas,
            "dias_ativos": dias_atv,
            "origens": " + ".join(origs) if origs else "Sem Ação",
            "resumo_metrica": resumo_met if dias_atv > 0 else "",
        })

    return {
        "loaded": True,
        "projeto": cfg,
        "semanas_disponiveis": semanas_fmt,
        "semana_selecionada": {"qui": qui_ini.strftime("%Y-%m-%d"), "qua": qua_fim.strftime("%Y-%m-%d"), "label": f"{qui_ini.strftime('%d/%m/%Y')} a {qua_fim.strftime('%d/%m/%Y')}"},
        "bloco": bloco,
        "serie_diaria": serie_diaria,
        "feriados_semana": feriados_sem,
        "matriz": matriz,
    }


def montar_aproveitamento_individual(cod_projeto: str, colaborador: str = None, tipo_filtro: str = "7d", semana_qui: str = None, dia_especifico: str = None):
    cfg = PROJETOS_CONFIG[cod_projeto]
    df_all = carregar_df_projeto(cod_projeto)
    colabs = listar_colaboradores_projeto(cod_projeto)
    if not colabs and not df_all.empty:
        colabs = [{"nome": n, "telefone": "Não informado", "funcao": "Não informada", "disciplina": "Projetos"} for n in sorted(df_all["colaborador"].unique())]
    if not colabs:
        return {"loaded": False, "projeto": cfg}

    if not colaborador or not any(c["nome"] == colaborador for c in colabs):
        colaborador = colabs[0]["nome"]

    ficha = next((c for c in colabs if c["nome"] == colaborador), colabs[0])
    df_c = df_all[df_all["colaborador"] == colaborador].copy() if not df_all.empty else pd.DataFrame()

    semanas = []
    if not df_all.empty:
        datas_u = df_all["data_dt"].dropna().dt.date.unique()
        semanas = [{"qui": s[0].strftime("%Y-%m-%d"), "label": f"{s[0].strftime('%d/%m/%Y')} a {s[1].strftime('%d/%m/%Y')}"} for s in sorted({obter_semana_qui_qua(d) for d in datas_u}, reverse=True)]

    dias_prod = int(df_c[df_c["origem_tipo"] == "PRODUCAO"]["data"].nunique()) if not df_c.empty else 0
    dias_lev = int(df_c[df_c["origem_tipo"] == "LEVANTAMENTO"]["data"].nunique()) if not df_c.empty else 0
    picos_ind = _calcular_tabela_picos(df_c, cod_projeto, por_disciplina=False, mostrar_origem=True) if not df_c.empty else []

    if not df_c.empty:
        dt_ref = df_c["data_dt"].max().date()
        if tipo_filtro == "dia" and dia_especifico:
            dt_ini = dt_fim = datetime.strptime(dia_especifico, "%Y-%m-%d").date()
            lbl_per = f"Dia específico: {dt_ini.strftime('%d/%m/%Y')}"
        elif tipo_filtro == "semana" and semana_qui:
            dt_ini = datetime.strptime(semana_qui, "%Y-%m-%d").date()
            dt_fim = dt_ini + timedelta(days=6)
            lbl_per = f"Semana: {dt_ini.strftime('%d/%m/%Y')} a {dt_fim.strftime('%d/%m/%Y')}"
        else:
            dt_ini = dt_ref - timedelta(days=6)
            dt_fim = dt_ref
            lbl_per = f"Últimos 7 dias: {dt_ini.strftime('%d/%m/%Y')} a {dt_fim.strftime('%d/%m/%Y')}"
        df_per = df_c[(df_c["data_dt"].dt.date >= dt_ini) & (df_c["data_dt"].dt.date <= dt_fim)].sort_values("data", ascending=False)
    else:
        lbl_per = "Sem atividades"
        df_per = pd.DataFrame()

    atividades_per = []
    for _, r in df_per.iterrows():
        atividades_per.append({
            "data": pd.to_datetime(r["data"]).strftime("%d/%m/%Y"),
            "data_iso": str(r["data"]),
            "origem": "Levantamento" if r["origem_tipo"] == "LEVANTAMENTO" else "Produção",
            "item": str(r["item_contrato"]),
            "disciplina": str(r["disciplina"]),
            "etapa": str(r["etapa"]),
            "projetos": int(r["qtd_projetos"]),
            "postes": int(round(float(r["qtd_postes"]))),
            "ucs": int(round(float(r["qtd_ucs"]))),
            "km": round(float(r["qtd_km_amb"] + r["qtd_km_fisc"]), 2),
        })

    conn = get_conn()
    cur = conn.cursor()
    cur.execute(
        "SELECT id, data_conversa, anotacao, registrado_por, registrado_em, editado_em FROM conversas_kpi WHERE projeto = ? AND colaborador = ? ORDER BY data_conversa DESC, id DESC",
        (cod_projeto, colaborador),
    )
    conversas = [dict(r) for r in cur.fetchall()]
    conn.close()

    return {
        "loaded": True,
        "projeto": cfg,
        "colaboradores": colabs,
        "ficha": ficha,
        "dias_prod": dias_prod,
        "dias_lev": dias_lev,
        "picos": picos_ind,
        "semanas": semanas,
        "periodo_label": lbl_per,
        "atividades_periodo": atividades_per,
        "conversas": conversas,
    }


# ==============================================================================
# 5. MOTOR DE EXTRAÇÃO (ARQUIVOS RAIZ + BASE), GERAÇÃO DE IMAGENS JPEG E PDFs
# ==============================================================================

ULTIMAS_EXTRACOES = {}


def _ler_planilha_generica(caminho_arq: str, cod_projeto: str, disc_hint: str = None) -> list:
    nome_arq = os.path.basename(caminho_arq)
    registros = []
    try:
        if caminho_arq.lower().endswith(".csv"):
            df = pd.read_csv(caminho_arq, sep=None, engine="python")
            dfs = [("CSV", df)]
        else:
            xls = pd.ExcelFile(caminho_arq)
            abas_alvo = ["BASE_ATIVIDADES"] if "BASE_ATIVIDADES" in xls.sheet_names else xls.sheet_names[:4]
            dfs = [(ab, pd.read_excel(caminho_arq, sheet_name=ab)) for ab in abas_alvo]
    except Exception:
        return registros

    for aba_nm, df in dfs:
        if df is None or df.empty:
            continue
        cols_up = {str(c).strip().upper(): c for c in df.columns}
        col_data = next((cols_up[k] for k in cols_up if "DATA" in k or "TERMINO" in k or "TÉRMINO" in k), None)
        col_colab = next((cols_up[k] for k in cols_up if "COLABORADOR" in k or "TECNICO" in k or "TÉCNICO" in k or "PROJETISTA" in k or "LEVANTADOR" in k), None)
        if not col_data or not col_colab:
            continue

        col_item = next((cols_up[k] for k in cols_up if "ITEM" in k), None)
        col_tipo = next((cols_up[k] for k in cols_up if "TIPO" in k or "DISCIPLINA" in k), None)
        col_etapa = next((cols_up[k] for k in cols_up if "ETAPA" in k), None)
        col_proj = next((cols_up[k] for k in cols_up if "QTD_PROJET" in k or "PROJETOS" in k), None)
        col_post = next((cols_up[k] for k in cols_up if "POSTE" in k), None)
        col_uc = next((cols_up[k] for k in cols_up if "UC" in k), None)
        col_km = next((cols_up[k] for k in cols_up if "KM" in k), None)

        for _, r in df.iterrows():
            dt = pd.to_datetime(r.get(col_data), errors="coerce", dayfirst=True)
            if pd.isna(dt):
                continue
            colab = str(r.get(col_colab) or "").strip()
            if not colab or colab.lower() == "nan":
                continue
            item_c = str(r.get(col_item) or "Item 05").strip() if col_item else "Item 05"
            tipo_s = str(r.get(col_tipo) or (disc_hint or "PROJETO")).strip() if col_tipo else (disc_hint or "PROJETO")
            etapa = str(r.get(col_etapa) or aba_nm).strip() if col_etapa else aba_nm
            eh_lev = ("LEV" in etapa.upper()) or ("LEV" in nome_arq.upper())
            disc = disc_hint or obter_categoria_item(cod_projeto, item_c, tipo_s)

            qp = int(round(float(pd.to_numeric(r.get(col_proj), errors="coerce") or 1))) if col_proj else 1
            qpo = float(pd.to_numeric(r.get(col_post), errors="coerce") or 0) if col_post else 0.0
            quc = float(pd.to_numeric(r.get(col_uc), errors="coerce") or 0) if col_uc else 0.0
            qkm = float(pd.to_numeric(r.get(col_km), errors="coerce") or 0) if col_km else 0.0

            registros.append({
                "data": dt.strftime("%Y-%m-%d"),
                "colaborador": colab,
                "tipo_servico": tipo_s,
                "item_contrato": item_c,
                "disciplina": disc,
                "etapa": etapa,
                "origem_tipo": "LEVANTAMENTO" if eh_lev else "PRODUCAO",
                "qtd_projetos": max(1, qp),
                "qtd_postes": qpo,
                "qtd_ucs": quc,
                "qtd_km_amb": qkm if disc == "Ambiental" else 0.0,
                "qtd_km_fisc": qkm if disc == "Fiscalização" else 0.0,
                "arquivo_origem": nome_arq,
            })
    return registros


def _gerar_dados_simulados(cod_projeto: str) -> list:
    cfg = PROJETOS_CONFIG[cod_projeto]
    rng = random.Random(int(cod_projeto) + 2026)
    hoje = date.today()
    itens_val = [it for it in ITENS_DEMO if cfg["tem_smc"] or it[0] not in ("Item 18", "Item 29")]
    regs = []
    for offset in range(38, -1, -1):
        dt = hoje - timedelta(days=offset)
        if dt.weekday() >= 5 or nome_feriado(dt, cfg["uf"]):
            continue
        dt_str = dt.strftime("%Y-%m-%d")
        for nm, _, _, _ in cfg["colabs_seed"]:
            if rng.random() < 0.14:
                continue
            for _ in range(2 if rng.random() < 0.35 else 1):
                item_c, tipo_s, etapa = rng.choice(itens_val)
                disc = obter_categoria_item(cod_projeto, item_c, tipo_s)
                regs.append({
                    "data": dt_str,
                    "colaborador": nm,
                    "tipo_servico": tipo_s,
                    "item_contrato": item_c,
                    "disciplina": disc,
                    "etapa": etapa,
                    "origem_tipo": "PRODUCAO",
                    "qtd_projetos": rng.randint(2, 8),
                    "qtd_postes": rng.randint(15, 60) if disc in ("Projetos", "Fiscalização") else 0,
                    "qtd_ucs": rng.randint(35, 110) if disc == "SMC" else 0,
                    "qtd_km_amb": round(rng.uniform(2.2, 9.4), 2) if disc == "Ambiental" else 0.0,
                    "qtd_km_fisc": round(rng.uniform(1.5, 5.5), 2) if disc == "Fiscalização" else 0.0,
                    "arquivo_origem": f"BASE_SIMULADA_{cod_projeto}",
                })
            if rng.random() < 0.42:
                item_c, tipo_s, etapa = rng.choice(itens_val)
                disc = obter_categoria_item(cod_projeto, item_c, tipo_s)
                regs.append({
                    "data": dt_str,
                    "colaborador": nm,
                    "tipo_servico": tipo_s,
                    "item_contrato": item_c,
                    "disciplina": disc,
                    "etapa": f"Lev. {etapa}",
                    "origem_tipo": "LEVANTAMENTO",
                    "qtd_projetos": rng.randint(1, 4),
                    "qtd_postes": rng.randint(10, 42),
                    "qtd_ucs": 0,
                    "qtd_km_amb": 0.0,
                    "qtd_km_fisc": 0.0,
                    "arquivo_origem": f"BASE_LEV_{cod_projeto}",
                })
    return regs


def _gerar_imagem_resumo_jpeg(cod_projeto: str, df_dados: pd.DataFrame, caminho_jpg: str, titulo: str):
    if not HAS_MPL or df_dados.empty:
        return False
    cfg = PROJETOS_CONFIG[cod_projeto]
    fig, axes = plt.subplots(1, 2, figsize=(12, 4.8), dpi=140)
    fig.patch.set_facecolor("#FFFFFF")
    fig.suptitle(f"AFAPLAN — {titulo} | Projeto {cfg['nome']}", fontsize=13, fontweight="bold", color="#0E2841")

    g1 = df_dados.groupby("disciplina")["qtd_projetos"].sum().sort_values(ascending=False)
    cores_map = {"Projetos": "#1560BD", "Fiscalização": "#C55A11", "Ambiental": "#2E7D32", "SMC": "#5B3A70"}
    cores = [cores_map.get(k, "#64748B") for k in g1.index]
    axes[0].pie(g1.values, labels=g1.index, autopct="%1.1f%%", colors=cores, wedgeprops=dict(width=0.45))
    axes[0].set_title("Participação por Disciplina (% Volume)", fontsize=10, fontweight="bold", color="#0E2841")

    g2 = df_dados.groupby("data")["qtd_projetos"].sum().sort_index().tail(10)
    lbls = [pd.to_datetime(d).strftime("%d/%m") for d in g2.index]
    axes[1].plot(lbls, g2.values, marker="o", color="#1560BD", linewidth=2.5)
    axes[1].fill_between(range(len(lbls)), g2.values, alpha=0.12, color="#1560BD")
    axes[1].set_title("Evolução Diária de Entregas", fontsize=10, fontweight="bold", color="#0E2841")
    axes[1].grid(True, linestyle="--", alpha=0.4)
    axes[1].tick_params(axis="x", rotation=25)

    plt.tight_layout(rect=[0, 0, 1, 0.93])
    plt.savefig(caminho_jpg, format="jpeg", dpi=140)
    plt.close(fig)
    return True


def _gerar_pdf_relatorio(cod_projeto: str, df_dados: pd.DataFrame, caminho_pdf: str, tipo_rel: str, caminho_img: str = None):
    if not HAS_RL:
        return False
    cfg = PROJETOS_CONFIG[cod_projeto]
    c = rl_canvas.Canvas(caminho_pdf, pagesize=landscape(A4))
    w, h = landscape(A4)

    c.setFillColor(rl_colors.HexColor("#0E2841"))
    c.rect(0, h - 58, w, 58, fill=1, stroke=0)
    c.setFillColor(rl_colors.white)
    c.setFont("Helvetica-Bold", 15)
    c.drawString(28, h - 34, f"AFAPLAN — RELATÓRIO {tipo_rel.upper()} DE KPI | {cfg['nome']}")
    c.setFont("Helvetica", 9.5)
    c.drawString(28, h - 49, f"Gerado em {datetime.now().strftime('%d/%m/%Y às %H:%M')} | Metas Diárias ({cfg['uf']}): Projetos {cfg['metas']['Projetos']} | Postes {int(cfg['metas']['Fiscalização'])} | Ambiental {cfg['metas']['Ambiental']} km")

    tot_p = int(df_dados["qtd_projetos"].sum()) if not df_dados.empty else 0
    tot_po = int(round(float(df_dados["qtd_postes"].sum()))) if not df_dados.empty else 0
    tot_uc = int(round(float(df_dados["qtd_ucs"].sum()))) if not df_dados.empty else 0
    tot_km = round(float(df_dados["qtd_km_amb"].sum() + df_dados["qtd_km_fisc"].sum()), 2) if not df_dados.empty else 0.0
    colabs_n = int(df_dados["colaborador"].nunique()) if not df_dados.empty else 0

    c.setFillColor(rl_colors.HexColor("#0E2841"))
    c.setFont("Helvetica-Bold", 11)
    c.drawString(28, h - 82, f"Totais do Período:  {tot_p:,} Projetos  |  {tot_po:,} Postes  |  {tot_uc:,} UCs  |  {tot_km:,.2f} KM  |  {colabs_n} Colaboradores Atuantes".replace(",", "."))

    y_cursor = h - 100
    if caminho_img and os.path.exists(caminho_img):
        c.drawImage(ImageReader(caminho_img), 28, h - 350, width=w - 56, height=240, preserveAspectRatio=True, anchor="c")
        y_cursor = h - 370

    if not df_dados.empty:
        c.setFont("Helvetica-Bold", 10.5)
        c.drawString(28, y_cursor, "Resumo por Colaborador (Top 10):")
        y_cursor -= 16
        top_c = df_dados.groupby("colaborador", as_index=False).agg(
            proj=("qtd_projetos", "sum"), postes=("qtd_postes", "sum"), km=("qtd_km_amb", "sum")
        ).sort_values("proj", ascending=False).head(10)
        c.setFont("Helvetica", 9)
        for _, r in top_c.iterrows():
            if y_cursor < 40:
                break
            c.drawString(34, y_cursor, f"• {r['colaborador']} — {int(r['proj'])} proj. | {int(round(r['postes']))} postes | {r['km']:.2f} km")
            y_cursor -= 14

    c.save()
    return True


def processar_extracao_completa(cod_projeto: str, arqs_raiz_map: dict, arqs_base_list: list, simular: bool = False):
    cfg = PROJETOS_CONFIG[cod_projeto]
    run_id = datetime.now().strftime("%Y%m%d_%H%M%S")
    run_dir = os.path.join(WORKSPACE_DIR, cod_projeto, run_id)
    dir_raiz_in = os.path.join(run_dir, "raiz_in")
    dir_base_in = os.path.join(run_dir, "base_in")
    dir_raiz_out = os.path.join(run_dir, "raiz_atualizados")
    dir_midias = os.path.join(run_dir, "imagens_e_pdfs")
    for p in (dir_raiz_in, dir_base_in, dir_raiz_out, dir_midias):
        os.makedirs(p, exist_ok=True)

    registros = []
    hoje_str = date.today().strftime("%Y_%m_%d")

    if simular:
        registros = _gerar_dados_simulados(cod_projeto)
    else:
        for fs in arqs_base_list:
            dest = os.path.join(dir_base_in, fs.filename)
            fs.save(dest)
            registros.extend(_ler_planilha_generica(dest, cod_projeto))

        for disc, fs in arqs_raiz_map.items():
            dest = os.path.join(dir_raiz_in, f"{disc}_{fs.filename}")
            fs.save(dest)
            if not registros:
                registros.extend(_ler_planilha_generica(dest, cod_projeto, disc_hint=disc))

        if not registros:
            registros = _gerar_dados_simulados(cod_projeto)

    df_ext = pd.DataFrame(registros)

    arqs_raiz_out = {}
    for disc, nome_padrao in cfg["padroes_raiz"].items():
        sub = df_ext[df_ext["disciplina"] == disc] if not df_ext.empty else pd.DataFrame()
        nome_final = f"{hoje_str} - {nome_padrao}"
        caminho_out = os.path.join(dir_raiz_out, nome_final)

        if disc in arqs_raiz_map and not simular:
            orig_path = os.path.join(dir_raiz_in, f"{disc}_{arqs_raiz_map[disc].filename}")
            if os.path.exists(orig_path) and orig_path.lower().endswith(".xlsx"):
                shutil.copy2(orig_path, caminho_out)
                try:
                    with pd.ExcelWriter(caminho_out, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                        sub.to_excel(writer, sheet_name="BASE_EXTRAIDA", index=False)
                except Exception:
                    with pd.ExcelWriter(caminho_out, engine="openpyxl") as writer:
                        sub.to_excel(writer, sheet_name="BASE_EXTRAIDA", index=False)
            else:
                with pd.ExcelWriter(caminho_out, engine="openpyxl") as writer:
                    sub.to_excel(writer, sheet_name="BASE_EXTRAIDA", index=False)
        else:
            with pd.ExcelWriter(caminho_out, engine="openpyxl") as writer:
                sub.to_excel(writer, sheet_name="BASE_EXTRAIDA", index=False)

        arqs_raiz_out[disc] = {"nome": nome_final, "caminho": caminho_out, "registros": int(len(sub))}

    midias_out = {}
    jpg_prod = os.path.join(dir_midias, f"{hoje_str}_GRAFICO_PROJETOS_{cod_projeto}_{cfg['uf']}.jpg")
    jpg_lev = os.path.join(dir_midias, f"{hoje_str}_GRAFICO_LEVANTAMENTO_{cod_projeto}_{cfg['uf']}.jpg")
    if _gerar_imagem_resumo_jpeg(cod_projeto, df_ext[df_ext["origem_tipo"] == "PRODUCAO"], jpg_prod, "Aproveitamento por Item de Contrato (Produção)"):
        midias_out["img_projetos"] = {"label": "🖼️ Imagem JPEG — Projetos (Produção)", "nome": os.path.basename(jpg_prod), "caminho": jpg_prod}
    df_l = df_ext[df_ext["origem_tipo"] == "LEVANTAMENTO"]
    if _gerar_imagem_resumo_jpeg(cod_projeto, df_l if not df_l.empty else df_ext, jpg_lev, "Aproveitamento de Levantamento por Disciplina"):
        midias_out["img_levantamento"] = {"label": "🖼️ Imagem JPEG — Levantadores", "nome": os.path.basename(jpg_lev), "caminho": jpg_lev}

    for tipo_k, tipo_lbl in [("pdf_semanal", "Semanal"), ("pdf_mensal", "Mensal"), ("pdf_diario", "Diário")]:
        p_pdf = os.path.join(dir_midias, f"{hoje_str}_RELATORIO_{tipo_lbl.upper()}_{cod_projeto}_{cfg['uf']}.pdf")
        if _gerar_pdf_relatorio(cod_projeto, df_ext, p_pdf, tipo_lbl, caminho_img=jpg_prod):
            midias_out[tipo_k] = {"label": f"📄 Relatório PDF — {tipo_lbl}", "nome": os.path.basename(p_pdf), "caminho": p_pdf}

    zip_all = os.path.join(run_dir, f"{hoje_str}_PACOTE_COMPLETO_{cod_projeto}_{cfg['uf']}.zip")
    with zipfile.ZipFile(zip_all, "w", zipfile.ZIP_DEFLATED) as zf:
        for info in arqs_raiz_out.values():
            if os.path.exists(info["caminho"]):
                zf.write(info["caminho"], os.path.join("ARQUIVOS_RAIZ", info["nome"]))
        for info in midias_out.values():
            if os.path.exists(info["caminho"]):
                zf.write(info["caminho"], os.path.join("IMAGENS_E_PDFS", info["nome"]))

    ULTIMAS_EXTRACOES[cod_projeto] = {
        "run_id": run_id,
        "registros": registros,
        "arqs_raiz": arqs_raiz_out,
        "midias": midias_out,
        "zip_all": {"nome": os.path.basename(zip_all), "caminho": zip_all},
    }
    return ULTIMAS_EXTRACOES[cod_projeto]


app = Flask(__name__)

HTML_FRONTEND = '<!DOCTYPE html>\n<html lang="pt-BR">\n<head>\n<meta charset="UTF-8">\n<meta name="viewport" content="width=device-width, initial-scale=1.0">\n<title>Sistema de Gestão de KPI — Afaplan</title>\n<style>\n  :root {\n    --navy: #0E2841;\n    --blue: #1560BD;\n    --blue-hover: #0F4C9A;\n    --bg: #F1F5F9;\n    --card: #FFFFFF;\n    --border: #CBD5E1;\n    --text: #0E2841;\n    --muted: #475569;\n    --green: #2E7D32;\n    --orange: #C55A11;\n    --purple: #5B3A70;\n    --cyan: #0284C7;\n  }\n  * { box-sizing: border-box; margin: 0; padding: 0; }\n  body { font-family: "Segoe UI", system-ui, Arial, sans-serif; background: var(--bg); color: var(--text); line-height: 1.4; }\n\n  #login-screen { min-height: 100vh; display: flex; align-items: center; justify-content: center; padding: 20px; }\n  .login-card { background: var(--card); border: 1px solid var(--border); border-radius: 10px; box-shadow: 0 8px 24px rgba(14,40,65,0.10); width: 100%; max-width: 440px; overflow: hidden; }\n  .login-head { background: var(--navy); color: #fff; padding: 22px 24px; text-align: center; }\n  .login-head h2 { font-size: 1.15rem; font-weight: 800; margin-top: 8px; }\n  .login-head p { font-size: 0.82rem; opacity: 0.85; margin-top: 4px; }\n  .login-body { padding: 24px; }\n  .form-group { margin-bottom: 13px; }\n  .form-group label { display: block; font-size: 0.83rem; font-weight: 700; margin-bottom: 4px; color: var(--text); }\n  .form-control { width: 100%; padding: 8px 11px; border: 1px solid #94A3B8; border-radius: 6px; font-size: 0.90rem; color: var(--text); background: #fff; font-family: inherit; }\n  .form-control:focus { outline: none; border-color: var(--blue); box-shadow: 0 0 0 2px rgba(21,96,189,0.15); }\n  .btn { display: inline-flex; align-items: center; justify-content: center; gap: 6px; padding: 8px 15px; border-radius: 6px; font-size: 0.86rem; font-weight: 700; cursor: pointer; border: 1px solid #94A3B8; background: #fff; color: var(--text); text-decoration: none; transition: all 0.15s; }\n  .btn:hover { background: #E2E8F0; border-color: var(--blue); }\n  .btn-primary { background: var(--blue); color: #fff; border-color: var(--blue); }\n  .btn-primary:hover { background: var(--blue-hover); color: #fff; }\n  .btn-navy { background: var(--navy); color: #fff; border-color: var(--navy); }\n  .btn-navy:hover { background: #1E3A5F; color: #fff; }\n  .btn-green { background: var(--green); color: #fff; border-color: var(--green); }\n  .btn-danger { background: #FEE2E2; color: #991B1B; border-color: #FCA5A5; }\n  .btn-danger:hover { background: #FECACA; }\n  .btn-full { width: 100%; }\n  .btn-sm { padding: 5px 10px; font-size: 0.78rem; }\n  .alert-err { background: #FEE2E2; color: #991B1B; border: 1px solid #FCA5A5; padding: 8px 12px; border-radius: 6px; font-size: 0.84rem; margin-bottom: 12px; display: none; }\n\n  #app-shell { display: none; max-width: 1320px; margin: 0 auto; padding: 14px 18px 40px 18px; }\n  .top-banner { display: flex; align-items: center; justify-content: space-between; background: var(--card); border: 1px solid var(--border); border-radius: 8px 8px 0 0; padding: 12px 22px; flex-wrap: wrap; gap: 12px; }\n  .brand-area { display: flex; align-items: center; gap: 18px; }\n  .banner-title { font-size: 1.16rem; font-weight: 800; color: var(--navy); }\n  .user-area { display: flex; align-items: center; gap: 12px; }\n  .user-pill { display: flex; align-items: center; gap: 8px; background: #F8FAFC; border: 1px solid var(--border); padding: 5px 12px; border-radius: 20px; font-size: 0.82rem; }\n  .user-avatar { width: 26px; height: 26px; border-radius: 50%; background: var(--navy); color: #fff; display: flex; align-items: center; justify-content: center; font-weight: 800; font-size: 0.74rem; }\n\n  .main-tabs { display: flex; gap: 4px; background: #E2E8F0; padding: 8px 12px 0 12px; border-left: 1px solid var(--border); border-right: 1px solid var(--border); border-bottom: 3px solid var(--navy); flex-wrap: wrap; }\n  .main-tab { padding: 10px 22px; border-radius: 8px 8px 0 0; font-size: 0.90rem; font-weight: 700; cursor: pointer; border: 1px solid #94A3B8; border-bottom: none; background: #F8FAFC; color: var(--navy); display: flex; align-items: center; gap: 7px; }\n  .main-tab:hover { background: #E6F0FA; }\n  .main-tab.active { background: var(--navy); color: #fff; border-color: var(--navy); }\n  .tab-dot { width: 8px; height: 8px; border-radius: 50%; display: inline-block; }\n  .dot-ok { background: #22C55E; }\n  .dot-lock { background: #F59E0B; }\n\n  .main-content { background: var(--card); border: 1px solid var(--border); border-top: none; border-radius: 0 0 8px 8px; padding: 20px 24px; box-shadow: 0 2px 8px rgba(14,40,65,0.06); }\n\n  .submenu-bar { display: flex; gap: 8px; flex-wrap: wrap; padding-bottom: 14px; margin-bottom: 18px; border-bottom: 1px solid #E2E8F0; }\n  .submenu-btn { padding: 8px 16px; border-radius: 6px; font-size: 0.83rem; font-weight: 700; cursor: pointer; border: 1px solid #CBD5E1; background: #F8FAFC; color: var(--navy); }\n  .submenu-btn:hover { background: #E6F0FA; border-color: var(--blue); }\n  .submenu-btn.active { background: var(--blue); color: #fff; border-color: var(--blue); }\n\n  .radio-row { display: flex; align-items: center; gap: 16px; flex-wrap: wrap; margin-bottom: 14px; font-size: 0.86rem; font-weight: 600; }\n  .radio-opt { display: inline-flex; align-items: center; gap: 6px; cursor: pointer; }\n  .radio-opt input { accent-color: var(--blue); width: 15px; height: 15px; }\n\n  .sec-title { font-size: 1.04rem; font-weight: 800; color: var(--navy); margin-bottom: 4px; }\n  .sec-sub { font-size: 0.81rem; color: var(--muted); margin-bottom: 12px; }\n\n  .kpi-grid { display: grid; grid-template-columns: repeat(4, 1fr); gap: 12px; margin-bottom: 14px; }\n  .kpi-grid-6 { display: grid; grid-template-columns: repeat(6, 1fr); gap: 10px; margin-bottom: 16px; }\n  .kpi-card { background: #fff; border: 1px solid var(--border); border-radius: 8px; padding: 12px 14px; box-shadow: 0 1px 3px rgba(14,40,65,0.05); }\n  .kpi-card .k-lbl { font-size: 0.70rem; font-weight: 800; color: var(--muted); text-transform: uppercase; letter-spacing: 0.3px; }\n  .kpi-card .k-val { font-size: 1.38rem; font-weight: 800; color: var(--navy); margin: 3px 0; line-height: 1.15; }\n  .kpi-card .k-sub { font-size: 0.77rem; color: var(--muted); }\n\n  .charts-2col { display: grid; grid-template-columns: 1.15fr 1fr; gap: 16px; margin-bottom: 18px; }\n  .chart-card { background: #fff; border: 1px solid var(--border); border-radius: 8px; padding: 15px 17px; }\n  .chart-title { font-size: 0.90rem; font-weight: 800; color: var(--navy); margin-bottom: 10px; }\n  .dist-row { display: flex; align-items: center; justify-content: space-between; gap: 10px; margin-bottom: 9px; font-size: 0.80rem; }\n  .dist-bar-bg { flex: 1; height: 11px; background: #E2E8F0; border-radius: 6px; overflow: hidden; }\n  .dist-bar-fill { height: 100%; border-radius: 6px; }\n  .badge-aprov { padding: 2px 8px; border-radius: 10px; font-size: 0.72rem; font-weight: 800; color: #fff; white-space: nowrap; }\n\n  .table-wrap { width: 100%; overflow-x: auto; border: 1px solid var(--border); border-radius: 8px; margin-bottom: 16px; }\n  table.afa-table { width: 100%; border-collapse: collapse; font-size: 0.82rem; background: #fff; }\n  table.afa-table thead th { background: var(--navy); color: #fff; font-weight: 700; padding: 9px 7px; border: 1px solid #1E3A5F; text-align: center; white-space: nowrap; }\n  table.afa-table thead th.left { text-align: left; padding-left: 12px; }\n  table.afa-table tbody td { padding: 7px; border: 1px solid var(--border); text-align: center; vertical-align: middle; color: var(--navy); }\n  table.afa-table tbody tr:nth-child(even) td { background: #F8FAFC; }\n  table.afa-table tbody td.left { text-align: left; padding-left: 12px; }\n  table.afa-table tbody td.colab-cell { background: #E6F0FA !important; text-align: left; font-weight: 700; padding-left: 12px; min-width: 210px; }\n  table.afa-table tbody td.sem-acao { background: #FDE8DC !important; color: #9C1C1C; font-weight: 700; }\n  table.afa-table tbody td.feriado { background: #FEF3C7 !important; color: #92400E; font-weight: 800; font-size: 0.75rem; }\n  table.afa-table tbody td.acao-ok { background: #DCFCE7 !important; color: #166534; font-weight: 800; min-width: 135px; }\n  table.afa-table tbody td.acao-zero { background: #FEE2E2 !important; color: #991B1B; font-weight: 800; }\n\n  .task-stack { display: flex; flex-direction: column; gap: 4px; align-items: center; }\n  .task-item { display: flex; flex-direction: column; align-items: center; width: 100%; }\n  .pill { display: inline-block; padding: 2px 8px; border-radius: 12px; font-size: 0.72rem; font-weight: 800; border: 1px solid #94A3B8; white-space: nowrap; margin-bottom: 1px; }\n  .pill-Projetos { background: #DBEAFE; color: #0E2841; border-color: var(--blue); }\n  .pill-Fiscalização { background: #FFEDD5; color: #9A3412; border-color: var(--orange); }\n  .pill-Ambiental { background: #DCFCE7; color: #166534; border-color: var(--green); }\n  .pill-SMC { background: #F3E8FF; color: #581C87; border-color: var(--purple); }\n  .pill-lev { background: #E0F2FE; color: #075985; border-color: var(--cyan); }\n  .task-met { font-size: 0.74rem; font-weight: 600; color: #1E293B; }\n\n  .ficha-card { background: #F8FAFC; border: 1px solid var(--border); border-left: 5px solid var(--blue); border-radius: 8px; padding: 14px 18px; margin-bottom: 14px; }\n  .ficha-info { display: flex; gap: 22px; flex-wrap: wrap; font-size: 0.87rem; margin-top: 6px; }\n  .ind-bar { background: var(--navy); color: #fff; padding: 9px 15px; border-radius: 8px 8px 0 0; display: flex; justify-content: space-between; font-weight: 700; font-size: 0.92rem; }\n  .two-col { display: grid; grid-template-columns: 1fr 1.25fr; gap: 18px; margin-top: 14px; }\n  .conv-card { background: #F8FAFC; border: 1px solid var(--border); border-left: 4px solid var(--blue); border-radius: 6px; padding: 10px 14px; margin-bottom: 8px; }\n  .conv-meta { font-size: 0.76rem; color: var(--blue); font-weight: 700; margin-bottom: 4px; display: flex; justify-content: space-between; align-items: center; gap: 8px; flex-wrap: wrap; }\n\n  .upload-gate { background: #FFFBEB; border: 2px dashed #D97706; border-radius: 8px; padding: 16px 20px; margin-bottom: 14px; }\n  .upload-grid { display: grid; grid-template-columns: repeat(2, 1fr); gap: 12px; margin-bottom: 14px; }\n  .upload-box { background: #F8FAFC; border: 1px solid var(--border); border-radius: 8px; padding: 12px 14px; }\n  .upload-box label { font-size: 0.82rem; font-weight: 800; color: var(--navy); display: block; margin-bottom: 6px; }\n  .save-box { background: #EFF6FF; border: 2px solid var(--blue); border-radius: 8px; padding: 16px 20px; margin-top: 16px; }\n  .dl-grid { display: flex; gap: 8px; flex-wrap: wrap; margin-top: 10px; }\n\n  @media (max-width: 1000px) {\n    .kpi-grid, .kpi-grid-6 { grid-template-columns: repeat(2, 1fr); }\n    .charts-2col, .two-col, .upload-grid { grid-template-columns: 1fr; }\n  }\n</style>\n</head>\n<body>\n\n<div id="login-screen">\n  <div class="login-card">\n    <div class="login-head">\n      <svg width="150" height="38" viewBox="0 0 170 44" xmlns="http://www.w3.org/2000/svg">\n        <path d="M8 36 C8 16, 22 8, 40 8 L40 36 Z" fill="none" stroke="#60A5FA" stroke-width="6"/>\n        <text x="50" y="30" font-family="Segoe UI, Arial, sans-serif" font-size="26" font-weight="700" fill="#FFFFFF">afaplan</text>\n      </svg>\n      <h2>SISTEMA DE GESTÃO DE KPI</h2>\n      <p>Python + SQLite • Projetos 2041 (PA) • 2042 (AP) • 2043 (GO)</p>\n    </div>\n    <div class="login-body">\n      <div id="login-err" class="alert-err">Login ou senha inválidos.</div>\n      <div class="form-group">\n        <label>Login de Acesso</label>\n        <input id="inp-user" type="text" class="form-control" value="caio.santos">\n      </div>\n      <div class="form-group">\n        <label>Senha</label>\n        <input id="inp-pass" type="password" class="form-control" value="204120422043">\n      </div>\n      <button class="btn btn-primary btn-full" onclick="fazerLogin()">Acessar Painel</button>\n    </div>\n  </div>\n</div>\n\n<div id="app-shell">\n  <div class="top-banner">\n    <div class="brand-area">\n      <svg width="145" height="36" viewBox="0 0 170 44" xmlns="http://www.w3.org/2000/svg">\n        <path d="M8 36 C8 16, 22 8, 40 8 L40 36 Z" fill="none" stroke="#1560BD" stroke-width="6"/>\n        <text x="50" y="30" font-family="Segoe UI, Arial, sans-serif" font-size="26" font-weight="700" fill="#0E2841">afaplan</text>\n      </svg>\n      <div class="banner-title">SISTEMA DE GESTÃO DE KPI — AFAPLAN</div>\n    </div>\n    <div class="user-area">\n      <div class="user-pill">\n        <div class="user-avatar" id="u-avatar">CS</div>\n        <div>\n          <strong id="u-name">Caio Santos</strong>\n          <div style="font-size:0.72rem; color:#64748B;" id="u-login">caio.santos</div>\n        </div>\n      </div>\n      <button class="btn btn-sm" onclick="fazerLogout()">Sair</button>\n    </div>\n  </div>\n\n  <div class="main-tabs" id="main-tabs-bar"></div>\n  <div class="main-content" id="main-content">Carregando...</div>\n</div>\n\n<script>\nconst CORES_DISC = { "Projetos": "#1560BD", "Fiscalização": "#C55A11", "Ambiental": "#2E7D32", "SMC": "#5B3A70" };\n\nlet state = {\n  user: null,\n  activeTab: "HOME",\n  homeProj: "2041",\n  homeModo: "CONSOLIDADO",\n  submenu: { "2041": "SEMANAL", "2042": "SEMANAL", "2043": "SEMANAL" },\n  semModo: { "2041": "CONSOLIDADO", "2042": "CONSOLIDADO", "2043": "CONSOLIDADO" },\n  semSel: { "2041": "", "2042": "", "2043": "" },\n  indColab: { "2041": "", "2042": "", "2043": "" },\n  indFiltro: { "2041": "7d", "2042": "7d", "2043": "7d" },\n  indSem: { "2041": "", "2042": "", "2043": "" },\n  indDia: { "2041": "", "2042": "", "2043": "" },\n  editConvId: null,\n  statusProjetos: { "2041": false, "2042": false, "2043": false },\n  extracaoInfo: { "2041": null, "2042": null, "2043": null }\n};\n\nfunction fmtInt(n) { return Math.round(n || 0).toLocaleString("pt-BR"); }\nfunction fmtDec(n, c=1) { return Number(n || 0).toLocaleString("pt-BR", { minimumFractionDigits: c, maximumFractionDigits: c }); }\n\nasync function api(url, opts={}) {\n  const r = await fetch(url, opts);\n  return await r.json();\n}\n\nasync function fazerLogin() {\n  const username = document.getElementById("inp-user").value;\n  const senha = document.getElementById("inp-pass").value;\n  const res = await api("/api/login", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ username, senha }) });\n  if (res.ok) {\n    state.user = res.user;\n    document.getElementById("u-name").textContent = res.user.nome_completo;\n    document.getElementById("u-login").textContent = res.user.username;\n    document.getElementById("u-avatar").textContent = res.user.iniciais;\n    document.getElementById("login-screen").style.display = "none";\n    document.getElementById("app-shell").style.display = "block";\n    await atualizarStatus();\n    renderAll();\n  } else {\n    document.getElementById("login-err").style.display = "block";\n  }\n}\n\nfunction fazerLogout() {\n  state.user = null;\n  document.getElementById("app-shell").style.display = "none";\n  document.getElementById("login-screen").style.display = "flex";\n}\n\nasync function atualizarStatus() {\n  const st = await api("/api/status");\n  state.statusProjetos = st.loaded;\n}\n\nfunction renderTabs() {\n  const tabs = [\n    { id: "HOME", lbl: "🏠 Tela Inicial", dot: null },\n    { id: "2041", lbl: "📁 2041 - PARÁ", dot: state.statusProjetos["2041"] ? "dot-ok" : "dot-lock" },\n    { id: "2042", lbl: "📁 2042 - AMAPÁ", dot: state.statusProjetos["2042"] ? "dot-ok" : "dot-lock" },\n    { id: "2043", lbl: "📁 2043 - GOIÁS", dot: state.statusProjetos["2043"] ? "dot-ok" : "dot-lock" }\n  ];\n  document.getElementById("main-tabs-bar").innerHTML = tabs.map(t => `\n    <button class="main-tab ${state.activeTab === t.id ? "active" : ""}" onclick="state.activeTab=\'${t.id}\'; renderAll();">\n      ${t.lbl} ${t.dot ? `<span class="tab-dot ${t.dot}"></span>` : ""}\n    </button>\n  `).join("");\n}\n\nasync function renderAll() {\n  renderTabs();\n  const mc = document.getElementById("main-content");\n  mc.innerHTML = `<div style="padding:20px; color:#475569;">Carregando dados do banco SQLite...</div>`;\n\n  if (state.activeTab === "HOME") {\n    await renderTelaInicial(mc);\n  } else {\n    await renderTelaProjeto(mc, state.activeTab);\n  }\n}\n\nfunction buildDonutSVG(dist) {\n  if (!dist || !dist.length) return `<div style="color:#64748B;">Sem dados</div>`;\n  let offset = 25;\n  const segs = dist.map(d => {\n    const cor = CORES_DISC[d.disciplina] || "#64748B";\n    const s = `<circle cx="21" cy="21" r="15.915" fill="transparent" stroke="${cor}" stroke-width="6.5" stroke-dasharray="${d.pct} ${100 - d.pct}" stroke-dashoffset="${offset}"></circle>`;\n    offset -= d.pct;\n    return s;\n  }).join("");\n  return `<svg width="165" height="165" viewBox="0 0 42 42">${segs}<text x="21" y="22.5" text-anchor="middle" font-size="4.4" font-weight="800" fill="#0E2841">100%</text></svg>`;\n}\n\nfunction buildDistribuicaoCard(dist) {\n  const rows = (dist || []).map(d => {\n    const cor = CORES_DISC[d.disciplina] || "#64748B";\n    const bgAprov = d.aprov >= 100 ? "#2E7D32" : "#64748B";\n    return `\n      <div style="margin-bottom:10px;">\n        <div style="display:flex; justify-content:space-between; font-size:0.80rem; font-weight:700; margin-bottom:3px;">\n          <span>${d.nome}</span>\n          <span>${fmtInt(d.proj)} proj. ${d.postes > 0 ? "• " + fmtInt(d.postes) + " post." : ""} ${d.km > 0 ? "• " + fmtDec(d.km, 2) + " km" : ""}</span>\n        </div>\n        <div class="dist-row">\n          <div class="dist-bar-bg"><div class="dist-bar-fill" style="width:${Math.min(100, d.pct)}%; background:${cor};"></div></div>\n          <span style="min-width:42px; font-weight:800;">${fmtDec(d.pct, 1)}%</span>\n          <span class="badge-aprov" style="background:${bgAprov};">Aprov.: ${d.aprov}%</span>\n        </div>\n      </div>`;\n  }).join("");\n  return `\n    <div class="chart-card">\n      <div class="chart-title">Distribuição e Aproveitamento (% do Volume)</div>\n      <div style="display:flex; gap:18px; align-items:center; flex-wrap:wrap;">\n        <div style="flex-shrink:0;">${buildDonutSVG(dist)}</div>\n        <div style="flex:1; min-width:240px;">${rows}</div>\n      </div>\n    </div>`;\n}\n\nfunction buildMetasBarSVG(frentes) {\n  if (!frentes || !frentes.length) return "";\n  const w = 420, h = 195, step = Math.floor(360 / frentes.length);\n  const bars = frentes.map((f, i) => {\n    const x0 = 48 + i * step;\n    const cor = CORES_DISC[f.disciplina] || "#1560BD";\n    const hReal = Math.min(115, (f.aprov / 100.0) * 75);\n    const yReal = 148 - hReal;\n    return `\n      <rect x="${x0}" y="73" width="22" height="75" rx="3" fill="#475569"/>\n      <text x="${x0+11}" y="68" text-anchor="middle" font-size="9" fill="#475569">${fmtDec(f.meta, 1)}</text>\n      <rect x="${x0+26}" y="${yReal}" width="22" height="${hReal}" rx="3" fill="${cor}"/>\n      <text x="${x0+37}" y="${yReal-5}" text-anchor="middle" font-size="9" font-weight="800" fill="${cor}">${fmtDec(f.real, 1)} ${f.unid}</text>\n      <text x="${x0+24}" y="165" text-anchor="middle" font-size="10.5" font-weight="700" fill="#0E2841">${f.disciplina}</text>\n      <text x="${x0+24}" y="178" text-anchor="middle" font-size="8.5" fill="#475569">(${fmtDec(f.aprov, 0)}%)</text>`;\n  }).join("");\n  return `\n    <svg width="100%" height="195" viewBox="0 0 ${w} ${h}">\n      <line x1="34" y1="33" x2="408" y2="33" stroke="#E2E8F0"/>\n      <line x1="34" y1="73" x2="408" y2="73" stroke="#CBD5E1" stroke-dasharray="3 3"/>\n      <line x1="34" y1="110" x2="408" y2="110" stroke="#E2E8F0"/>\n      <line x1="34" y1="148" x2="408" y2="148" stroke="#94A3B8"/>\n      <text x="28" y="76" text-anchor="end" font-size="9" fill="#475569">100%</text>\n      <text x="28" y="151" text-anchor="end" font-size="9" fill="#475569">0%</text>\n      ${bars}\n    </svg>`;\n}\n\nfunction buildLineDiariaSVG(serie, feriados) {\n  if (!serie || !serie.length) return "";\n  const pts = serie.map((s, i) => {\n    const x = 44 + i * 58;\n    const y = 138 - (s.pct / 100.0) * 105;\n    return { ...s, x, y };\n  });\n  const poly = pts.map(p => `${p.x},${p.y}`).join(" ");\n  const dots = pts.map(p => `\n    <circle cx="${p.x}" cy="${p.y}" r="4.5" fill="${p.feriado ? "#DC2626" : "#0E2841"}"/>\n    <text x="${p.x}" y="${p.y - 8}" text-anchor="middle" font-size="9.5" font-weight="700" fill="#0E2841">${p.pct}%</text>\n    <text x="${p.x}" y="154" text-anchor="middle" font-size="9.5" font-weight="700" fill="${p.feriado ? "#DC2626" : "#0E2841"}">${p.dia}</text>\n    <text x="${p.x}" y="166" text-anchor="middle" font-size="8.5" fill="${p.feriado ? "#DC2626" : "#475569"}">(${p.data_curta})${p.feriado ? " FER" : ""}</text>\n  `).join("");\n  const ferNota = feriados && feriados.length\n    ? `<div style="font-size:0.77rem; color:#B91C1C; font-weight:700; margin-top:4px;">🔴 Feriado(s) na semana: ${feriados.map(f => f.data + " - " + f.nome).join(" | ")}</div>`\n    : `<div style="font-size:0.77rem; color:#475569; margin-top:4px;">Semana regular (Quinta a Quarta).</div>`;\n  return `\n    <svg width="100%" height="175" viewBox="0 0 430 175">\n      <line x1="30" y1="33" x2="415" y2="33" stroke="#E2E8F0"/>\n      <line x1="30" y1="85" x2="415" y2="85" stroke="#E2E8F0"/>\n      <line x1="30" y1="138" x2="415" y2="138" stroke="#94A3B8"/>\n      <polyline fill="none" stroke="#1560BD" stroke-width="2.5" points="${poly}"/>\n      ${dots}\n    </svg>${ferNota}`;\n}\n\nfunction buildTabelaPicos(picos, mostrarOrigem=false) {\n  if (!picos || !picos.length) return `<div style="color:#64748B; padding:10px;">Sem registros históricos.</div>`;\n  const rows = picos.map(p => `\n    <tr>\n      ${mostrarOrigem ? `<td style="font-weight:700; color:${p.origem === \'Levantamento\' ? \'#0284C7\' : \'#1560BD\'};">${p.origem}</td>` : ""}\n      <td class="left"><span class="pill ${p.origem === \'Levantamento\' ? \'pill-lev\' : \'pill-\' + p.disciplina}">${p.badge}</span> <strong>${p.desc}</strong></td>\n      <td><strong>${p.dias_reg}</strong></td>\n      <td>${p.proj_txt}</td>\n      <td>${p.sec_txt}</td>\n      <td>${p.data_pico}</td>\n      <td><strong>${p.total_txt}</strong></td>\n    </tr>`).join("");\n  return `\n    <div class="table-wrap"><table class="afa-table">\n      <thead><tr>\n        ${mostrarOrigem ? "<th>Origem</th>" : ""}\n        <th class="left">Item / Disciplina</th><th>Dias Reg.</th><th>Projetos / Dia (Mín | Méd | Máx)</th><th>Métrica Secundária / Dia</th><th>Data Pico Máx.</th><th>Total Histórico</th>\n      </tr></thead>\n      <tbody>${rows}</tbody>\n    </table></div>`;\n}\n\nfunction buildMatrizSemanal(semData) {\n  const thDias = semData.serie_diaria.map(d => `<th>${d.dia} (${d.data_curta})${d.feriado ? "<br>[FER]" : ""}</th>`).join("");\n  const trs = semData.matriz.map(m => {\n    const tds = m.celulas.map(c => {\n      if (c.tipo === "FERIADO") return `<td class="feriado" title="${c.feriado}">FERIADO</td>`;\n      if (c.tipo === "SEM_ACAO") return `<td class="sem-acao">Sem Ação</td>`;\n      if (c.tipo === "FDS") return `<td>-</td>`;\n      const itens = c.tarefas.map(t => `\n        <div class="task-item">\n          <span class="pill ${t.eh_lev ? \'pill-lev\' : \'pill-\' + t.disciplina}">${t.badge}</span>\n          <span class="task-met">${t.metrica}</span>\n        </div>`).join("");\n      return `<td><div class="task-stack">${itens}</div></td>`;\n    }).join("");\n    const colAcao = m.dias_ativos > 0\n      ? `<td class="acao-ok"><div>${m.dias_ativos} dia(s)</div><div style="font-size:0.72rem; color:#0E2841;">${m.origens}</div><div style="font-size:0.74rem; color:#166534;">${m.resumo_metrica}</div></td>`\n      : `<td class="acao-zero">Sem Ação</td>`;\n    return `<tr><td class="colab-cell">${m.colaborador}</td>${tds}${colAcao}</tr>`;\n  }).join("");\n  return `\n    <div class="table-wrap"><table class="afa-table">\n      <thead><tr><th class="left">Colaborador (${semData.projeto.uf})</th>${thDias}<th>Ação &amp; Soma Semana<br>(Proj. + Lev.)</th></tr></thead>\n      <tbody>${trs}</tbody>\n    </table></div>`;\n}\n\nasync function renderTelaInicial(mc) {\n  const cod = state.homeProj;\n  const radios = ["2041", "2042", "2043"].map(k => `\n    <label class="radio-opt"><input type="radio" name="hp" ${k === cod ? "checked" : ""} onchange="state.homeProj=\'${k}\'; renderAll();"> ${k === "2041" ? "2041 - PARÁ" : k === "2042" ? "2042 - AMAPÁ" : "2043 - GOIÁS"}</label>\n  `).join("");\n\n  const data = await api(`/api/projeto/${cod}/panorama?modo=${state.homeModo}`);\n  if (!data.loaded) {\n    mc.innerHTML = `\n      <div class="radio-row"><span>Selecione o Projeto:</span> ${radios}</div>\n      <div class="upload-gate">\n        <h4>📂 Sem dados registrados no banco SQLite para ${data.projeto.nome}</h4>\n        <p>Acesse a aba <strong>📁 ${data.projeto.nome}</strong> para enviar os arquivos raiz/base e gravar os dados no banco interno.</p>\n        <button class="btn btn-primary btn-sm" style="margin-top:10px;" onclick="state.activeTab=\'${cod}\'; renderAll();">Ir para ${data.projeto.nome}</button>\n      </div>`;\n    return;\n  }\n  mc.innerHTML = `<div class="radio-row"><span>Selecione o Projeto:</span> ${radios}</div>` + buildPanoramaHTML(data, true);\n}\n\nfunction buildPanoramaHTML(data, isHome) {\n  const k = data.bloco.kpis;\n  const e = data.estatisticas_calendario;\n  const p = data.projeto;\n  const modos = [\n    ["CONSOLIDADO", "Consolidado (Proj. + Lev.)"],\n    ["PRODUCAO", "Produção (Por Item)"],\n    ["LEVANTAMENTO", "Levantamento (Por Disciplina)"]\n  ].map(([val, lbl]) => `\n    <label class="radio-opt"><input type="radio" name="pm_${isHome}" ${state.homeModo === val ? "checked" : ""} onchange="state.homeModo=\'${val}\'; renderAll();"> ${lbl}</label>\n  `).join("");\n\n  return `\n    <div class="sec-title">Panorama Geral Completo do Projeto — ${p.nome}</div>\n    <div class="sec-sub">Período Histórico Integral: <strong>${data.periodo}</strong> &nbsp;|&nbsp; ${modos}</div>\n\n    <div class="kpi-grid">\n      <div class="kpi-card"><div class="k-lbl">Total de Atividades / Registros</div><div class="k-val">${fmtInt(k.tot_entregas)} Entregas</div><div class="k-sub">${fmtInt(k.tot_registros)} registros • ${k.atuantes} atuantes (${fmtDec(k.pct_atuantes,1)}%)</div></div>\n      <div class="kpi-card"><div class="k-lbl">Aproveitamento Geral Histórico</div><div class="k-val">${fmtDec(k.aprov_geral,1)}%</div><div class="k-sub">Média Geral vs Meta Diária</div></div>\n      <div class="kpi-card"><div class="k-lbl">Item / Disciplina Líder</div><div class="k-val" style="font-size:1.12rem;">${k.lider_nome}</div><div class="k-sub">${fmtDec(k.lider_pct,1)}% do volume acumulado</div></div>\n      <div class="kpi-card"><div class="k-lbl">Volume Total Acumulado</div><div class="k-val" style="font-size:1.18rem;">${fmtInt(k.tot_entregas)} Proj. • ${fmtInt(k.tot_postes)} Postes</div><div class="k-sub">UCs: ${fmtInt(k.tot_ucs)} • KM: ${fmtDec(k.tot_km,2)}</div></div>\n    </div>\n\n    <div class="kpi-grid-6">\n      <div class="kpi-card"><div class="k-lbl">Dias Trabalhados</div><div class="k-val" style="font-size:1.2rem;">${e.dias_trabalhados}</div><div class="k-sub">de ${e.dias_corridos} corridos</div></div>\n      <div class="kpi-card"><div class="k-lbl">Feriados e FDS</div><div class="k-val" style="font-size:1.2rem;">${e.fds_e_feriados}</div><div class="k-sub">no período</div></div>\n      <div class="kpi-card"><div class="k-lbl">Dias Sem Atividade</div><div class="k-val" style="font-size:1.2rem; color:#B91C1C;">${e.dias_sem_atividade}</div><div class="k-sub">dias úteis parados</div></div>\n      <div class="kpi-card"><div class="k-lbl">Maior Fluxo Diário</div><div class="k-val" style="font-size:1.2rem; color:#2E7D32;">${fmtInt(e.maior_fluxo.qtd)}</div><div class="k-sub">em ${e.maior_fluxo.data}</div></div>\n      <div class="kpi-card"><div class="k-lbl">Menor Fluxo Diário</div><div class="k-val" style="font-size:1.2rem; color:#C55A11;">${fmtInt(e.menor_fluxo.qtd)}</div><div class="k-sub">em ${e.menor_fluxo.data}</div></div>\n      <div class="kpi-card"><div class="k-lbl">Média Diária Geral</div><div class="k-val" style="font-size:1.2rem;">${fmtDec(e.media_dia_geral,1)}</div><div class="k-sub">entregas / dia ativo</div></div>\n    </div>\n\n    <div class="charts-2col">\n      ${buildDistribuicaoCard(data.bloco.distribuicao)}\n      <div class="chart-card">\n        <div class="chart-title">Aproveitamento Geral vs Meta Diária do Contrato</div>\n        ${buildMetasBarSVG(data.bloco.metas_vs_real)}\n      </div>\n    </div>\n\n    <div class="sec-title">📊 Controle de Desenvolvimento Histórico (Picos Diários e Médias por Item — Projeto Inteiro)</div>\n    ${buildTabelaPicos(data.picos, false)}\n\n    ${data.semana_atual && data.semana_atual.loaded ? `\n      <div class="sec-title">📋 Quadro de Atividades da Semana Atual — Quinta a Quarta (${data.semana_atual.semana_selecionada.label})</div>\n      ${buildMatrizSemanal(data.semana_atual)}\n    ` : ""}\n  `;\n}\n\nasync function renderTelaProjeto(mc, cod) {\n  if (!state.statusProjetos[cod]) {\n    mc.innerHTML = buildUploadHTML(cod, true);\n    return;\n  }\n\n  const sub = state.submenu[cod] || "SEMANAL";\n  const subBar = `\n    <div class="submenu-bar">\n      <button class="submenu-btn ${sub === "SEMANAL" ? "active" : ""}" onclick="state.submenu[\'${cod}\']=\'SEMANAL\'; renderAll();">📋 GESTÃO SEMANAL (PROJ. + LEV.)</button>\n      <button class="submenu-btn ${sub === "INDIVIDUAL" ? "active" : ""}" onclick="state.submenu[\'${cod}\']=\'INDIVIDUAL\'; renderAll();">👤 APROVEITAMENTO INDIVIDUAL</button>\n      <button class="submenu-btn ${sub === "ACOES_GRUPO" ? "active" : ""}" onclick="state.submenu[\'${cod}\']=\'ACOES_GRUPO\'; renderAll();">📌 AÇÕES DO GRUPO</button>\n      <button class="submenu-btn ${sub === "PANORAMA" ? "active" : ""}" onclick="state.submenu[\'${cod}\']=\'PANORAMA\'; renderAll();">📊 PANORAMA GERAL DO PROJETO</button>\n      <button class="submenu-btn ${sub === "UPLOAD" ? "active" : ""}" onclick="state.submenu[\'${cod}\']=\'UPLOAD\'; renderAll();">⚙️ UPLOAD, EXTRAÇÃO E BANCO DE DADOS</button>\n    </div>`;\n\n  if (sub === "UPLOAD") {\n    mc.innerHTML = subBar + buildUploadHTML(cod, false);\n    return;\n  }\n  if (sub === "PANORAMA") {\n    const data = await api(`/api/projeto/${cod}/panorama?modo=${state.homeModo}`);\n    mc.innerHTML = subBar + buildPanoramaHTML(data, false);\n    return;\n  }\n  if (sub === "SEMANAL") {\n    const q = state.semSel[cod] ? `&semana=${state.semSel[cod]}` : "";\n    const data = await api(`/api/projeto/${cod}/semanal?modo=${state.semModo[cod]}${q}`);\n    const k = data.bloco.kpis;\n    const optsSem = data.semanas_disponiveis.map(s => `<option value="${s.qui}" ${s.qui === data.semana_selecionada.qui ? "selected" : ""}>${s.label}</option>`).join("");\n    const radiosM = [["CONSOLIDADO","Consolidado"],["PRODUCAO","Produção (Itens)"],["LEVANTAMENTO","Levantamento (Disciplinas)"]].map(([v,l]) => `\n      <label class="radio-opt"><input type="radio" name="sm_${cod}" ${state.semModo[cod] === v ? "checked" : ""} onchange="state.semModo[\'${cod}\']=\'${v}\'; renderAll();"> ${l}</label>\n    `).join("");\n\n    mc.innerHTML = subBar + `\n      <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:12px; margin-bottom:14px;">\n        <div>\n          <div class="sec-title">Gestão Semanal (Projetos + Levantamento) — ${data.projeto.nome}</div>\n          <div class="radio-row" style="margin:4px 0 0 0;">${radiosM}</div>\n        </div>\n        <div style="min-width:240px;">\n          <label style="font-size:0.78rem; font-weight:700; display:block; margin-bottom:3px;">Semana (Quinta a Quarta):</label>\n          <select class="form-control" onchange="state.semSel[\'${cod}\']=this.value; renderAll();">${optsSem}</select>\n        </div>\n      </div>\n\n      <div class="kpi-grid">\n        <div class="kpi-card"><div class="k-lbl">Total de Atividades da Semana</div><div class="k-val">${fmtInt(k.tot_entregas)} Entregas</div><div class="k-sub">${k.atuantes} Colaboradores Atuantes (${fmtDec(k.pct_atuantes,1)}%)</div></div>\n        <div class="kpi-card"><div class="k-lbl">Aproveitamento Geral</div><div class="k-val">${fmtDec(k.aprov_geral,1)}%</div><div class="k-sub">Média vs Meta Semanal</div></div>\n        <div class="kpi-card"><div class="k-lbl">Item / Disciplina Líder</div><div class="k-val" style="font-size:1.1rem;">${k.lider_nome}</div><div class="k-sub">${fmtDec(k.lider_pct,1)}% do total da semana</div></div>\n        <div class="kpi-card"><div class="k-lbl">Volume Total de Produção</div><div class="k-val" style="font-size:1.18rem;">${fmtInt(k.vol_proj)} Proj. • ${fmtInt(k.vol_postes)} Postes</div><div class="k-sub">SMC: ${fmtInt(k.smc_proj)} Proj. • ${fmtInt(k.smc_ucs)} UCs</div></div>\n      </div>\n\n      <div class="charts-2col">\n        ${buildDistribuicaoCard(data.bloco.distribuicao)}\n        <div style="display:flex; flex-direction:column; gap:14px;">\n          <div class="chart-card">\n            <div class="chart-title">Aproveitamento Diário de Atividades (Qui a Qua)</div>\n            ${buildLineDiariaSVG(data.serie_diaria, data.feriados_semana)}\n          </div>\n          <div class="chart-card">\n            <div class="chart-title">Aproveitamento vs Meta Diária do Contrato</div>\n            ${buildMetasBarSVG(data.bloco.metas_vs_real)}\n          </div>\n        </div>\n      </div>\n\n      <div class="sec-title">📋 Matriz Semanal Completa — Todos os Colaboradores (${data.semana_selecionada.label})</div>\n      ${buildMatrizSemanal(data)}\n    `;\n    return;\n  }\n\n  const qs = new URLSearchParams({\n    colaborador: state.indColab[cod] || "",\n    tipo: state.indFiltro[cod] || "7d",\n    semana: state.indSem[cod] || "",\n    dia: state.indDia[cod] || ""\n  });\n  const data = await api(`/api/projeto/${cod}/individual?${qs.toString()}`);\n  const f = data.ficha;\n  state.indColab[cod] = f.nome;\n  const optsCol = data.colaboradores.map(c => `<option value="${c.nome}" ${c.nome === f.nome ? "selected" : ""}>${c.nome}</option>`).join("");\n  const optsSem = data.semanas.map(s => `<option value="${s.qui}" ${s.qui === state.indSem[cod] ? "selected" : ""}>${s.label}</option>`).join("");\n\n  const rowsAtv = data.atividades_periodo.length\n    ? data.atividades_periodo.map(a => `\n        <tr>\n          <td><strong>${a.data}</strong></td>\n          <td style="font-weight:700; color:${a.origem === \'Levantamento\' ? \'#0284C7\' : \'#1560BD\'};">${a.origem}</td>\n          <td class="left"><span class="pill ${a.origem === \'Levantamento\' ? \'pill-lev\' : \'pill-\' + a.disciplina}">${a.item}</span> ${a.etapa}</td>\n          <td><strong>${fmtInt(a.projetos)}</strong></td>\n          <td>${fmtInt(a.postes)}</td>\n          <td>${fmtInt(a.ucs)}</td>\n          <td>${fmtDec(a.km, 2)}</td>\n        </tr>`).join("")\n    : `<tr><td colspan="7" style="color:#64748B; padding:14px;">Nenhuma atividade registrada neste período.</td></tr>`;\n\n  const convHTML = data.conversas.length\n    ? data.conversas.map(cv => {\n        if (state.editConvId === cv.id) {\n          return `\n            <div class="conv-card" style="background:#EFF6FF;">\n              <div class="form-group"><label>Data da Conversa</label><input id="ed-dt-${cv.id}" type="date" class="form-control" value="${cv.data_conversa}"></div>\n              <div class="form-group"><label>Editar Justificativa</label><textarea id="ed-txt-${cv.id}" rows="3" class="form-control">${cv.anotacao}</textarea></div>\n              <div style="display:flex; gap:8px;">\n                <button class="btn btn-primary btn-sm" onclick="salvarEdicaoConv(${cv.id})">💾 Salvar Alteração</button>\n                <button class="btn btn-sm" onclick="state.editConvId=null; renderAll();">Cancelar</button>\n              </div>\n            </div>`;\n        }\n        return `\n          <div class="conv-card">\n            <div class="conv-meta">\n              <span>📅 ${cv.data_conversa} &nbsp;|&nbsp; Registrado em: ${cv.registrado_em} (${cv.registrado_por})${cv.editado_em ? " • Editado" : ""}</span>\n              <span style="display:flex; gap:6px;">\n                <button class="btn btn-sm" onclick="state.editConvId=${cv.id}; renderAll();">✏️ Editar</button>\n                <button class="btn btn-danger btn-sm" onclick="excluirConv(${cv.id})">🗑️ Excluir</button>\n              </span>\n            </div>\n            <div style="font-size:0.88rem;">${cv.anotacao}</div>\n          </div>`;\n      }).join("")\n    : `<div style="color:#64748B; font-style:italic; font-size:0.86rem;">Nenhuma conversa de KPI registrada para este colaborador.</div>`;\n\n  mc.innerHTML = subBar + `\n    <div style="display:flex; gap:14px; align-items:end; flex-wrap:wrap; margin-bottom:12px;">\n      <div style="min-width:340px;">\n        <label style="font-size:0.82rem; font-weight:700; display:block; margin-bottom:4px;">Selecione o Colaborador</label>\n        <select class="form-control" onchange="state.indColab[\'${cod}\']=this.value; state.editConvId=null; renderAll();">${optsCol}</select>\n      </div>\n    </div>\n\n    <div class="ficha-card">\n      <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px;">\n        <div style="font-size:1.1rem; font-weight:800;">👤 ${f.nome}</div>\n        <button class="btn btn-sm" onclick="document.getElementById(\'box-edit-ficha\').style.display = document.getElementById(\'box-edit-ficha\').style.display===\'none\'?\'block\':\'none\'">✏️ Editar Ficha</button>\n      </div>\n      <div class="ficha-info">\n        <span><strong>📞 Telefone:</strong> ${f.telefone}</span>\n        <span><strong>💼 Função:</strong> ${f.funcao}</span>\n        <span><strong>🏷️ Disciplina:</strong> <span class="pill pill-${f.disciplina}">${f.disciplina}</span></span>\n        <span><strong>📁 Projeto:</strong> ${data.projeto.nome}</span>\n      </div>\n      <div id="box-edit-ficha" style="display:none; margin-top:12px; padding-top:12px; border-top:1px solid #CBD5E1;">\n        <div style="display:grid; grid-template-columns:1fr 1.2fr 1fr auto; gap:10px; align-items:end;">\n          <div><label style="font-size:0.78rem;font-weight:700;">Telefone</label><input id="f-tel" class="form-control" value="${f.telefone}"></div>\n          <div><label style="font-size:0.78rem;font-weight:700;">Função</label><input id="f-func" class="form-control" value="${f.funcao}"></div>\n          <div><label style="font-size:0.78rem;font-weight:700;">Disciplina</label>\n            <select id="f-disc" class="form-control">${["Projetos","Fiscalização","Ambiental","SMC"].map(d => `<option ${d===f.disciplina?"selected":""}>${d}</option>`).join("")}</select>\n          </div>\n          <button class="btn btn-primary" onclick="salvarFicha(\'${cod}\',\'${f.nome}\')">💾 Salvar</button>\n        </div>\n      </div>\n    </div>\n\n    <div class="ind-bar">\n      <span>${f.nome}</span>\n      <span>Dias c/ Produção: ${data.dias_prod} &nbsp;|&nbsp; Dias c/ Levantamento: ${data.dias_lev}</span>\n    </div>\n    ${buildTabelaPicos(data.picos, true)}\n\n    <div class="radio-row" style="margin-top:12px;">\n      <span>Filtro de Desempenho:</span>\n      <label class="radio-opt"><input type="radio" name="if_${cod}" ${state.indFiltro[cod]==="7d"?"checked":""} onchange="state.indFiltro[\'${cod}\']=\'7d\'; renderAll();"> Últimos 7 dias</label>\n      <label class="radio-opt"><input type="radio" name="if_${cod}" ${state.indFiltro[cod]==="semana"?"checked":""} onchange="state.indFiltro[\'${cod}\']=\'semana\'; renderAll();"> Selecionar Semana</label>\n      <label class="radio-opt"><input type="radio" name="if_${cod}" ${state.indFiltro[cod]==="dia"?"checked":""} onchange="state.indFiltro[\'${cod}\']=\'dia\'; renderAll();"> Dia Específico</label>\n      ${state.indFiltro[cod]==="semana" ? `<select class="form-control" style="width:230px;" onchange="state.indSem[\'${cod}\']=this.value; renderAll();">${optsSem}</select>` : ""}\n      ${state.indFiltro[cod]==="dia" ? `<input type="date" class="form-control" style="width:170px;" value="${state.indDia[cod] || \'2026-12-21\'}" onchange="state.indDia[\'${cod}\']=this.value; renderAll();">` : ""}\n      <span style="color:#1560BD; font-size:0.83rem;">📅 ${data.periodo_label}</span>\n    </div>\n\n    <div class="table-wrap"><table class="afa-table">\n      <thead><tr><th>Data</th><th>Origem</th><th class="left">Item / Etapa</th><th>Projetos</th><th>Postes</th><th>UCs</th><th>KM</th></tr></thead>\n      <tbody>${rowsAtv}</tbody>\n    </table></div>\n\n    <div class="two-col">\n      <div>\n        <div class="sec-title">📝 Novo Registro de Conversa / Justificativa de KPI</div>\n        <div class="form-group" style="margin-top:8px;"><label>Data da Conversa</label><input id="new-conv-dt" type="date" class="form-control" value="2026-12-21"></div>\n        <div class="form-group"><label>Justificativa / Alinhamento</label><textarea id="new-conv-txt" rows="4" class="form-control" placeholder="Registre feedbacks, justificativas e planos de ação..."></textarea></div>\n        <button class="btn btn-primary btn-full" onclick="criarConv(\'${cod}\',\'${f.nome}\')">💾 Salvar Conversa no Banco SQLite</button>\n      </div>\n      <div>\n        <div class="sec-title">📜 Histórico de Conversas de KPI (Editar / Excluir)</div>\n        <div style="margin-top:8px;">${convHTML}</div>\n      </div>\n    </div>`;\n}\n\nasync function salvarFicha(cod, nome) {\n  await api(`/api/projeto/${cod}/colaborador`, {\n    method: "POST",\n    headers: { "Content-Type": "application/json" },\n    body: JSON.stringify({ nome, telefone: document.getElementById("f-tel").value, funcao: document.getElementById("f-func").value, disciplina: document.getElementById("f-disc").value })\n  });\n  renderAll();\n}\n\nasync function criarConv(cod, colaborador) {\n  const anotacao = document.getElementById("new-conv-txt").value.trim();\n  const data_conversa = document.getElementById("new-conv-dt").value;\n  if (!anotacao) { alert("Escreva a justificativa antes de salvar."); return; }\n  await api(`/api/projeto/${cod}/conversas`, {\n    method: "POST",\n    headers: { "Content-Type": "application/json" },\n    body: JSON.stringify({ colaborador, data_conversa, anotacao, registrado_por: state.user.nome_completo })\n  });\n  renderAll();\n}\n\nasync function salvarEdicaoConv(id) {\n  const anotacao = document.getElementById(`ed-txt-${id}`).value.trim();\n  const data_conversa = document.getElementById(`ed-dt-${id}`).value;\n  if (!anotacao) return;\n  await api(`/api/conversas/${id}`, {\n    method: "PUT",\n    headers: { "Content-Type": "application/json" },\n    body: JSON.stringify({ data_conversa, anotacao })\n  });\n  state.editConvId = null;\n  renderAll();\n}\n\nasync function excluirConv(id) {\n  if (!confirm("Deseja realmente excluir este registro de conversa de KPI?")) return;\n  await api(`/api/conversas/${id}`, { method: "DELETE" });\n  renderAll();\n}\n\nfunction buildUploadHTML(cod, ehBloqueio) {\n  const nomesProj = { "2041": "2041 - PARÁ", "2042": "2042 - AMAPÁ", "2043": "2043 - GOIÁS" };\n  const ext = state.extracaoInfo[cod];\n  const temSMC = cod === "2041";\n\n  let boxRes = "";\n  if (ext) {\n    const btnsRaiz = Object.entries(ext.arqs_raiz).map(([disc, info]) => `\n      <a class="btn btn-sm" href="/api/projeto/${cod}/download/raiz/${encodeURIComponent(disc)}" download="${info.nome}">⬇️ Salvar Raiz ${disc} (${info.registros} reg.)</a>\n    `).join("");\n    const btnsMidias = Object.entries(ext.midias).map(([k, info]) => `\n      <a class="btn btn-sm" href="/api/projeto/${cod}/download/midia/${encodeURIComponent(k)}" download="${info.nome}">${info.label}</a>\n    `).join("");\n\n    boxRes = `\n      <div class="save-box">\n        <h4>✅ Extração Concluída — ${ext.total_registros} registro(s) extraído(s)</h4>\n        <p style="font-size:0.85rem; margin-bottom:12px;">Escolha abaixo onde salvar ("Salvar como...") os arquivos raiz atualizados, imagens JPEG e relatórios PDF, e clique no botão verde para gravar os dados no banco SQLite do sistema.</p>\n\n        <div style="margin-bottom:14px;">\n          <button class="btn btn-green" onclick="gravarBancoSQLite(\'${cod}\')">💾 Enviar e Gravar Dados no Banco de Dados Interno (SQLite)</button>\n        </div>\n\n        <div style="font-size:0.82rem; font-weight:800; color:#0E2841;">1. Download dos Arquivos Raiz Atualizados (Salvar como...):</div>\n        <div class="dl-grid">${btnsRaiz}</div>\n\n        <div style="font-size:0.82rem; font-weight:800; color:#0E2841; margin-top:14px;">2. Download das Imagens JPEG e Relatórios PDF (Semanal, Mensal e Diário):</div>\n        <div class="dl-grid">${btnsMidias}</div>\n\n        <div style="margin-top:14px;">\n          <a class="btn btn-navy btn-sm" href="/api/projeto/${cod}/download/zip" download="${ext.zip_nome}">📦 Baixar Pacote Completo (.zip)</a>\n        </div>\n      </div>`;\n  }\n\n  return `\n    ${ehBloqueio ? `\n      <div class="upload-gate">\n        <h4>📂 Upload Obrigatório de Arquivos Raiz e Base — Projeto ${nomesProj[cod]}</h4>\n        <p>Nenhuma informação deste projeto é exibida até que os arquivos sejam enviados, extraídos e gravados no banco de dados SQLite.</p>\n      </div>` : `\n      <div class="sec-title">⚙️ Upload, Extração e Banco de Dados — ${nomesProj[cod]}</div>\n      <div class="sec-sub">Faça o upload dos arquivos raiz por disciplina e dos arquivos base de extração. O local de salvamento é escolhido por você no "Salvar como..." do navegador.</div>`}\n\n    <div class="sec-title" style="font-size:0.92rem; margin-top:6px;">1. Arquivos Raiz por Disciplina (receberão os dados extraídos)</div>\n    <div class="upload-grid">\n      <div class="upload-box"><label>📘 Raiz — Projetos (.xlsx)</label><input id="u-raiz-proj-${cod}" type="file" accept=".xlsx,.xlsm" class="form-control"></div>\n      <div class="upload-box"><label>📙 Raiz — Fiscalização (.xlsx)</label><input id="u-raiz-fisc-${cod}" type="file" accept=".xlsx,.xlsm" class="form-control"></div>\n      <div class="upload-box"><label>📗 Raiz — Ambiental (.xlsx)</label><input id="u-raiz-amb-${cod}" type="file" accept=".xlsx,.xlsm" class="form-control"></div>\n      ${temSMC ? `<div class="upload-box"><label>📕 Raiz — SMC (.xlsx)</label><input id="u-raiz-smc-${cod}" type="file" accept=".xlsx,.xlsm" class="form-control"></div>` : ""}\n    </div>\n\n    <div class="sec-title" style="font-size:0.92rem;">2. Arquivos Base de Extração (Múltiplos arquivos .xlsx, .xlsm, .csv)</div>\n    <div class="upload-box" style="margin-bottom:14px;">\n      <input id="u-bases-${cod}" type="file" multiple accept=".xlsx,.xlsm,.csv" class="form-control">\n    </div>\n\n    <div style="display:flex; gap:12px; flex-wrap:wrap;">\n      <button class="btn btn-primary" onclick="executarExtracao(\'${cod}\', false)">🚀 Processar Extração dos Arquivos Enviados</button>\n      <button class="btn" onclick="executarExtracao(\'${cod}\', true)">🧪 Simular Extração de Teste (${cod})</button>\n    </div>\n    <div id="msg-ext-${cod}" style="margin-top:10px; font-size:0.86rem; font-weight:700; color:#1560BD;"></div>\n    ${boxRes}\n  `;\n}\n\nasync function executarExtracao(cod, simular) {\n  document.getElementById(`msg-ext-${cod}`).textContent = "⏳ Processando extração, atualizando arquivos raiz e gerando imagens JPEG + PDFs...";\n  const fd = new FormData();\n  fd.append("simular", simular ? "1" : "0");\n\n  const mapRaiz = [\n    ["Projetos", `u-raiz-proj-${cod}`],\n    ["Fiscalização", `u-raiz-fisc-${cod}`],\n    ["Ambiental", `u-raiz-amb-${cod}`],\n    ["SMC", `u-raiz-smc-${cod}`]\n  ];\n  for (const [disc, idEl] of mapRaiz) {\n    const el = document.getElementById(idEl);\n    if (el && el.files && el.files[0]) fd.append(`raiz_${disc}`, el.files[0]);\n  }\n  const elBases = document.getElementById(`u-bases-${cod}`);\n  if (elBases && elBases.files) {\n    for (const f of elBases.files) fd.append("bases", f);\n  }\n\n  const res = await api(`/api/projeto/${cod}/extrair`, { method: "POST", body: fd });\n  if (res.ok) {\n    state.extracaoInfo[cod] = res;\n    renderAll();\n  } else {\n    document.getElementById(`msg-ext-${cod}`).textContent = "❌ Erro: " + (res.error || "Falha na extração");\n  }\n}\n\nasync function gravarBancoSQLite(cod) {\n  const res = await api(`/api/projeto/${cod}/salvar_banco`, { method: "POST" });\n  if (res.ok) {\n    await atualizarStatus();\n    alert(`✅ ${res.salvos} registro(s) gravado(s) com sucesso no banco de dados SQLite para o projeto ${cod}!`);\n    state.submenu[cod] = "SEMANAL";\n    renderAll();\n  } else {\n    alert("Erro ao gravar no banco: " + (res.error || ""));\n  }\n}\n</script>\n</body>\n</html>'


@app.route("/")
def index():
    return Response(HTML_FRONTEND, mimetype="text/html; charset=utf-8")


@app.route("/api/login", methods=["POST"])
def api_login():
    body = request.get_json(force=True)
    u = str(body.get("username", "")).strip().lower()
    p = str(body.get("senha", ""))
    conn = get_conn()
    cur = conn.cursor()
    cur.execute(
        "SELECT username, nome_completo, iniciais, perfil FROM usuarios WHERE username = ? AND senha_hash = ?",
        (u, hash_senha(p)),
    )
    row = cur.fetchone()
    conn.close()
    if row:
        return jsonify({"ok": True, "user": dict(row)})
    return jsonify({"ok": False, "error": "Credenciais inválidas"}), 401


@app.route("/api/status")
def api_status():
    conn = get_conn()
    cur = conn.cursor()
    loaded = {}
    for cod in PROJETOS_CONFIG:
        cur.execute("SELECT COUNT(1) FROM atividades WHERE projeto = ?", (cod,))
        loaded[cod] = cur.fetchone()[0] > 0
    conn.close()
    return jsonify({"ok": True, "loaded": loaded})


@app.route("/api/projeto/<cod>/panorama")
def api_panorama(cod):
    if cod not in PROJETOS_CONFIG:
        return jsonify({"ok": False}), 404
    modo = request.args.get("modo", "CONSOLIDADO")
    return jsonify(montar_panorama_geral(cod, modo=modo))


@app.route("/api/projeto/<cod>/semanal")
def api_semanal(cod):
    if cod not in PROJETOS_CONFIG:
        return jsonify({"ok": False}), 404
    semana = request.args.get("semana") or None
    modo = request.args.get("modo", "CONSOLIDADO")
    return jsonify(montar_gestao_semanal(cod, semana_qui_iso=semana, modo=modo))


@app.route("/api/projeto/<cod>/individual")
def api_individual(cod):
    if cod not in PROJETOS_CONFIG:
        return jsonify({"ok": False}), 404
    colab = request.args.get("colaborador") or None
    tipo = request.args.get("tipo") or "7d"
    sem = request.args.get("semana") or None
    dia = request.args.get("dia") or None
    return jsonify(montar_aproveitamento_individual(cod, colaborador=colab, tipo_filtro=tipo, semana_qui=sem, dia_especifico=dia))


@app.route("/api/projeto/<cod>/colaborador", methods=["POST"])
def api_update_colaborador(cod):
    body = request.get_json(force=True)
    conn = get_conn()
    cur = conn.cursor()
    cur.execute(
        """
        INSERT INTO colaboradores (projeto, nome, telefone, funcao, disciplina)
        VALUES (?, ?, ?, ?, ?)
        ON CONFLICT(projeto, nome) DO UPDATE SET
            telefone = excluded.telefone,
            funcao = excluded.funcao,
            disciplina = excluded.disciplina
        """,
        (cod, body["nome"], body.get("telefone", ""), body.get("funcao", ""), body.get("disciplina", "Projetos")),
    )
    conn.commit()
    conn.close()
    return jsonify({"ok": True})


@app.route("/api/projeto/<cod>/conversas", methods=["POST"])
def api_create_conversa(cod):
    body = request.get_json(force=True)
    conn = get_conn()
    cur = conn.cursor()
    cur.execute(
        """
        INSERT INTO conversas_kpi (projeto, colaborador, data_conversa, anotacao, registrado_por, registrado_em)
        VALUES (?, ?, ?, ?, ?, ?)
        """,
        (
            cod,
            body["colaborador"],
            body.get("data_conversa") or date.today().strftime("%Y-%m-%d"),
            body["anotacao"].strip(),
            body.get("registrado_por", "Gestor"),
            datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
        ),
    )
    conn.commit()
    conn.close()
    return jsonify({"ok": True})


@app.route("/api/conversas/<int:conv_id>", methods=["PUT"])
def api_edit_conversa(conv_id):
    body = request.get_json(force=True)
    conn = get_conn()
    cur = conn.cursor()
    cur.execute(
        "UPDATE conversas_kpi SET data_conversa = ?, anotacao = ?, editado_em = ? WHERE id = ?",
        (body["data_conversa"], body["anotacao"].strip(), datetime.now().strftime("%d/%m/%Y %H:%M:%S"), conv_id),
    )
    conn.commit()
    conn.close()
    return jsonify({"ok": True})


@app.route("/api/conversas/<int:conv_id>", methods=["DELETE"])
def api_delete_conversa(conv_id):
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("DELETE FROM conversas_kpi WHERE id = ?", (conv_id,))
    conn.commit()
    conn.close()
    return jsonify({"ok": True})


@app.route("/api/projeto/<cod>/extrair", methods=["POST"])
def api_extrair(cod):
    if cod not in PROJETOS_CONFIG:
        return jsonify({"ok": False, "error": "Projeto inválido"}), 404
    simular = request.form.get("simular", "0") == "1"
    arqs_raiz = {}
    for disc in DISCIPLINAS_PADRAO:
        f = request.files.get(f"raiz_{disc}")
        if f and f.filename:
            arqs_raiz[disc] = f
    arqs_base = [f for f in request.files.getlist("bases") if f and f.filename]

    try:
        res = processar_extracao_completa(cod, arqs_raiz, arqs_base, simular=simular)
        return jsonify({
            "ok": True,
            "total_registros": len(res["registros"]),
            "arqs_raiz": {k: {"nome": v["nome"], "registros": v["registros"]} for k, v in res["arqs_raiz"].items()},
            "midias": {k: {"label": v["label"], "nome": v["nome"]} for k, v in res["midias"].items()},
            "zip_nome": res["zip_all"]["nome"],
        })
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 500


@app.route("/api/projeto/<cod>/salvar_banco", methods=["POST"])
def api_salvar_banco(cod):
    ext = ULTIMAS_EXTRACOES.get(cod)
    if not ext or not ext.get("registros"):
        return jsonify({"ok": False, "error": "Nenhuma extração pendente para salvar."}), 400
    qtd = salvar_lote_atividades(cod, ext["registros"], limpar_projeto=True)
    return jsonify({"ok": True, "salvos": qtd})


@app.route("/api/projeto/<cod>/download/raiz/<disc>")
def api_dl_raiz(cod, disc):
    ext = ULTIMAS_EXTRACOES.get(cod)
    if not ext or disc not in ext["arqs_raiz"]:
        return "Arquivo não encontrado", 404
    info = ext["arqs_raiz"][disc]
    return send_file(info["caminho"], as_attachment=True, download_name=info["nome"])


@app.route("/api/projeto/<cod>/download/midia/<chave>")
def api_dl_midia(cod, chave):
    ext = ULTIMAS_EXTRACOES.get(cod)
    if not ext or chave not in ext["midias"]:
        return "Arquivo não encontrado", 404
    info = ext["midias"][chave]
    return send_file(info["caminho"], as_attachment=True, download_name=info["nome"])


@app.route("/api/projeto/<cod>/download/zip")
def api_dl_zip(cod):
    ext = ULTIMAS_EXTRACOES.get(cod)
    if not ext:
        return "Pacote não encontrado", 404
    info = ext["zip_all"]
    return send_file(info["caminho"], as_attachment=True, download_name=info["nome"])




EMBEDDED_SCRIPTS_B64 = {
    "etl_2041": (
        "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"
    ),
    "etl_2042": (
        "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"
    ),
    "etl_2043": (
        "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"
    ),
    "ctrl_2041": (
        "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"
    ),
    "ctrl_2042": (
        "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"
    ),
    "ctrl_2043": (
        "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"
    ),
}

# ==============================================================================
# EXTENSÃO UNIFICADA V3: MOTORES 2041/2042/2043 + CONTROLE + PROGRESSO EM TEMPO REAL
# ==============================================================================
import gc
import stat
import json
import time
import uuid
import zlib
import base64
import types
import traceback
from xml.etree import ElementTree as _ET_UNI

PROGRESS_JOBS = {}
PROGRESS_ACTIVE_BY_PROJ = {}
PROGRESS_LOCK = threading.Lock()

COR_DISC_UI = {
    "Projetos": "#1560BD",
    "Fiscalização": "#C55A11",
    "Ambiental": "#2E7D32",
    "SMC": "#5B3A70",
}


class _ProgressTracker:
    """Rastreador thread-safe do passo a passo e percentual em tempo real."""

    def __init__(self, job_id, cod_projeto, modo="oficial"):
        self.lock = threading.Lock()
        self.job_id = job_id
        self.cod_projeto = cod_projeto
        self.modo = modo
        self.status = "running"  # running | done | error
        self.pct_geral = 0.0
        self.etapa_atual = "Inicializando processamento..."
        self.detalhe_atual = ""
        self.passos = []
        self._passos_map = {}
        self.logs = []
        self.started_at = time.time()
        self.finished_at = None
        self.error = None
        self.manifest_api = None
        self._last_row_emit = {}

    def definir_passos(self, lista_passos):
        with self.lock:
            self.passos = []
            self._passos_map = {}
            for p in lista_passos:
                item = {
                    "id": p["id"],
                    "label": p["label"],
                    "pct": int(p.get("pct", 0)),
                    "status": p.get("status", "pending"),
                    "detalhe": p.get("detalhe", ""),
                    "peso": float(p.get("peso", 1.0)),
                    "cor": p.get("cor", "#1560BD"),
                }
                self.passos.append(item)
                self._passos_map[item["id"]] = item
            self._recalcular_geral_unlocked()

    def _recalcular_geral_unlocked(self):
        ativos = [p for p in self.passos if p["status"] != "skipped"]
        if not ativos:
            self.pct_geral = 100.0 if self.status == "done" else 0.0
            return
        soma_pesos = sum(p["peso"] for p in ativos) or 1.0
        soma_prog = sum(p["peso"] * max(0.0, min(100.0, float(p["pct"]))) for p in ativos)
        novo = round(soma_prog / soma_pesos, 1)
        if self.status == "done":
            self.pct_geral = 100.0
        else:
            self.pct_geral = min(99.5, max(self.pct_geral, novo))

    def _set_unlocked(self, step_id, status=None, pct=None, detalhe=None, etapa_txt=None):
        p = self._passos_map.get(step_id)
        if not p:
            return
        if status is not None:
            p["status"] = status
        if pct is not None:
            p["pct"] = max(0, min(100, int(round(pct))))
        if detalhe is not None:
            p["detalhe"] = str(detalhe)
        if etapa_txt is not None:
            self.etapa_atual = str(etapa_txt)
        elif p["status"] == "running":
            self.etapa_atual = f"{p['label']} em {p['pct']}%..."
        if detalhe is not None and p["status"] == "running":
            self.detalhe_atual = str(detalhe)
        self._recalcular_geral_unlocked()

    def iniciar_passo(self, step_id, detalhe="", pct=0, etapa_txt=None):
        with self.lock:
            self._set_unlocked(step_id, status="running", pct=pct, detalhe=detalhe, etapa_txt=etapa_txt)

    def atualizar_passo(self, step_id, pct, detalhe=None, etapa_txt=None, throttle_s=0.0):
        agora = time.time()
        if throttle_s > 0:
            last = self._last_row_emit.get(step_id, 0.0)
            if pct < 100 and (agora - last) < throttle_s:
                return
            self._last_row_emit[step_id] = agora
        with self.lock:
            p = self._passos_map.get(step_id)
            if not p or p["status"] in ("done", "skipped"):
                return
            pct_val = max(p["pct"], min(100, int(round(pct))))
            self._set_unlocked(step_id, status="running", pct=pct_val, detalhe=detalhe, etapa_txt=etapa_txt)

    def concluir_passo(self, step_id, detalhe="Concluído"):
        with self.lock:
            self._set_unlocked(step_id, status="done", pct=100, detalhe=detalhe)

    def pular_passo(self, step_id, motivo="Não selecionado / arquivo não enviado"):
        with self.lock:
            p = self._passos_map.get(step_id)
            if not p:
                return
            p["status"] = "skipped"
            p["pct"] = 0
            p["detalhe"] = motivo
            self._recalcular_geral_unlocked()

    def erro_passo(self, step_id, motivo):
        with self.lock:
            self._set_unlocked(step_id, status="error", detalhe=motivo, etapa_txt=f"Erro em {motivo}")

    def add_log(self, msg):
        linha = f"[{datetime.now().strftime('%H:%M:%S')}] {msg}"
        with self.lock:
            self.logs.append(linha)
            if len(self.logs) > 350:
                self.logs = self.logs[-350:]
        print(linha, flush=True)
        return linha

    def concluir_job(self, manifest_api):
        with self.lock:
            for p in self.passos:
                if p["status"] in ("pending", "running"):
                    p["status"] = "done"
                    p["pct"] = 100
                    if not p["detalhe"]:
                        p["detalhe"] = "Concluído"
            self.status = "done"
            self.pct_geral = 100.0
            self.etapa_atual = "Extração concluída — 100%"
            self.detalhe_atual = f"{manifest_api.get('total_registros', 0)} registro(s) pronto(s) para gravar no SQLite."
            self.finished_at = time.time()
            self.manifest_api = manifest_api

    def falhar_job(self, err_txt):
        with self.lock:
            for p in self.passos:
                if p["status"] == "running":
                    p["status"] = "error"
                    if not p["detalhe"]:
                        p["detalhe"] = "Falha nesta etapa"
            self.status = "error"
            self.error = err_txt
            self.etapa_atual = "Falha durante o processamento"
            self.detalhe_atual = str(err_txt).splitlines()[0][:180]
            self.finished_at = time.time()

    def snapshot(self):
        with self.lock:
            fim = self.finished_at if self.finished_at is not None else time.time()
            return {
                "ok": True,
                "job_id": self.job_id,
                "cod_projeto": self.cod_projeto,
                "modo": self.modo,
                "status": self.status,
                "pct_geral": round(self.pct_geral, 1),
                "etapa_atual": self.etapa_atual,
                "detalhe_atual": self.detalhe_atual,
                "elapsed_s": round(max(0.0, fim - self.started_at), 1),
                "passos": [
                    {
                        "id": p["id"],
                        "label": p["label"],
                        "pct": p["pct"],
                        "status": p["status"],
                        "detalhe": p["detalhe"],
                        "cor": p["cor"],
                    }
                    for p in self.passos
                ],
                "logs": list(self.logs[-160:]),
                "error": self.error,
                "manifest": self.manifest_api,
            }


def _montar_plano_passos(cod_projeto, disciplinas_ativas, rodar_controle, modo="oficial"):
    cfg = PROJETOS_CONFIG[cod_projeto]
    discs_ordem = [d for d in DISCIPLINAS_PADRAO if d in disciplinas_ativas and (d != "SMC" or cfg["tem_smc"])]
    passos = [
        {"id": "prep", "label": "Preparação e salvamento dos arquivos", "peso": 3, "cor": "#0E2841"},
    ]
    if modo == "direto":
        passos.append({"id": "dir_ext", "label": "Extração de BASE_ATIVIDADES (carga direta)", "peso": 35, "cor": "#1560BD"})
        for d in discs_ordem:
            passos.append({"id": f"reg_{d}", "label": f"Registro de dados {d}", "peso": 12, "cor": COR_DISC_UI.get(d, "#1560BD")})
        passos.append({"id": "zip", "label": "Empacotamento final (.zip) e índice SQLite", "peso": 5, "cor": "#0E2841"})
        return passos

    passos.append({"id": "loc", "label": f"Localização de arquivos raiz e bases ({cod_projeto})", "peso": 4, "cor": "#0E2841"})
    for d in discs_ordem:
        cor = COR_DISC_UI.get(d, "#1560BD")
        passos.append({"id": f"ext_{d}", "label": f"Extração de dados {d}", "peso": 11, "cor": cor})
        passos.append({"id": f"reg_{d}", "label": f"Registro de dados {d}", "peso": 11, "cor": cor})
        passos.append({"id": f"mid_{d}", "label": f"Geração de Folha Resumo / POS-PROJ. ({d})", "peso": 5, "cor": cor})

    if rodar_controle:
        passos.extend([
            {"id": "ctrl_colabs", "label": "Carregamento de colaboradores oficiais", "peso": 3, "cor": "#0E2841"},
            {"id": "ctrl_ext_prod", "label": "Extração consolidada (Produção Qui-Qua)", "peso": 9, "cor": "#1560BD"},
            {"id": "ctrl_reg_xlsx", "label": "Registro da planilha CONTROLE_ATIVIDADES_*.xlsx", "peso": 9, "cor": "#2E7D32"},
            {"id": "ctrl_pdf_prod", "label": "Geração do Resumo Semanal (PDF/JPEG)", "peso": 6, "cor": "#1560BD"},
            {"id": "ctrl_ext_lev", "label": "Extração de dados Levantamento", "peso": 7, "cor": "#0284C7"},
            {"id": "ctrl_pdf_lev", "label": "Geração do Controle de Levantamento (PDF/JPEG)", "peso": 5, "cor": "#0284C7"},
            {"id": "ctrl_pdf_dev", "label": "Geração do PDF Desenvolvimento dos Colaboradores", "peso": 7, "cor": "#5B3A70"},
        ])
    passos.append({"id": "zip", "label": "Empacotamento final (.zip) e índice SQLite", "peso": 5, "cor": "#0E2841"})
    return passos


def _limpar_jobs_antigos(max_manter=25):
    with PROGRESS_LOCK:
        if len(PROGRESS_JOBS) <= max_manter:
            return
        concluidos = sorted(
            [(t.finished_at or 0, jid) for jid, t in PROGRESS_JOBS.items() if t.status != "running"]
        )
        excesso = len(PROGRESS_JOBS) - max_manter
        for _, jid in concluidos[:excesso]:
            PROGRESS_JOBS.pop(jid, None)


def _carregar_modulo_embutido(chave, nome_virtual):
    b64 = EMBEDDED_SCRIPTS_B64[chave]
    codigo = zlib.decompress(base64.b64decode(b64)).decode("utf-8")
    mod = types.ModuleType(nome_virtual)
    mod.__file__ = os.path.join(BASE_DIR, f"{nome_virtual}.py")
    exec(compile(codigo, mod.__file__, "exec"), mod.__dict__)
    return mod


def _garantir_coluna_sqlite(cur, tabela, coluna, definicao_sql):
    cur.execute(f"PRAGMA table_info({tabela})")
    cols = {row[1] for row in cur.fetchall()}
    if coluna not in cols:
        cur.execute(f"ALTER TABLE {tabela} ADD COLUMN {coluna} {definicao_sql}")


def init_db():
    conn = get_conn()
    cur = conn.cursor()

    cur.execute("""
        CREATE TABLE IF NOT EXISTS usuarios (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            senha_hash TEXT NOT NULL,
            nome_completo TEXT NOT NULL,
            iniciais TEXT NOT NULL DEFAULT 'US',
            perfil TEXT NOT NULL DEFAULT 'admin'
        )
    """)
    _garantir_coluna_sqlite(cur, "usuarios", "iniciais", "TEXT NOT NULL DEFAULT 'US'")
    _garantir_coluna_sqlite(cur, "usuarios", "perfil", "TEXT NOT NULL DEFAULT 'admin'")

    cur.execute("""
        CREATE TABLE IF NOT EXISTS colaboradores (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            projeto TEXT NOT NULL,
            nome TEXT NOT NULL,
            telefone TEXT NOT NULL DEFAULT '',
            funcao TEXT NOT NULL DEFAULT '',
            disciplina TEXT NOT NULL DEFAULT 'Projetos',
            UNIQUE(projeto, nome)
        )
    """)
    _garantir_coluna_sqlite(cur, "colaboradores", "telefone", "TEXT NOT NULL DEFAULT ''")
    _garantir_coluna_sqlite(cur, "colaboradores", "funcao", "TEXT NOT NULL DEFAULT ''")
    _garantir_coluna_sqlite(cur, "colaboradores", "disciplina", "TEXT NOT NULL DEFAULT 'Projetos'")

    cur.execute("""
        CREATE TABLE IF NOT EXISTS atividades (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            projeto TEXT NOT NULL,
            data TEXT NOT NULL,
            colaborador TEXT NOT NULL,
            tipo_servico TEXT NOT NULL,
            item_contrato TEXT NOT NULL,
            disciplina TEXT NOT NULL DEFAULT 'Projetos',
            etapa TEXT NOT NULL,
            origem_tipo TEXT NOT NULL DEFAULT 'PRODUCAO',
            qtd_projetos INTEGER NOT NULL DEFAULT 0,
            qtd_postes REAL NOT NULL DEFAULT 0,
            qtd_ucs REAL NOT NULL DEFAULT 0,
            qtd_km_amb REAL NOT NULL DEFAULT 0,
            qtd_km_fisc REAL NOT NULL DEFAULT 0,
            arquivo_origem TEXT NOT NULL DEFAULT '',
            atualizado_em TEXT NOT NULL
        )
    """)
    _garantir_coluna_sqlite(cur, "atividades", "disciplina", "TEXT NOT NULL DEFAULT 'Projetos'")
    _garantir_coluna_sqlite(cur, "atividades", "qtd_ucs", "REAL NOT NULL DEFAULT 0")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_ativ_proj_data ON atividades (projeto, data)")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_ativ_proj_colab ON atividades (projeto, colaborador)")

    cur.execute("""
        CREATE TABLE IF NOT EXISTS conversas_kpi (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            projeto TEXT NOT NULL,
            colaborador TEXT NOT NULL,
            data_conversa TEXT NOT NULL,
            anotacao TEXT NOT NULL,
            registrado_por TEXT NOT NULL,
            registrado_em TEXT NOT NULL,
            editado_em TEXT DEFAULT ''
        )
    """)
    _garantir_coluna_sqlite(cur, "conversas_kpi", "editado_em", "TEXT DEFAULT ''")

    cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='reunioes'")
    if cur.fetchone():
        cur.execute("SELECT COUNT(1) FROM conversas_kpi")
        if cur.fetchone()[0] == 0:
            try:
                cur.execute("""
                    INSERT INTO conversas_kpi (projeto, colaborador, data_conversa, anotacao, registrado_por, registrado_em, editado_em)
                    SELECT projeto, colaborador, data_reuniao, anotacao, registrado_por, registrado_em, '' FROM reunioes
                """)
            except Exception:
                pass

    for u, sh, nm, ini, pf in [
        ("caio.santos", hash_senha("204120422043"), "Caio Santos", "CS", "admin"),
        ("admin", hash_senha("afaplan2026"), "Administrador Geral", "AD", "admin"),
    ]:
        cur.execute(
            "INSERT OR IGNORE INTO usuarios (username, senha_hash, nome_completo, iniciais, perfil) VALUES (?, ?, ?, ?, ?)",
            (u, sh, nm, ini, pf),
        )
        cur.execute(
            "UPDATE usuarios SET iniciais = ? WHERE username = ? AND (iniciais IS NULL OR iniciais = '' OR iniciais = 'US')",
            (ini, u),
        )

    _garantir_coluna_sqlite(cur, "colaboradores", "grupo_eqtl", "TEXT NOT NULL DEFAULT ''")
    _garantir_coluna_sqlite(cur, "colaboradores", "frente_eqtl", "TEXT NOT NULL DEFAULT 'PROD'")
    _garantir_coluna_sqlite(cur, "colaboradores", "status_cor", "TEXT NOT NULL DEFAULT ''")
    _garantir_coluna_sqlite(cur, "colaboradores", "ordem_eqtl", "INTEGER NOT NULL DEFAULT 9999")

    _garantir_coluna_sqlite(cur, "conversas_kpi", "acao", "TEXT DEFAULT ''")
    _garantir_coluna_sqlite(cur, "conversas_kpi", "grupo_eqtl", "TEXT DEFAULT ''")
    _garantir_coluna_sqlite(cur, "conversas_kpi", "frente_eqtl", "TEXT DEFAULT 'PROD'")
    _garantir_coluna_sqlite(cur, "conversas_kpi", "status_cor", "TEXT DEFAULT ''")
    _garantir_coluna_sqlite(cur, "conversas_kpi", "origem_chave", "TEXT DEFAULT ''")
    cur.execute(
        "CREATE UNIQUE INDEX IF NOT EXISTS idx_conv_origem_chave "
        "ON conversas_kpi (origem_chave) WHERE origem_chave IS NOT NULL AND origem_chave <> ''"
    )

    cur.execute("""
        CREATE TABLE IF NOT EXISTS acoes_grupo_eqtl (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            projeto TEXT NOT NULL,
            frente_eqtl TEXT NOT NULL DEFAULT 'PROD',
            grupo_eqtl TEXT NOT NULL DEFAULT 'Levantadores',
            data_acao TEXT NOT NULL DEFAULT '',
            acao TEXT NOT NULL,
            registrado_por TEXT NOT NULL DEFAULT 'Gestor',
            registrado_em TEXT NOT NULL,
            editado_em TEXT DEFAULT '',
            origem_chave TEXT DEFAULT ''
        )
    """)
    cur.execute(
        "CREATE UNIQUE INDEX IF NOT EXISTS idx_acoes_grp_origem_chave "
        "ON acoes_grupo_eqtl (origem_chave) WHERE origem_chave IS NOT NULL AND origem_chave <> ''"
    )
    cur.execute(
        "CREATE INDEX IF NOT EXISTS idx_acoes_grp_proj "
        "ON acoes_grupo_eqtl (projeto, frente_eqtl, grupo_eqtl, data_acao)"
    )

    cur.execute("""
        CREATE TABLE IF NOT EXISTS meta_sistema (
            chave TEXT PRIMARY KEY,
            valor TEXT NOT NULL
        )
    """)

    for cod_p, cfg in PROJETOS_CONFIG.items():
        for nm, tel, func, disc in cfg["colabs_seed"]:
            cur.execute(
                "INSERT OR IGNORE INTO colaboradores (projeto, nome, telefone, funcao, disciplina) VALUES (?, ?, ?, ?, ?)",
                (cod_p, nm, tel, func, disc),
            )
        try:
            mc = _carregar_modulo_embutido(f"ctrl_{cod_p}", f"seed_ctrl_{cod_p}")
            for nm in getattr(mc, "COLABORADORES_OFICIAIS_FALLBACK", []):
                cur.execute(
                    "INSERT OR IGNORE INTO colaboradores (projeto, nome, telefone, funcao, disciplina) VALUES (?, ?, ?, ?, ?)",
                    (cod_p, nm, "Não informado", "Quadro Oficial", "Projetos"),
                )
        except Exception:
            pass

    cur.execute("SELECT valor FROM meta_sistema WHERE chave = 'seed_eqtl_resumo_acoes_v1'")
    if not cur.fetchone():
        try:
            _aplicar_seed_conversas_eqtl(cur)
            cur.execute(
                "INSERT OR REPLACE INTO meta_sistema (chave, valor) VALUES ('seed_eqtl_resumo_acoes_v1', ?)",
                (datetime.now().strftime("%Y-%m-%d %H:%M:%S"),),
            )
        except Exception as exc_seed:
            print(f"[AVISO SEED CONVERSAS EQTL] {exc_seed}", flush=True)

    conn.commit()
    conn.close()


def _mapear_disc_por_nome_destino(cod_projeto, nome_dest):
    n = str(nome_dest or "").upper()
    if "SMC" in n:
        return "SMC"
    if "AMBIENT" in n:
        return "Ambiental"
    if "FISCAL" in n:
        return "Fiscalização"
    return "Projetos"


def _copiar_logos_e_rh_locais(dir_origem):
    if not os.path.isdir(BASE_DIR):
        return
    for fn in os.listdir(BASE_DIR):
        src = os.path.join(BASE_DIR, fn)
        if not os.path.isfile(src):
            continue
        up = fn.upper()
        if (
            ("LOGO" in up and "AFAPLAN" in up and up.endswith((".PNG", ".JPG", ".JPEG")))
            or up == "DATA.XLSX"
            or ("PAINEL DE DADOS DOS COLABORADORES" in up and up.endswith((".XLSX", ".XLSM")))
        ):
            dest = os.path.join(dir_origem, fn)
            if not os.path.exists(dest):
                try:
                    shutil.copy2(src, dest)
                except Exception:
                    pass


def _salvar_manifest(cod_projeto, run_dir, manifest):
    p_run = os.path.join(run_dir, "manifest.json")
    p_latest = os.path.join(WORKSPACE_DIR, cod_projeto, "latest.json")
    os.makedirs(os.path.dirname(p_latest), exist_ok=True)
    with open(p_run, "w", encoding="utf-8") as f:
        json.dump(manifest, f, ensure_ascii=False, indent=2)
    with open(p_latest, "w", encoding="utf-8") as f:
        json.dump(manifest, f, ensure_ascii=False, indent=2)


def _carregar_manifest(cod_projeto):
    p_latest = os.path.join(WORKSPACE_DIR, cod_projeto, "latest.json")
    if os.path.exists(p_latest):
        try:
            with open(p_latest, "r", encoding="utf-8") as f:
                data = json.load(f)
            if data.get("run_dir") and os.path.isdir(data["run_dir"]):
                return data
        except Exception:
            pass
    return None


def _classificar_disciplina_item_row(cod_projeto, item_cod, tipo_serv, arq_orig):
    arq_up = str(arq_orig or "").upper()
    if cod_projeto == "2041" and ("SMC" in arq_up or item_cod in ("Item 18", "Item 29")):
        return "SMC"
    return obter_categoria_item(cod_projeto, str(item_cod), str(tipo_serv))


def _sanear_nome_arquivo_upload(filename):
    base = os.path.basename(str(filename or "")).strip()
    return base if base else "arquivo.xlsx"


def _com_init_seguro():
    if os.name == "nt":
        try:
            import pythoncom
            pythoncom.CoInitialize()
            return pythoncom
        except Exception:
            return None
    return None


def _com_uninit_seguro(pythoncom_mod):
    if pythoncom_mod is not None:
        try:
            pythoncom_mod.CoUninitialize()
        except Exception:
            pass


def _executar_etl_real_em_sandbox(cod_projeto, dir_origem, dir_enviados_raiz, dir_base_raiz,
                                  disciplinas_ativas, data_ref_dt, forcar_analise, logs, tracker=None,
                                  bases_usadas_out=None):
    r"""
    Executa as funcoes reais do script 2041 / 2042 / 2043 dentro de dir_origem / dir_enviados_raiz / dir_base_raiz,
    suportando uploads parciais e reportando progresso passo a passo em tempo real.
    """
    import openpyxl

    mod = _carregar_modulo_embutido(f"etl_{cod_projeto}", f"etl_{cod_projeto}_{datetime.now().strftime('%H%M%S%f')}")
    mod.PASTA_ORIGEM = dir_origem
    mod.PASTA_ENVIADOS_RAIZ = dir_enviados_raiz
    mod.PASTA_BASE_RAIZ = dir_base_raiz

    def _log_cap(msg):
        if tracker:
            linha = tracker.add_log(msg)
            logs.append(linha)
        else:
            linha = f"[{datetime.now().strftime('%H:%M:%S')}] {msg}"
            logs.append(linha)
            print(linha, flush=True)
    mod.log_etapa = _log_cap

    def _obter_datas_web():
        agora = datetime.now()
        subpasta = "RESULTADO PARCIAL" if agora.hour < 12 else "RESULTADO FINAL"
        p_env = os.path.join(dir_enviados_raiz, subpasta)
        p_bas = os.path.join(dir_base_raiz, subpasta)
        os.makedirs(p_env, exist_ok=True)
        os.makedirs(p_bas, exist_ok=True)
        dt_atual_rel = mod.obter_dia_util_anterior(data_ref_dt, mod.UF_PROJETO)
        dt_ant_rel = mod.obter_dia_util_anterior(dt_atual_rel, mod.UF_PROJETO)
        return (
            data_ref_dt.strftime("%Y_%m_%d"),
            dt_atual_rel.strftime("%Y_%m_%d"),
            data_ref_dt,
            dt_atual_rel,
            dt_ant_rel,
            p_env,
            p_bas,
        )
    mod.obter_datas_e_pastas = _obter_datas_web

    if forcar_analise:
        mod.eh_dia_exportacao_analise_pos_proj = lambda *_a, **_k: True

    if os.name != "nt":
        mod.recalcular_formulas_excel = lambda _c: False

    (
        data_vigente_str,
        data_util_anterior_str,
        hoje_dt,
        data_atual_relatorio_dt,
        _dia_ant_dt,
        pasta_enviados,
        pasta_base,
    ) = mod.obter_datas_e_pastas()

    if tracker:
        tracker.iniciar_passo("loc", f"Procurando arquivos raiz e bases em {cod_projeto} ({mod.UF_PROJETO})...", pct=10)
    _log_cap(f"=== ETL {cod_projeto} ({mod.UF_PROJETO}) | Ref.: {hoje_dt.strftime('%d/%m/%Y')} | Data Análise: {data_atual_relatorio_dt.strftime('%d/%m/%Y')} ===")

    todos_destinos = list(mod.EXECUTAR_PROCESSOS.keys())
    destinos_ativos = [
        nm for nm in todos_destinos
        if _mapear_disc_por_nome_destino(cod_projeto, nm) in disciplinas_ativas
    ]

    arquivos_usados = set()
    caminhos_destino = {}
    discs_com_raiz = set()
    for idx_d, nome in enumerate(sorted(destinos_ativos, key=len, reverse=True), 1):
        disc_nm = _mapear_disc_por_nome_destino(cod_projeto, nome)
        try:
            c_d = mod.localizar_arquivo(dir_origem, nome, arquivos_usados)
            caminhos_destino[nome] = c_d
            discs_com_raiz.add(disc_nm)
            _log_cap(f"-> Arquivo raiz localizado [{disc_nm}]: {os.path.basename(c_d)}")
        except FileNotFoundError:
            _log_cap(f"-> [AVISO] Arquivo raiz '{nome}' não enviado; disciplina ignorada nesta execução.")
            if tracker:
                tracker.pular_passo(f"ext_{disc_nm}", f"Raiz '{nome}' não enviado")
                tracker.pular_passo(f"reg_{disc_nm}", f"Raiz '{nome}' não enviado")
                tracker.pular_passo(f"mid_{disc_nm}", f"Raiz '{nome}' não enviado")
        if tracker:
            tracker.atualizar_passo("loc", 10 + int(45 * idx_d / max(1, len(destinos_ativos))), f"Verificados {idx_d}/{len(destinos_ativos)} destino(s)")

    if not caminhos_destino:
        _log_cap("-> [AVISO] Nenhum arquivo raiz correspondente encontrado no upload.")
        if tracker:
            tracker.concluir_passo("loc", "Nenhum arquivo raiz encontrado no upload")
        return pasta_enviados, data_util_anterior_str, {}, 0

    regras_ativas = [r for r in mod.REGRAS_EXTRACAO if r["arq_destino"] in caminhos_destino]
    origens_nec = sorted({r["arq_origem"] for r in regras_ativas}, key=len, reverse=True)
    caminhos_origem = {}
    for idx_o, nome_o in enumerate(origens_nec, 1):
        try:
            c_o = mod.localizar_arquivo(dir_origem, nome_o, arquivos_usados)
            caminhos_origem[nome_o] = c_o
            _log_cap(f"-> Arquivo base localizado: {os.path.basename(c_o)}")
        except FileNotFoundError:
            _log_cap(f"-> [AVISO] Arquivo base '{nome_o}' não enviado; regras dependentes serão puladas.")
        if tracker:
            tracker.atualizar_passo("loc", 55 + int(40 * idx_o / max(1, len(origens_nec))), f"Bases verificadas: {idx_o}/{len(origens_nec)}")

    if tracker:
        tracker.concluir_passo("loc", f"{len(caminhos_destino)} raiz(es) e {len(caminhos_origem)} base(s) localizada(s)")

    regras_por_dest = {n: [] for n in caminhos_destino}
    abas_por_orig = {}
    for r in regras_ativas:
        if r["arq_origem"] in caminhos_origem:
            regras_por_dest[r["arq_destino"]].append(r)
            abas_por_orig.setdefault(r["arq_origem"], set()).add(r["aba_origem"])

    ultimo_dest_orig = {}
    for n_d in caminhos_destino:
        for r in regras_por_dest.get(n_d, []):
            ultimo_dest_orig[r["arq_origem"]] = n_d

    logo_rel = mod.localizar_logo_afaplan_unico(dir_origem)
    wbs_orig_cache = {}
    novos_colabs = {}
    linhas_por_dest = {}
    total_linhas_etl = 0
    fn_rel_sem = getattr(mod, f"processar_relatorios_semanais_{cod_projeto}", None)
    fn_ad_go = getattr(mod, "processar_abas_analises_adicionais_go", None)

    pycom = _com_init_seguro()
    try:
        for nome_dest, caminho_dest in caminhos_destino.items():
            disc_d = _mapear_disc_por_nome_destino(cod_projeto, nome_dest)
            st_ext = f"ext_{disc_d}"
            st_reg = f"reg_{disc_d}"
            st_mid = f"mid_{disc_d}"

            _log_cap(f"--- Processando destino [{disc_d}]: {nome_dest} ---")
            if tracker:
                tracker.iniciar_passo(st_ext, f"Abrindo planilha raiz '{nome_dest}'...", pct=3, etapa_txt=f"Extração de dados {disc_d} em 3%...")

            snap_dv = mod.capturar_snapshot_listboxes_ooxml(caminho_dest)
            wb_dest = openpyxl.load_workbook(caminho_dest)
            if getattr(wb_dest, "_external_links", None):
                wb_dest._external_links.clear()
            mod.revisar_e_padronizar_nomes_workbook(wb_dest, nome_dest, chave_destino_prioritaria=nome_dest)

            lista_regras_d = regras_por_dest.get(nome_dest, [])
            n_regras = len(lista_regras_d)
            linhas_dest = 0

            if n_regras == 0:
                if tracker:
                    tracker.concluir_passo(st_ext, "Sem bases correspondentes enviadas (mantido layout)")
            else:
                if tracker:
                    tracker.atualizar_passo(st_ext, 8, f"0/{n_regras} regra(s) processada(s)", etapa_txt=f"Extração de dados {disc_d} em 8%...")
                    tracker.iniciar_passo(st_reg, "Preparando abas de destino...", pct=2, etapa_txt=f"Registro de dados {disc_d} em 2%...")

                for r_idx, regra in enumerate(lista_regras_d):
                    nome_orig = regra["arq_origem"]
                    base_ext_ini = 8 + int(92 * r_idx / max(1, n_regras))
                    base_ext_fim = 8 + int(92 * (r_idx + 1) / max(1, n_regras))
                    base_reg_ini = 5 + int(50 * r_idx / max(1, n_regras))
                    base_reg_fim = 5 + int(50 * (r_idx + 1) / max(1, n_regras))

                    if nome_orig not in wbs_orig_cache:
                        _log_cap(f"-> Lendo origem (streaming): {nome_orig}")
                        if tracker:
                            tracker.atualizar_passo(
                                st_ext, base_ext_ini,
                                f"Lendo base '{nome_orig}'...",
                                etapa_txt=f"Extração de dados {disc_d} em {base_ext_ini}%...",
                            )
                        if cod_projeto == "2043":
                            wb_o, eh_csv = mod.carregar_arquivo_origem(
                                caminhos_origem[nome_orig],
                                exigir_desbloqueio_senha=("CONTROLE PROJETOS E AMBIENTAL" in nome_orig.upper()),
                                abas_necessarias=abas_por_orig.get(nome_orig),
                            )
                        else:
                            wb_o, eh_csv = mod.carregar_arquivo_origem(
                                caminhos_origem[nome_orig],
                                abas_necessarias=abas_por_orig.get(nome_orig),
                            )
                        mod.revisar_e_padronizar_nomes_workbook(wb_o, nome_orig)
                        wbs_orig_cache[nome_orig] = (wb_o, eh_csv)

                    try:
                        ws_dest = mod.localizar_aba(wb_dest, regra["aba_destino"])
                        wb_orig, _ = wbs_orig_cache[nome_orig]
                        ws_orig = mod.localizar_aba(wb_orig, regra["aba_origem"])
                        est_o = mod.desativar_bloqueios_visuais(ws_orig)
                        est_d = mod.desativar_bloqueios_visuais(ws_dest)

                        mapa_o = mod.mapear_colunas_cabecalho(ws_orig, regra["linha_cab_origem"])
                        if cod_projeto == "2043":
                            mapa_d = mod.mapear_colunas_cabecalho(
                                ws_dest,
                                regra["linha_cab_destino"],
                                col_min=regra.get("col_min_destino", 1),
                                col_max=regra.get("col_max_destino", None),
                            )
                        else:
                            mapa_d = mod.mapear_colunas_cabecalho(ws_dest, regra["linha_cab_destino"])

                        pares = []
                        fmts = {}
                        for item_col in regra["colunas"]:
                            if isinstance(item_col, tuple):
                                gp, cn = item_col
                                try:
                                    io_idx = mod.obter_indice_coluna(mapa_o, f"{gp} - {cn}")
                                except KeyError:
                                    io_idx = mod.obter_indice_coluna(mapa_o, cn)
                                id_idx = mod.obter_indice_coluna(mapa_d, cn)
                                col_nm = cn
                            else:
                                col_nm = item_col
                                io_idx = mod.obter_indice_coluna(mapa_o, col_nm)
                                id_idx = mod.obter_indice_coluna(mapa_d, col_nm)
                            pares.append((io_idx, id_idx, col_nm))
                            for r_am in range(regra["linha_ini_destino"], min(regra["linha_ini_destino"] + 10, ws_dest.max_row + 1)):
                                fc = ws_dest.cell(row=r_am, column=id_idx).number_format
                                if fc and fc not in ("General", "@"):
                                    fmts[id_idx] = fc
                                    break

                        max_rd, _ = mod.obter_limites_reais_planilha(ws_dest, min_row_default=regra["linha_ini_destino"])
                        for r_clr in range(regra["linha_ini_destino"], max_rd + 1):
                            for _, id_idx, _ in pares:
                                mod.obter_celula_destino_segura(ws_dest, r_clr, id_idx).value = None

                        max_ro, _ = mod.obter_limites_reais_planilha(ws_orig, min_row_default=regra["linha_ini_origem"])
                        total_ro = max(1, max_ro - regra["linha_ini_origem"] + 1)
                        n_cop = 0
                        for off in range(total_ro):
                            ro = regra["linha_ini_origem"] + off
                            rd = regra["linha_ini_destino"] + off
                            for io_idx, id_idx, col_nm in pares:
                                mod.copiar_celula_preservando_formato(
                                    ws_orig.cell(row=ro, column=io_idx),
                                    ws_dest, rd, id_idx,
                                    col_nome=col_nm,
                                    fmt_padrao_dest=fmts.get(id_idx),
                                )
                            n_cop += 1
                            if tracker and (off == 0 or n_cop == total_ro or (n_cop % 50 == 0)):
                                fr = n_cop / total_ro
                                p_ext = base_ext_ini + int((base_ext_fim - base_ext_ini) * fr)
                                p_reg = base_reg_ini + int((base_reg_fim - base_reg_ini) * fr)
                                det = f"Aba '{regra['aba_origem']}' → '{regra['aba_destino']}' ({n_cop}/{total_ro} linhas)"
                                tracker.atualizar_passo(
                                    st_ext, p_ext, det,
                                    etapa_txt=f"Extração de dados {disc_d} em {p_ext}%...",
                                    throttle_s=0.06,
                                )
                                tracker.atualizar_passo(
                                    st_reg, p_reg, det,
                                    throttle_s=0.06,
                                )

                        mod.restaurar_bloqueios_visuais(ws_dest, est_d)
                        mod.restaurar_bloqueios_visuais(ws_orig, est_o)
                        linhas_dest += n_cop
                        total_linhas_etl += n_cop
                        _log_cap(f"   -> {nome_orig} [{regra['aba_origem']}] -> {nome_dest} [{regra['aba_destino']}]: {n_cop} linha(s).")
                    except Exception as exc_reg:
                        _log_cap(f"   -> [ERRO REGRA] {nome_orig} -> {nome_dest} [{regra['aba_destino']}]: {exc_reg}")

                if tracker:
                    tracker.concluir_passo(st_ext, f"{linhas_dest} linha(s) extraída(s) de {n_regras} regra(s)")

            for n_o in [k for k in list(wbs_orig_cache) if ultimo_dest_orig.get(k) == nome_dest]:
                wb_l, _ = wbs_orig_cache.pop(n_o)
                wb_l.close()
            gc.collect()

            if tracker:
                tracker.iniciar_passo(st_reg, "Revisando novos colaboradores e relatórios semanais...", pct=58, etapa_txt=f"Registro de dados {disc_d} em 58%...")
            mod.coletar_novos_colaboradores_workbook(nome_dest, wb_dest, novos_colabs)
            if fn_rel_sem:
                fn_rel_sem(wb_dest, nome_dest, data_atual_relatorio_dt, caminho_logo=logo_rel)

            if tracker:
                tracker.atualizar_passo(st_reg, 70, "Atualizando aba ANALISE POS-PROJ....", etapa_txt=f"Registro de dados {disc_d} em 70%...")
            mod.processar_aba_analise_pos_proj(wb_dest, nome_dest, data_atual_relatorio_dt, caminho_logo=logo_rel)
            if fn_ad_go:
                fn_ad_go(wb_dest, nome_dest, data_atual_relatorio_dt, caminho_logo=logo_rel)

            ext = os.path.splitext(caminho_dest)[1] or ".xlsx"
            novo_nome = f"{data_util_anterior_str} - {nome_dest}{ext}"
            caminho_final = os.path.join(pasta_enviados, novo_nome)
            if getattr(wb_dest, "_external_links", None):
                wb_dest._external_links.clear()
            if tracker:
                tracker.atualizar_passo(st_reg, 82, "Validando fórmulas e blindando listboxes OOXML...", etapa_txt=f"Registro de dados {disc_d} em 82%...")
            mod.atualizar_celula_atual_na_planilha(wb_dest, data_atual_relatorio_dt)
            mod.sanear_e_validar_formulas_workbook(wb_dest, novo_nome)
            for sn in wb_dest.sheetnames:
                mod.ignorar_erros_formulas_planilha(wb_dest[sn])

            c_tmp = caminho_final + ".tmp_seguro.xlsx"
            mod.verificar_e_reparar_listboxes_workbook(wb_dest, novo_nome, abas_originais=snap_dv.get("abas_originais"))
            wb_dest.save(c_tmp)
            if tracker:
                tracker.atualizar_passo(st_reg, 93, f"Gravando '{novo_nome}'...", etapa_txt=f"Registro de dados {disc_d} em 93%...")
            mod.restaurar_e_blindar_listboxes_ooxml_no_zip(c_tmp, snapshot_original=snap_dv)
            mod.sanear_drawings_ooxml_no_zip(c_tmp)
            if os.path.exists(caminho_final):
                os.remove(caminho_final)
            os.replace(c_tmp, caminho_final)
            wb_dest.close()
            del wb_dest
            gc.collect()
            if tracker:
                tracker.concluir_passo(st_reg, f"Salvo: {novo_nome} ({linhas_dest} reg.)")

            if tracker:
                tracker.iniciar_passo(st_mid, "Gerando Folha Resumo (PDF e JPEG)...", pct=15, etapa_txt=f"Gerando Folha Resumo ({disc_d}) em 15%...")
            mod.gerar_pdf_e_jpeg_resumo(caminho_final, nome_dest, data_util_anterior_str, data_atual_relatorio_dt, pasta_enviados)
            if tracker:
                tracker.atualizar_passo(st_mid, 60, "Gerando Análise POS-PROJ. (PDF e JPEG)...", etapa_txt=f"Gerando Análise POS-PROJ. ({disc_d}) em 60%...")
            mod.gerar_pdf_e_jpeg_analise_pos_proj(caminho_final, nome_dest, data_util_anterior_str, hoje_dt, pasta_enviados, data_atual_relatorio_dt=data_atual_relatorio_dt)
            if tracker:
                tracker.concluir_passo(st_mid, "PDFs e JPEGs gerados")
            linhas_por_dest[nome_dest] = linhas_dest

        mod.emitir_relatorio_novos_colaboradores(novos_colabs, pasta_enviados, data_util_anterior_str, mod.UF_PROJETO)
    finally:
        for wb_l, _ in wbs_orig_cache.values():
            try:
                wb_l.close()
            except Exception:
                pass
        try:
            mod.encerrar_excel_com_compartilhado()
        except Exception:
            pass
        _com_uninit_seguro(pycom)
        gc.collect()

    for nome_o, c_o in caminhos_origem.items():
        ext_o = os.path.splitext(c_o)[1]
        dest_base = os.path.join(pasta_base, f"{data_vigente_str} - {nome_o}{ext_o}")
        shutil.copy2(c_o, dest_base)
        if bases_usadas_out is not None:
            bases_usadas_out.append({
                "orig_path": c_o,
                "orig_nome": os.path.basename(c_o),
                "base_path": dest_base,
                "nome_dest": os.path.basename(dest_base),
                "regra_nome": nome_o,
            })

    return pasta_enviados, data_util_anterior_str, linhas_por_dest, total_linhas_etl


def _executar_controle_em_sandbox(cod_projeto, dir_origem, dir_enviados_raiz, dir_controle, data_ref_dt, logs, tracker=None):
    mc = _carregar_modulo_embutido(f"ctrl_{cod_projeto}", f"ctrl_{cod_projeto}_{datetime.now().strftime('%H%M%S%f')}")
    mc.PASTA_ORIGEM = dir_origem
    mc.PASTA_ENVIADOS_RAIZ = dir_enviados_raiz
    mc.PASTA_SAIDA = dir_controle
    if os.name != "nt":
        mc.recalcular_excel_com = lambda _c: False

    estagio_ctrl = {"atual": "colabs", "prod_ok": 0, "lev_ok": 0}
    total_fontes_prod = max(1, len(getattr(mc, "FONTES_PROJETO", [])))
    total_fontes_lev = max(1, len(getattr(mc, "FONTES_LEVANTAMENTO", [])))

    def _log_c(msg):
        if tracker:
            linha = tracker.add_log(msg)
            logs.append(linha)
            if "Extraído '" in msg and estagio_ctrl["atual"] == "prod":
                estagio_ctrl["prod_ok"] += 1
                pct = min(96, 10 + int(85 * estagio_ctrl["prod_ok"] / total_fontes_prod))
                tracker.atualizar_passo("ctrl_ext_prod", pct, msg.strip()[:110], etapa_txt=f"Extração consolidada (Produção) em {pct}%...")
            elif "[CONT. LEVANTAMENTO -" in msg and estagio_ctrl["atual"] == "lev":
                estagio_ctrl["lev_ok"] += 1
                pct = min(96, 15 + int(80 * estagio_ctrl["lev_ok"] / total_fontes_lev))
                tracker.atualizar_passo("ctrl_ext_lev", pct, msg.strip()[:110], etapa_txt=f"Extração de dados Levantamento em {pct}%...")
        else:
            linha = f"[{datetime.now().strftime('%H:%M:%S')}] {msg}"
            logs.append(linha)
            print(linha, flush=True)
    mc.log = _log_c

    os.makedirs(dir_controle, exist_ok=True)
    pastas_busca = mc.obter_pastas_busca(dir_origem)
    qui_ini, qua_fim = mc.obter_semana_anterior_qui_qua(data_ref_dt)
    periodo_lbl = f"{qui_ini.strftime('%d/%m/%Y')} a {qua_fim.strftime('%d/%m/%Y')}"
    _log_c(f"=== CONTROLE DE ATIVIDADES {cod_projeto} ({mc.UF_PROJETO}) | Semana Fechada (Qui a Qua): {periodo_lbl} ===")

    if tracker:
        tracker.iniciar_passo("ctrl_colabs", "Lendo data.xlsx / Painel / lista oficial...", pct=25, etapa_txt="Carregamento de colaboradores oficiais em 25%...")
    colabs = mc.carregar_colaboradores_oficiais(pastas_busca)
    resolver = mc.construir_resolvedor_nomes(colabs)
    if tracker:
        tracker.concluir_passo("ctrl_colabs", f"{len(colabs)} colaborador(es) carregado(s)")

    estagio_ctrl["atual"] = "prod"
    if tracker:
        tracker.iniciar_passo("ctrl_ext_prod", f"Lendo {total_fontes_prod} fonte(s) de produção...", pct=10, etapa_txt="Extração consolidada (Produção) em 10%...")
    agregados, just_bases, arqs_lidos = mc.extrair_base_consolidada(pastas_busca, resolver)
    colabs.sort(key=lambda x: mc.norm_chave(x))
    if tracker:
        tracker.concluir_passo("ctrl_ext_prod", f"{len(arqs_lidos)} base(s) lida(s) | {len(agregados)} lançamento(s)")

    logo_p, logo_i = mc.localizar_logos_afaplan(pastas_busca)
    caminho_ctrl_xlsx = os.path.join(dir_controle, mc.ARQUIVO_SAIDA_NOME)

    pycom = _com_init_seguro()
    try:
        if tracker:
            tracker.iniciar_passo("ctrl_reg_xlsx", "Montando KPIs, tabelas individuais e 6 gráficos...", pct=20, etapa_txt="Registro da planilha CONTROLE_ATIVIDADES em 20%...")
        matriz_dia = mc.gerar_planilha_controle(caminho_ctrl_xlsx, colabs, agregados, just_bases, qui_ini, caminho_logo=logo_p)
        if tracker:
            tracker.atualizar_passo("ctrl_reg_xlsx", 75, "Recalculando fórmulas (Excel COM)...", etapa_txt="Registro da planilha CONTROLE_ATIVIDADES em 75%...")
        mc.recalcular_excel_com(caminho_ctrl_xlsx)
        if tracker:
            tracker.concluir_passo("ctrl_reg_xlsx", f"Salvo: {mc.ARQUIVO_SAIDA_NOME}")

        if tracker:
            tracker.iniciar_passo("ctrl_pdf_prod", "Renderizando Resumo Semanal (PDF + JPEGs)...", pct=25, etapa_txt="Geração do Resumo Semanal em 25%...")
        mc.gerar_resumo_semana_anterior_pdf_jpeg(dir_controle, colabs, matriz_dia, qui_ini, qua_fim, logo_p, logo_i)
        if tracker:
            tracker.concluir_passo("ctrl_pdf_prod", "PDF, Folha 01 JPEG e _TABELA.jpeg gerados")

        estagio_ctrl["atual"] = "lev"
        if tracker:
            tracker.iniciar_passo("ctrl_ext_lev", f"Lendo {total_fontes_lev} fonte(s) de levantamento...", pct=15, etapa_txt="Extração de dados Levantamento em 15%...")
        agregados_lev, matriz_dia_lev, fontes_lev = mc.extrair_base_levantamento(pastas_busca, resolver)
        if tracker:
            tracker.concluir_passo("ctrl_ext_lev", f"{len(fontes_lev)} folha(s) lida(s) | {len(agregados_lev)} lançamento(s)")

        if tracker:
            tracker.iniciar_passo("ctrl_pdf_lev", "Renderizando Controle de Levantamento (PDF + JPEGs)...", pct=25, etapa_txt="Geração do Controle de Levantamento em 25%...")
        mc.gerar_resumo_semana_anterior_pdf_jpeg(
            dir_controle, colabs, matriz_dia_lev, qui_ini, qua_fim, logo_p, logo_i,
            prefixo_arquivo="CONTROLE_LEVANTAMENTO",
            titulo_dashboard="APROVEITAMENTO — CONTROLE DE LEVANTAMENTO POR DISCIPLINA",
            titulo_tabela="CONTROLE SEMANAL DE LEVANTAMENTO POR DISCIPLINA",
            rotulo_rodape="Controle Semanal de Levantamento por Disciplina",
            modo_disciplina=True,
        )
        if tracker:
            tracker.concluir_passo("ctrl_pdf_lev", "PDF e JPEGs de levantamento gerados")

        if tracker:
            tracker.iniciar_passo("ctrl_pdf_dev", f"Renderizando fichas de {len(colabs)} colaboradores...", pct=20, etapa_txt="Geração do PDF Desenvolvimento dos Colaboradores em 20%...")
        mc.gerar_pdf_desenvolvimento_colaboradores(dir_controle, colabs, matriz_dia, matriz_dia_lev, qui_ini, qua_fim, logo_p, logo_i)
        if tracker:
            tracker.concluir_passo("ctrl_pdf_dev", "PDF individual gerado com sucesso")
    finally:
        _com_uninit_seguro(pycom)

    regs_sqlite = []
    for (dt_r, colab_r, tipo_s, item_c, etapa_r, arq_o), (qp, qpo, qka, qkf) in agregados.items():
        disc_r = _classificar_disciplina_item_row(cod_projeto, item_c, tipo_s, arq_o)
        regs_sqlite.append({
            "data": dt_r.strftime("%Y-%m-%d"),
            "colaborador": colab_r,
            "tipo_servico": tipo_s,
            "item_contrato": item_c,
            "disciplina": disc_r,
            "etapa": etapa_r,
            "origem_tipo": "PRODUCAO",
            "qtd_projetos": int(qp),
            "qtd_postes": 0.0 if disc_r == "SMC" else float(qpo),
            "qtd_ucs": float(qpo) if disc_r == "SMC" else 0.0,
            "qtd_km_amb": float(qka),
            "qtd_km_fisc": float(qkf),
            "arquivo_origem": str(arq_o),
        })
    for (dt_r, colab_r, tipo_s, item_c, etapa_r, arq_o), (qp, qpo, qka, qkf) in agregados_lev.items():
        disc_r = _classificar_disciplina_item_row(cod_projeto, item_c, tipo_s, arq_o)
        regs_sqlite.append({
            "data": dt_r.strftime("%Y-%m-%d"),
            "colaborador": colab_r,
            "tipo_servico": tipo_s,
            "item_contrato": item_c,
            "disciplina": disc_r,
            "etapa": etapa_r,
            "origem_tipo": "LEVANTAMENTO",
            "qtd_projetos": int(qp),
            "qtd_postes": 0.0 if disc_r == "SMC" else float(qpo),
            "qtd_ucs": float(qpo) if disc_r == "SMC" else 0.0,
            "qtd_km_amb": float(qka),
            "qtd_km_fisc": float(qkf),
            "arquivo_origem": str(arq_o),
        })
    return regs_sqlite, periodo_lbl


def _extrair_sqlite_de_controle_xlsx(caminho_xlsx, cod_projeto, tracker=None):
    regs = []
    if tracker:
        tracker.iniciar_passo("dir_ext", "Lendo aba BASE_ATIVIDADES...", pct=5, etapa_txt="Extração de BASE_ATIVIDADES em 5%...")
    df_b = pd.read_excel(caminho_xlsx, sheet_name="BASE_ATIVIDADES")
    tot = max(1, len(df_b))
    for i, (_, r) in enumerate(df_b.iterrows(), 1):
        dt = pd.to_datetime(r.get("DATA"), errors="coerce")
        if pd.isna(dt):
            continue
        colab = str(r.get("COLABORADOR") or "").strip()
        if not colab or colab.lower() == "nan":
            continue
        item_c = str(r.get("ITEM_CONTRATO") or "Item 05").strip()
        tipo_s = str(r.get("TIPO_SERVICO") or "PROJETO").strip()
        etapa = str(r.get("ETAPA") or "Produção").strip()
        arq_o = str(r.get("ARQUIVO_ORIGEM") or os.path.basename(caminho_xlsx)).strip()
        disc = _classificar_disciplina_item_row(cod_projeto, item_c, tipo_s, arq_o)
        qpo = float(pd.to_numeric(r.get("QTD_POSTES_UC"), errors="coerce") or 0)
        regs.append({
            "data": dt.strftime("%Y-%m-%d"),
            "colaborador": colab,
            "tipo_servico": tipo_s,
            "item_contrato": item_c,
            "disciplina": disc,
            "etapa": etapa,
            "origem_tipo": "LEVANTAMENTO" if "LEV" in etapa.upper() else "PRODUCAO",
            "qtd_projetos": int(round(float(pd.to_numeric(r.get("QTD_PROJETOS"), errors="coerce") or 0))),
            "qtd_postes": 0.0 if disc == "SMC" else qpo,
            "qtd_ucs": qpo if disc == "SMC" else 0.0,
            "qtd_km_amb": float(pd.to_numeric(r.get("QTD_KM_AMBIENTAL"), errors="coerce") or 0),
            "qtd_km_fisc": float(pd.to_numeric(r.get("QTD_KM_FISCALIZACAO"), errors="coerce") or 0),
            "arquivo_origem": arq_o,
        })
        if tracker and (i == 1 or i == tot or i % 200 == 0):
            pct = 5 + int(95 * i / tot)
            tracker.atualizar_passo("dir_ext", pct, f"Lida linha {i}/{tot} ({len(regs)} válidas)", etapa_txt=f"Extração de BASE_ATIVIDADES em {pct}%...", throttle_s=0.06)
    if tracker:
        tracker.concluir_passo("dir_ext", f"{len(regs)} registro(s) extraído(s)")
    return regs


def _executar_pipeline_em_pastas(cod_projeto, run_id, run_dir, dir_orig, dir_env, dir_base, dir_ctrl,
                                 disciplinas_ativas, data_ref_dt, forcar_analise, rodar_controle,
                                 simular, tem_raiz_enviado, arq_ctrl_direto, tracker=None,
                                 nomes_bases_upload=None):
    cfg = PROJETOS_CONFIG[cod_projeto]
    logs = []
    registros = []
    periodo_ctrl = "-"
    linhas_por_dest = {}
    bases_usadas = []

    if tracker:
        tracker.concluir_passo("prep", "Arquivos preparados na pasta isolada")

    def _add_log(msg):
        if tracker:
            logs.append(tracker.add_log(msg))
        else:
            linha = f"[{datetime.now().strftime('%H:%M:%S')}] {msg}"
            logs.append(linha)
            print(linha, flush=True)

    if simular:
        if tracker:
            tracker.iniciar_passo("loc", "Preparando base simulada controlada...", pct=40)
        _add_log(f"Executando simulação controlada para {cfg['nome']}...")
        registros = _gerar_dados_simulados(cod_projeto)
        df_s = pd.DataFrame(registros)
        hoje_s = data_ref_dt.strftime("%Y_%m_%d")
        sub_env = os.path.join(dir_env, "RESULTADO FINAL")
        os.makedirs(sub_env, exist_ok=True)
        if tracker:
            tracker.concluir_passo("loc", f"{len(registros)} registro(s) simulado(s) pronto(s)")

        for disc, nome_p in cfg["padroes_raiz"].items():
            if disc not in disciplinas_ativas:
                continue
            sub_df = df_s[df_s["disciplina"] == disc]
            tot_d = max(1, len(sub_df))
            if tracker:
                for p_val in (25, 55, 85, 100):
                    n_lin = int(round(tot_d * p_val / 100.0))
                    tracker.atualizar_passo(
                        f"ext_{disc}", p_val,
                        f"Lendo registros simulados ({n_lin}/{len(sub_df)})",
                        etapa_txt=f"Extração de dados {disc} em {p_val}%...",
                    )
                    time.sleep(0.08)
                tracker.concluir_passo(f"ext_{disc}", f"{len(sub_df)} registro(s) extraído(s)")
                _add_log(f"-> Extração de dados {disc} concluída ({len(sub_df)} reg.).")

                tracker.iniciar_passo(f"reg_{disc}", f"Gravando aba BASE_EXTRAIDA ({nome_p})...", pct=5, etapa_txt=f"Registro de dados {disc} em 5%...")
                time.sleep(0.08)
                tracker.atualizar_passo(f"reg_{disc}", 45, f"Formatando planilha {nome_p}...", etapa_txt=f"Registro de dados {disc} em 45%...")

            c_out = os.path.join(sub_env, f"{hoje_s} - {nome_p}")
            with pd.ExcelWriter(c_out, engine="openpyxl") as wr:
                sub_df.to_excel(wr, sheet_name="BASE_EXTRAIDA", index=False)

            if tracker:
                tracker.concluir_passo(f"reg_{disc}", f"Salvo: {os.path.basename(c_out)}")
                tracker.pular_passo(f"mid_{disc}", "Simulação: mídias geradas via Controle de Atividades")
            _add_log(f"-> Registro de dados {disc} concluído: {os.path.basename(c_out)}")
            linhas_por_dest[nome_p] = len(sub_df)

        if rodar_controle:
            mc = _carregar_modulo_embutido(f"ctrl_{cod_projeto}", f"sim_ctrl_{cod_projeto}_{run_id}")
            qui_i, qua_f = mc.obter_semana_anterior_qui_qua(data_ref_dt)
            periodo_ctrl = f"{qui_i.strftime('%d/%m/%Y')} a {qua_f.strftime('%d/%m/%Y')}"

            if tracker:
                tracker.iniciar_passo("ctrl_colabs", "Listando colaboradores simulados...", pct=40)
            colabs_s = sorted({r["colaborador"] for r in registros})
            if tracker:
                tracker.concluir_passo("ctrl_colabs", f"{len(colabs_s)} colaborador(es)")

            if tracker:
                tracker.iniciar_passo("ctrl_ext_prod", "Consolidando produção simulada...", pct=25, etapa_txt="Extração consolidada (Produção) em 25%...")
            ag_p, ag_l = {}, {}
            tot_r = max(1, len(registros))
            for idx_r, r in enumerate(registros, 1):
                d_obj = datetime.strptime(r["data"], "%Y-%m-%d").date()
                k = (d_obj, r["colaborador"], r["tipo_servico"], r["item_contrato"], r["etapa"], r["arquivo_origem"])
                tgt = ag_l if r["origem_tipo"] == "LEVANTAMENTO" else ag_p
                if k not in tgt:
                    tgt[k] = [0, 0.0, 0.0, 0.0]
                tgt[k][0] += int(r["qtd_projetos"])
                tgt[k][1] += float(r["qtd_ucs"] if r["disciplina"] == "SMC" else r["qtd_postes"])
                tgt[k][2] += float(r["qtd_km_amb"])
                tgt[k][3] += float(r["qtd_km_fisc"])
                if tracker and (idx_r % 60 == 0 or idx_r == tot_r):
                    pct = 25 + int(70 * idx_r / tot_r)
                    tracker.atualizar_passo("ctrl_ext_prod", pct, f"Consolidados {idx_r}/{tot_r} registros", throttle_s=0.05)
            if tracker:
                tracker.concluir_passo("ctrl_ext_prod", f"{len(ag_p)} lançamento(s) de produção")

            logo_p, logo_i = mc.localizar_logos_afaplan([dir_orig, BASE_DIR])
            mc.UF_PROJETO = cfg["uf"]
            c_ctrl = os.path.join(dir_ctrl, mc.ARQUIVO_SAIDA_NOME)

            if tracker:
                tracker.iniciar_passo("ctrl_reg_xlsx", "Gerando planilha com KPIs e 6 gráficos...", pct=25, etapa_txt="Registro da planilha CONTROLE_ATIVIDADES em 25%...")
            mat = mc.gerar_planilha_controle(c_ctrl, colabs_s, ag_p, {}, qui_i, caminho_logo=logo_p)
            if tracker:
                tracker.concluir_passo("ctrl_reg_xlsx", f"Salvo: {mc.ARQUIVO_SAIDA_NOME}")

            if tracker:
                tracker.iniciar_passo("ctrl_pdf_prod", "Renderizando Resumo Semanal (PDF + JPEG)...", pct=30, etapa_txt="Geração do Resumo Semanal em 30%...")
            mc.gerar_resumo_semana_anterior_pdf_jpeg(dir_ctrl, colabs_s, mat, qui_i, qua_f, logo_p, logo_i)
            if tracker:
                tracker.concluir_passo("ctrl_pdf_prod", "PDF e JPEGs gerados")

            if tracker:
                tracker.iniciar_passo("ctrl_ext_lev", "Consolidando levantamento por disciplina...", pct=40, etapa_txt="Extração de dados Levantamento em 40%...")
            mat_l = {}
            for (dt_l, nm_l, tp_l, it_l, _et_l, _ao_l), (qp_l, qpo_l, qka_l, qkf_l) in ag_l.items():
                eh_smc_l = (cod_projeto == "2041" and it_l in ("Item 18", "Item 29"))
                entry = mat_l.setdefault((nm_l, dt_l), {
                    "itens": set(), "por_item": {}, "proj": 0, "postes": 0.0, "km_amb": 0.0, "km_fisc": 0.0,
                    "proj_proj": 0, "postes_proj": 0.0, "proj_amb": 0, "km_amb_item": 0.0,
                    "proj_fisc": 0, "postes_fisc": 0.0, "proj_smc": 0, "ucs_smc": 0.0,
                })
                entry["itens"].add(it_l)
                pi = entry["por_item"].setdefault(it_l, {"proj": 0, "postes": 0.0, "km_amb": 0.0, "km_fisc": 0.0, "tipo": tp_l, "eh_smc": eh_smc_l})
                pi["proj"] += qp_l; pi["postes"] += qpo_l; pi["km_amb"] += qka_l; pi["km_fisc"] += qkf_l
                entry["proj"] += qp_l; entry["postes"] += qpo_l; entry["km_amb"] += qka_l; entry["km_fisc"] += qkf_l
                if eh_smc_l:
                    entry["proj_smc"] += qp_l; entry["ucs_smc"] += qpo_l
                elif tp_l == "ESTUDOS AMBIENTAIS":
                    entry["proj_amb"] += qp_l; entry["km_amb_item"] += qka_l
                elif tp_l == "FISCALIZAÇÃO":
                    entry["proj_fisc"] += qp_l; entry["postes_fisc"] += qpo_l
                else:
                    entry["proj_proj"] += qp_l; entry["postes_proj"] += qpo_l
            if tracker:
                tracker.concluir_passo("ctrl_ext_lev", f"{len(ag_l)} lançamento(s) de levantamento")

            if tracker:
                tracker.iniciar_passo("ctrl_pdf_lev", "Renderizando Controle de Levantamento...", pct=35, etapa_txt="Geração do Controle de Levantamento em 35%...")
            mc.gerar_resumo_semana_anterior_pdf_jpeg(
                dir_ctrl, colabs_s, mat_l, qui_i, qua_f, logo_p, logo_i,
                prefixo_arquivo="CONTROLE_LEVANTAMENTO",
                titulo_dashboard="APROVEITAMENTO — CONTROLE DE LEVANTAMENTO POR DISCIPLINA",
                titulo_tabela="CONTROLE SEMANAL DE LEVANTAMENTO POR DISCIPLINA",
                rotulo_rodape="Controle Semanal de Levantamento por Disciplina",
                modo_disciplina=True,
            )
            if tracker:
                tracker.concluir_passo("ctrl_pdf_lev", "PDF e JPEGs de levantamento gerados")

            if tracker:
                tracker.iniciar_passo("ctrl_pdf_dev", f"Renderizando fichas de {len(colabs_s)} colaboradores...", pct=30, etapa_txt="Geração do PDF Desenvolvimento dos Colaboradores em 30%...")
            mc.gerar_pdf_desenvolvimento_colaboradores(dir_ctrl, colabs_s, mat, mat_l, qui_i, qua_f, logo_p, logo_i)
            if tracker:
                tracker.concluir_passo("ctrl_pdf_dev", "PDF individual gerado")
        _add_log(f"Simulação concluída: {len(registros)} registros e arquivos gerados.")

    elif arq_ctrl_direto and not tem_raiz_enviado:
        _add_log(f"Carga direta detectada: {os.path.basename(arq_ctrl_direto)}")
        registros = _extrair_sqlite_de_controle_xlsx(arq_ctrl_direto, cod_projeto, tracker=tracker)
        for disc in [d for d in DISCIPLINAS_PADRAO if d in disciplinas_ativas and (d != "SMC" or cfg["tem_smc"])]:
            qtd_d = sum(1 for r in registros if r["disciplina"] == disc)
            if tracker:
                tracker.iniciar_passo(f"reg_{disc}", f"Agrupando {qtd_d} reg. de {disc}...", pct=40, etapa_txt=f"Registro de dados {disc} em 40%...")
                tracker.concluir_passo(f"reg_{disc}", f"{qtd_d} registro(s) indexado(s)")
        _add_log(f"{len(registros)} registro(s) extraído(s) de BASE_ATIVIDADES.")

    else:
        _pasta_env_final, _dt_ant_s, linhas_por_dest, _tot_l = _executar_etl_real_em_sandbox(
            cod_projeto, dir_orig, dir_env, dir_base, disciplinas_ativas, data_ref_dt, forcar_analise, logs,
            tracker=tracker, bases_usadas_out=bases_usadas,
        )
        if rodar_controle:
            registros, periodo_ctrl = _executar_controle_em_sandbox(
                cod_projeto, dir_orig, dir_env, dir_ctrl, data_ref_dt, logs, tracker=tracker
            )

    # Indexação + ZIP com progresso real por arquivo
    if tracker:
        tracker.iniciar_passo("zip", "Indexando saídas geradas...", pct=10, etapa_txt="Empacotamento final (.zip) em 10%...")
    arquivos_raiz = {}
    midias_raiz = {}
    arquivos_ctrl = {}
    alertas = {}
    arquivos_base = {}

    for root, _, files in os.walk(dir_env):
        if "_BACKUP_SEGURANCA" in root:
            continue
        for fn in sorted(files):
            if fn.endswith(".tmp_seguro.xlsx") or fn.startswith("~$"):
                continue
            full = os.path.join(root, fn)
            low = fn.lower()
            if low.endswith((".xlsx", ".xlsm")):
                disc = _mapear_disc_por_nome_destino(cod_projeto, fn)
                arquivos_raiz[f"raiz_{len(arquivos_raiz)}"] = {"label": f"Raiz {disc} — {fn}", "nome": fn, "caminho": full, "disc": disc}
            elif low.endswith((".jpeg", ".jpg", ".png")):
                midias_raiz[f"mraiz_{len(midias_raiz)}"] = {"label": fn, "nome": fn, "caminho": full, "tipo": "imagem"}
            elif low.endswith(".pdf"):
                midias_raiz[f"mraiz_{len(midias_raiz)}"] = {"label": fn, "nome": fn, "caminho": full, "tipo": "pdf"}
            elif low.endswith(".txt"):
                alertas[f"al_{len(alertas)}"] = {"label": fn, "nome": fn, "caminho": full, "tipo": "txt"}

    for fn in sorted(os.listdir(dir_ctrl)):
        full = os.path.join(dir_ctrl, fn)
        if not os.path.isfile(full) or fn.startswith("~$"):
            continue
        low = fn.lower()
        tipo = "excel" if low.endswith(".xlsx") else ("imagem" if low.endswith((".jpeg", ".jpg")) else "pdf")
        arquivos_ctrl[f"ctrl_{len(arquivos_ctrl)}"] = {"label": fn, "nome": fn, "caminho": full, "tipo": tipo}

    # Indexa os arquivos base efetivamente utilizados na extração (ETL, Carga Direta e uploads de base)
    mapa_orig_por_dest = {
        os.path.abspath(b["base_path"]): b for b in bases_usadas
    }
    orig_usados_nomes = {b["orig_nome"].lower() for b in bases_usadas}
    base_nomes_vistos = set()

    def _tipo_arq_base(fn_b):
        low_b = fn_b.lower()
        if low_b.endswith((".xlsx", ".xlsm")):
            return "excel"
        if low_b.endswith(".csv"):
            return "csv"
        return "arquivo"

    if arq_ctrl_direto and not tem_raiz_enviado and os.path.isfile(arq_ctrl_direto):
        os.makedirs(dir_base, exist_ok=True)
        nome_dir_orig = os.path.basename(arq_ctrl_direto)
        dest_dir_b = os.path.join(dir_base, f"{data_ref_dt.strftime('%Y_%m_%d')} - {nome_dir_orig}")
        if not os.path.exists(dest_dir_b):
            shutil.copy2(arq_ctrl_direto, dest_dir_b)
        mapa_orig_por_dest[os.path.abspath(dest_dir_b)] = {
            "orig_nome": nome_dir_orig,
            "origem_uso": "Carga Direta",
        }
        orig_usados_nomes.add(nome_dir_orig.lower())

    for root, _, files in os.walk(dir_base):
        for fn in sorted(files):
            if fn.endswith(".tmp_seguro.xlsx") or fn.startswith("~$"):
                continue
            full = os.path.join(root, fn)
            meta_b = mapa_orig_por_dest.get(os.path.abspath(full), {})
            arquivos_base[f"base_{len(arquivos_base)}"] = {
                "label": fn,
                "nome": fn,
                "caminho": full,
                "tipo": _tipo_arq_base(fn),
                "orig_nome": meta_b.get("orig_nome", fn),
                "origem_uso": meta_b.get("origem_uso", "ETL"),
            }
            base_nomes_vistos.add(fn.lower())

    if not simular:
        for nome_up in sorted(dict.fromkeys(nomes_bases_upload or [])):
            if nome_up.lower() in orig_usados_nomes or nome_up.lower() in base_nomes_vistos:
                continue
            full_up = os.path.join(dir_orig, nome_up)
            if not os.path.isfile(full_up) or nome_up.startswith("~$"):
                continue
            arquivos_base[f"base_{len(arquivos_base)}"] = {
                "label": nome_up,
                "nome": nome_up,
                "caminho": full_up,
                "tipo": _tipo_arq_base(nome_up),
                "orig_nome": nome_up,
                "origem_uso": "Upload/Controle",
            }
            base_nomes_vistos.add(nome_up.lower())

    reg_json_path = os.path.join(run_dir, "registros_sqlite.json")
    with open(reg_json_path, "w", encoding="utf-8") as f:
        json.dump(registros, f, ensure_ascii=False)

    nomes_arc_usados = set()

    def _arc_unico(pasta_arc, nome_arc):
        cand = os.path.join(pasta_arc, nome_arc)
        if cand not in nomes_arc_usados:
            nomes_arc_usados.add(cand)
            return cand
        stem, ext_a = os.path.splitext(nome_arc)
        idx_u = 2
        while True:
            cand2 = os.path.join(pasta_arc, f"{stem}_{idx_u}{ext_a}")
            if cand2 not in nomes_arc_usados:
                nomes_arc_usados.add(cand2)
                return cand2
            idx_u += 1

    itens_zip = (
        [(info["caminho"], _arc_unico("01_ARQUIVOS_RAIZ", info["nome"])) for info in arquivos_raiz.values()]
        + [(info["caminho"], _arc_unico("02_RESUMO_E_ANALISE_POS_PROJ", info["nome"])) for info in midias_raiz.values()]
        + [(info["caminho"], _arc_unico("03_CONTROLE_ATIVIDADES_SEMANAL", info["nome"])) for info in arquivos_ctrl.values()]
        + [(info["caminho"], _arc_unico("04_ALERTAS", info["nome"])) for info in alertas.values()]
        + [(info["caminho"], _arc_unico("05_ARQUIVOS_BASE_EXTRACAO", info["nome"])) for info in arquivos_base.values()]
    )

    zip_nome = f"{data_ref_dt.strftime('%Y_%m_%d')}_PACOTE_COMPLETO_{cod_projeto}_{cfg['uf']}.zip"
    zip_path = os.path.join(run_dir, zip_nome)
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        tot_z = max(1, len(itens_zip))
        for i_z, (src_z, arc_z) in enumerate(itens_zip, 1):
            zf.write(src_z, arc_z)
            if tracker:
                pct_z = 20 + int(68 * i_z / tot_z)
                tracker.atualizar_passo("zip", pct_z, f"Adicionando ({i_z}/{tot_z}): {os.path.basename(src_z)}", etapa_txt=f"Empacotamento final (.zip) em {pct_z}%...")

    zip_bases_info = None
    if arquivos_base:
        zip_bases_nome = f"{data_ref_dt.strftime('%Y_%m_%d')}_ARQUIVOS_BASE_{cod_projeto}_{cfg['uf']}.zip"
        zip_bases_path = os.path.join(run_dir, zip_bases_nome)
        nomes_zb = set()
        with zipfile.ZipFile(zip_bases_path, "w", zipfile.ZIP_DEFLATED) as zfb:
            for info_b in arquivos_base.values():
                nm_arc = info_b["nome"]
                if nm_arc in nomes_zb:
                    st_b, ex_b = os.path.splitext(nm_arc)
                    k_b = 2
                    while f"{st_b}_{k_b}{ex_b}" in nomes_zb:
                        k_b += 1
                    nm_arc = f"{st_b}_{k_b}{ex_b}"
                nomes_zb.add(nm_arc)
                zfb.write(info_b["caminho"], nm_arc)
        zip_bases_info = {"nome": zip_bases_nome, "caminho": zip_bases_path}
        if tracker:
            tracker.atualizar_passo("zip", 96, f"Pacote de bases criado: {zip_bases_nome}", etapa_txt="Empacotamento final (.zip) em 96%...")

    if tracker:
        tracker.concluir_passo("zip", f"{len(itens_zip)} arquivo(s) compactado(s) em {zip_nome} ({len(arquivos_base)} base(s))")

    qtd_prod = sum(1 for r in registros if r["origem_tipo"] == "PRODUCAO")
    qtd_lev = sum(1 for r in registros if r["origem_tipo"] == "LEVANTAMENTO")

    manifest = {
        "ok": True,
        "run_id": run_id,
        "run_dir": run_dir,
        "gerado_em": datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
        "data_ref": data_ref_dt.strftime("%d/%m/%Y"),
        "periodo_ctrl": periodo_ctrl,
        "total_registros": len(registros),
        "qtd_prod": qtd_prod,
        "qtd_lev": qtd_lev,
        "linhas_por_dest": linhas_por_dest,
        "arquivos_raiz": arquivos_raiz,
        "midias_raiz": midias_raiz,
        "arquivos_ctrl": arquivos_ctrl,
        "alertas": alertas,
        "arquivos_base": arquivos_base,
        "zip_all": {"nome": zip_nome, "caminho": zip_path},
        "zip_bases": zip_bases_info,
        "registros_json": reg_json_path,
        "logs": logs[-250:],
        "passos_resumo": tracker.snapshot()["passos"] if tracker else [],
    }
    _salvar_manifest(cod_projeto, run_dir, manifest)
    return manifest


def processar_extracao_unificada(cod_projeto, arqs_raiz_map, arqs_base_list, arqs_extras_list,
                                 disciplinas_ativas, data_ref_dt, forcar_analise=True,
                                 rodar_controle=True, simular=False, tracker=None):
    run_id = datetime.now().strftime("%Y%m%d_%H%M%S_%f")[:18]
    run_dir = os.path.join(WORKSPACE_DIR, cod_projeto, run_id)
    dir_orig = os.path.join(run_dir, "origem")
    dir_env = os.path.join(run_dir, "enviados")
    dir_base = os.path.join(run_dir, "material_base")
    dir_ctrl = os.path.join(run_dir, "controle_atividades")
    for p in (dir_orig, dir_env, dir_base, dir_ctrl):
        os.makedirs(p, exist_ok=True)

    _copiar_logos_e_rh_locais(dir_orig)
    tem_raiz = False
    for disc, fs in (arqs_raiz_map or {}).items():
        nome_s = _sanear_nome_arquivo_upload(fs.filename)
        fs.save(os.path.join(dir_orig, nome_s))
        tem_raiz = True

    arq_ctrl_direto = None
    nomes_bases_upload = []
    for fs in (arqs_base_list or []):
        nome_s = _sanear_nome_arquivo_upload(fs.filename)
        dest = os.path.join(dir_orig, nome_s)
        fs.save(dest)
        nomes_bases_upload.append(nome_s)
        if "CONTROLE_ATIVIDADES" in nome_s.upper() and nome_s.lower().endswith(".xlsx"):
            arq_ctrl_direto = dest
    for fs in (arqs_extras_list or []):
        nome_s = _sanear_nome_arquivo_upload(fs.filename)
        dest = os.path.join(dir_orig, nome_s)
        fs.save(dest)
        if "CONTROLE_ATIVIDADES" in nome_s.upper() and nome_s.lower().endswith(".xlsx"):
            arq_ctrl_direto = dest

    return _executar_pipeline_em_pastas(
        cod_projeto, run_id, run_dir, dir_orig, dir_env, dir_base, dir_ctrl,
        disciplinas_ativas, data_ref_dt, forcar_analise, rodar_controle,
        simular, tem_raiz, arq_ctrl_direto, tracker=tracker,
        nomes_bases_upload=nomes_bases_upload,
    )


def _serializar_manifest_api(m):
    if not m:
        return {"ok": False}
    return {
        "ok": True,
        "run_id": m["run_id"],
        "gerado_em": m["gerado_em"],
        "data_ref": m["data_ref"],
        "periodo_ctrl": m["periodo_ctrl"],
        "total_registros": m["total_registros"],
        "qtd_prod": m["qtd_prod"],
        "qtd_lev": m["qtd_lev"],
        "arquivos_raiz": {k: {"label": v["label"], "nome": v["nome"], "disc": v.get("disc", "")} for k, v in m["arquivos_raiz"].items()},
        "midias_raiz": {k: {"label": v["label"], "nome": v["nome"], "tipo": v["tipo"]} for k, v in m["midias_raiz"].items()},
        "arquivos_ctrl": {k: {"label": v["label"], "nome": v["nome"], "tipo": v["tipo"]} for k, v in m["arquivos_ctrl"].items()},
        "alertas": {k: {"label": v["label"], "nome": v["nome"]} for k, v in m["alertas"].items()},
        "arquivos_base": {
            k: {
                "label": v["label"],
                "nome": v["nome"],
                "tipo": v.get("tipo", "excel"),
                "orig_nome": v.get("orig_nome", v["nome"]),
                "origem_uso": v.get("origem_uso", "ETL"),
            }
            for k, v in m.get("arquivos_base", {}).items()
        },
        "zip_bases_nome": (m.get("zip_bases") or {}).get("nome", ""),
        "zip_nome": m["zip_all"]["nome"],
        "logs": m.get("logs", []),
        "passos_resumo": m.get("passos_resumo", []),
    }


def _resolver_caminho_manifest(cod_projeto, grupo, chave):
    m = _carregar_manifest(cod_projeto)
    if not m:
        return None, None
    ws_abs = os.path.abspath(WORKSPACE_DIR) + os.sep
    if grupo == "zip":
        zb_all = m.get("zip_all") or {}
        c_all = os.path.abspath(zb_all.get("caminho", ""))
        if not zb_all.get("caminho") or not c_all.startswith(ws_abs):
            return None, None
        return c_all, zb_all["nome"]
    if grupo == "zip_bases":
        zb = m.get("zip_bases") or {}
        c_zb = os.path.abspath(zb.get("caminho", ""))
        if not zb.get("caminho") or not c_zb.startswith(ws_abs):
            return None, None
        return c_zb, zb["nome"]
    mapa = m.get(grupo, {})
    info = mapa.get(chave)
    if not info:
        return None, None
    caminho = os.path.abspath(info["caminho"])
    if not caminho.startswith(ws_abs):
        return None, None
    return caminho, info["nome"]


def _api_extrair_unificado(cod):
    if cod not in PROJETOS_CONFIG:
        return jsonify({"ok": False, "error": "Projeto inválido"}), 404
    simular = request.form.get("simular", "0") == "1"
    forcar_analise = request.form.get("forcar_analise", "1") == "1"
    rodar_controle = request.form.get("rodar_controle", "1") == "1"
    modo_sync = request.form.get("sync", "0") == "1"
    data_ref_s = request.form.get("data_ref", "").strip()
    try:
        data_ref_dt = datetime.strptime(data_ref_s, "%Y-%m-%d").date() if data_ref_s else date.today()
    except Exception:
        data_ref_dt = date.today()

    disciplinas_ativas = set()
    for d in DISCIPLINAS_PADRAO:
        if request.form.get(f"disc_{d}", "1") == "1":
            disciplinas_ativas.add(d)

    arqs_raiz = {}
    for d in DISCIPLINAS_PADRAO:
        f = request.files.get(f"raiz_{d}")
        if f and f.filename:
            arqs_raiz[d] = f
    arqs_base = [f for f in request.files.getlist("bases") if f and f.filename]
    arqs_extras = [f for f in request.files.getlist("extras") if f and f.filename]

    if modo_sync:
        try:
            manifest = processar_extracao_unificada(
                cod, arqs_raiz, arqs_base, arqs_extras,
                disciplinas_ativas=disciplinas_ativas,
                data_ref_dt=data_ref_dt,
                forcar_analise=forcar_analise,
                rodar_controle=rodar_controle,
                simular=simular,
            )
            return jsonify(_serializar_manifest_api(manifest))
        except Exception as exc:
            return jsonify({"ok": False, "error": f"{exc}\n{traceback.format_exc()}"}), 500

    # Salva uploads na thread da requisição antes de disparar o worker assíncrono
    try:
        run_id = datetime.now().strftime("%Y%m%d_%H%M%S_%f")[:18]
        run_dir = os.path.join(WORKSPACE_DIR, cod, run_id)
        dir_orig = os.path.join(run_dir, "origem")
        dir_env = os.path.join(run_dir, "enviados")
        dir_base = os.path.join(run_dir, "material_base")
        dir_ctrl = os.path.join(run_dir, "controle_atividades")
        for p in (dir_orig, dir_env, dir_base, dir_ctrl):
            os.makedirs(p, exist_ok=True)

        _copiar_logos_e_rh_locais(dir_orig)
        tem_raiz = False
        for _, fs in arqs_raiz.items():
            fs.save(os.path.join(dir_orig, _sanear_nome_arquivo_upload(fs.filename)))
            tem_raiz = True

        arq_ctrl_direto = None
        nomes_bases_upload = []
        for fs in arqs_base:
            nome_s = _sanear_nome_arquivo_upload(fs.filename)
            dest = os.path.join(dir_orig, nome_s)
            fs.save(dest)
            nomes_bases_upload.append(nome_s)
            if "CONTROLE_ATIVIDADES" in nome_s.upper() and nome_s.lower().endswith(".xlsx"):
                arq_ctrl_direto = dest
        for fs in arqs_extras:
            nome_s = _sanear_nome_arquivo_upload(fs.filename)
            dest = os.path.join(dir_orig, nome_s)
            fs.save(dest)
            if "CONTROLE_ATIVIDADES" in nome_s.upper() and nome_s.lower().endswith(".xlsx"):
                arq_ctrl_direto = dest

        modo_plano = "simulacao" if simular else ("direto" if (arq_ctrl_direto and not tem_raiz) else "oficial")
        job_id = f"{cod}_{uuid.uuid4().hex[:10]}"
        tracker = _ProgressTracker(job_id, cod, modo=modo_plano)
        tracker.definir_passos(_montar_plano_passos(cod, disciplinas_ativas, rodar_controle, modo=modo_plano))
        tracker.iniciar_passo("prep", "Uploads salvos na pasta temporária", pct=100)

        with PROGRESS_LOCK:
            PROGRESS_JOBS[job_id] = tracker
            PROGRESS_ACTIVE_BY_PROJ[cod] = job_id
        _limpar_jobs_antigos()

        def _worker():
            try:
                manifest = _executar_pipeline_em_pastas(
                    cod, run_id, run_dir, dir_orig, dir_env, dir_base, dir_ctrl,
                    disciplinas_ativas, data_ref_dt, forcar_analise, rodar_controle,
                    simular, tem_raiz, arq_ctrl_direto, tracker=tracker,
                    nomes_bases_upload=nomes_bases_upload,
                )
                tracker.concluir_job(_serializar_manifest_api(manifest))
            except Exception as exc_w:
                err_s = f"{exc_w}\n{traceback.format_exc()}"
                tracker.add_log(f"[ERRO FATAL] {exc_w}")
                tracker.falhar_job(err_s)

        th = threading.Thread(target=_worker, daemon=True)
        th.start()
        return jsonify({"ok": True, "async": True, "job_id": job_id, "progresso": tracker.snapshot()})
    except Exception as exc:
        return jsonify({"ok": False, "error": f"{exc}\n{traceback.format_exc()}"}), 500


def _limpar_material_temporario_projeto(cod_projeto):
    """
    Exclui todo o material temporário e gerado em WORKSPACE_DIR/<cod_projeto>
    (arquivos Excel raiz e base, cópias de upload, imagens JPEG, PDFs, TXT, ZIPs,
    JSONs e manifests), preservando integralmente o banco SQLite e os arquivos
    originais fora da pasta temporária.
    """
    if cod_projeto not in PROJETOS_CONFIG:
        raise ValueError(f"Projeto inválido para limpeza: {cod_projeto}")

    ws_root = os.path.abspath(WORKSPACE_DIR)
    alvo_proj = os.path.abspath(os.path.join(WORKSPACE_DIR, str(cod_projeto)))
    if not alvo_proj.startswith(ws_root + os.sep):
        raise ValueError("Caminho de limpeza fora de WORKSPACE_DIR bloqueado por segurança.")

    gc.collect()
    arquivos_excluidos = 0
    pastas_excluidas = 0
    bytes_liberados = 0
    pendentes = []

    if os.path.isdir(alvo_proj):
        for root, dirs, files in os.walk(alvo_proj, topdown=False):
            for fn in files:
                fp = os.path.join(root, fn)
                tam = 0
                try:
                    tam = os.path.getsize(fp)
                except OSError:
                    tam = 0
                removido = False
                for tent in range(3):
                    try:
                        try:
                            os.chmod(fp, stat.S_IWRITE | stat.S_IREAD)
                        except OSError:
                            pass
                        os.remove(fp)
                        removido = True
                        break
                    except OSError:
                        if tent < 2:
                            gc.collect()
                            time.sleep(0.2)
                if removido:
                    arquivos_excluidos += 1
                    bytes_liberados += tam
                else:
                    pendentes.append(os.path.relpath(fp, alvo_proj))
            for dn in dirs:
                dp = os.path.join(root, dn)
                for tent in range(3):
                    try:
                        try:
                            os.chmod(dp, stat.S_IWRITE | stat.S_IREAD | stat.S_IEXEC)
                        except OSError:
                            pass
                        os.rmdir(dp)
                        pastas_excluidas += 1
                        break
                    except OSError:
                        if tent < 2:
                            time.sleep(0.15)
        try:
            os.rmdir(alvo_proj)
            pastas_excluidas += 1
        except OSError:
            pass

    ULTIMAS_EXTRACOES.pop(cod_projeto, None)
    with PROGRESS_LOCK:
        remover_jids = [
            jid for jid, t in PROGRESS_JOBS.items()
            if t.cod_projeto == cod_projeto and t.status != "running"
        ]
        for jid in remover_jids:
            PROGRESS_JOBS.pop(jid, None)
        jid_at = PROGRESS_ACTIVE_BY_PROJ.get(cod_projeto)
        if jid_at and jid_at not in PROGRESS_JOBS:
            PROGRESS_ACTIVE_BY_PROJ.pop(cod_projeto, None)

    return {
        "arquivos_excluidos": arquivos_excluidos,
        "pastas_excluidas": pastas_excluidas,
        "bytes_liberados": bytes_liberados,
        "mb_liberados": round(bytes_liberados / (1024.0 * 1024.0), 2),
        "pendentes": pendentes,
    }


def _api_salvar_banco_unificado(cod):
    if cod not in PROJETOS_CONFIG:
        return jsonify({"ok": False, "error": "Projeto inválido."}), 404

    with PROGRESS_LOCK:
        jid_at = PROGRESS_ACTIVE_BY_PROJ.get(cod)
        tr_at = PROGRESS_JOBS.get(jid_at) if jid_at else None
        if tr_at and tr_at.status == "running":
            return jsonify({"ok": False, "error": "Aguarde o término da extração em andamento antes de gravar e limpar."}), 409

    m = _carregar_manifest(cod)
    if not m or not os.path.exists(m.get("registros_json", "")):
        return jsonify({"ok": False, "error": "Nenhuma extração pendente para salvar."}), 400
    with open(m["registros_json"], "r", encoding="utf-8") as f:
        registros = json.load(f)
    if not registros:
        return jsonify({"ok": False, "error": "Nenhum registro de atividade encontrado na última extração."}), 400

    qtd = salvar_lote_atividades(cod, registros, limpar_projeto=True)
    if qtd <= 0:
        return jsonify({"ok": False, "error": "Falha ao confirmar gravação no SQLite; arquivos preservados."}), 500

    conn = get_conn()
    cur = conn.cursor()
    cur.execute("SELECT COUNT(1) FROM atividades WHERE projeto = ?", (cod,))
    total_banco = int(cur.fetchone()[0])
    conn.close()
    if total_banco < qtd:
        return jsonify({"ok": False, "error": "Contagem no SQLite diverge dos registros enviados; arquivos preservados."}), 500

    limpeza = _limpar_material_temporario_projeto(cod)
    msg_limp = (
        f"[LIMPEZA PÓS-SQLITE] Projeto {cod}: {qtd} registro(s) mantidos no SQLite | "
        f"{limpeza['arquivos_excluidos']} arquivo(s) e {limpeza['pastas_excluidas']} pasta(s) "
        f"excluído(s) ({limpeza['mb_liberados']:.2f} MB liberados)."
    )
    print(msg_limp, flush=True)
    return jsonify({
        "ok": True,
        "salvos": qtd,
        "total_banco": total_banco,
        "limpeza_em": datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
        **limpeza,
    })


def _api_dl_generico(cod, grupo, chave, attachment=True):
    caminho, nome = _resolver_caminho_manifest(cod, grupo, chave)
    if not caminho or not os.path.exists(caminho):
        return "Arquivo não encontrado", 404
    return send_file(caminho, as_attachment=attachment, download_name=nome)


def _api_dl_zip_unificado(cod):
    return _api_dl_generico(cod, "zip", "zip")


app.view_functions["api_extrair"] = _api_extrair_unificado
app.view_functions["api_salvar_banco"] = _api_salvar_banco_unificado
app.view_functions["api_dl_zip"] = _api_dl_zip_unificado


@app.route("/api/projeto/<cod>/progresso/<job_id>")
def api_progresso_job(cod, job_id):
    with PROGRESS_LOCK:
        tracker = PROGRESS_JOBS.get(job_id)
    if not tracker or tracker.cod_projeto != cod:
        return jsonify({"ok": False, "error": "Job não encontrado"}), 404
    return jsonify(tracker.snapshot())


@app.route("/api/projeto/<cod>/progresso_ativo")
def api_progresso_ativo(cod):
    with PROGRESS_LOCK:
        jid = PROGRESS_ACTIVE_BY_PROJ.get(cod)
        tracker = PROGRESS_JOBS.get(jid) if jid else None
    if tracker and tracker.status == "running":
        return jsonify(tracker.snapshot())
    return jsonify({"ok": False, "status": "idle"})


@app.route("/api/projeto/<cod>/ultima_extracao")
def api_ultima_extracao(cod):
    return jsonify(_serializar_manifest_api(_carregar_manifest(cod)))


@app.route("/api/projeto/<cod>/download/arquivo/<grupo>/<chave>")
def api_dl_arquivo_uni(cod, grupo, chave):
    return _api_dl_generico(cod, grupo, chave, attachment=True)


@app.route("/api/projeto/<cod>/preview/arquivo/<grupo>/<chave>")
def api_preview_arquivo_uni(cod, grupo, chave):
    return _api_dl_generico(cod, grupo, chave, attachment=False)


_UI_PATCH_HTML = r"""
<style>
  .dl-section { margin-top: 14px; padding-top: 12px; border-top: 1px solid #BFDBFE; }
  .dl-sec-title { font-size: 0.84rem; font-weight: 800; color: #0E2841; margin-bottom: 6px; }
  .dl-item { display: inline-flex; align-items: center; gap: 4px; background: #fff; border: 1px solid #94A3B8; border-radius: 6px; padding: 3px 6px; }
  .chk-row { display: flex; gap: 14px; flex-wrap: wrap; align-items: center; margin: 10px 0 12px 0; font-size: 0.84rem; font-weight: 700; }
  .chk-row label { display: inline-flex; align-items: center; gap: 5px; cursor: pointer; }
  .log-box { background: #0F172A; color: #E2E8F0; padding: 10px 12px; border-radius: 6px; font-family: Consolas, monospace; font-size: 0.74rem; max-height: 220px; overflow-y: auto; white-space: pre-wrap; margin-top: 8px; }
  #img-lightbox { display: none; position: fixed; inset: 0; background: rgba(14,40,65,0.88); z-index: 9999; align-items: center; justify-content: center; flex-direction: column; padding: 20px; }
  #img-lightbox img { max-width: 96vw; max-height: 84vh; border-radius: 8px; background: #fff; box-shadow: 0 10px 40px rgba(0,0,0,0.5); }

  /* Painel de Progresso Passo a Passo em Tempo Real */
  .prog-panel { margin-top: 16px; background: #F8FAFC; border: 2px solid #1560BD; border-radius: 10px; padding: 16px 18px; box-shadow: 0 4px 14px rgba(14,40,65,0.08); }
  .prog-panel.err { border-color: #DC2626; background: #FEF2F2; }
  .prog-head { display: flex; align-items: center; justify-content: space-between; gap: 12px; flex-wrap: wrap; margin-bottom: 10px; }
  .prog-title { font-size: 0.96rem; font-weight: 800; color: #0E2841; display: flex; align-items: center; gap: 8px; }
  .prog-badges { display: flex; gap: 8px; align-items: center; }
  .prog-pct-badge { background: #0E2841; color: #fff; font-weight: 800; font-size: 0.88rem; padding: 4px 11px; border-radius: 14px; }
  .prog-time-badge { background: #E2E8F0; color: #0E2841; font-weight: 700; font-size: 0.78rem; padding: 4px 9px; border-radius: 12px; }
  .prog-bar-outer { width: 100%; height: 18px; background: #E2E8F0; border-radius: 10px; overflow: hidden; margin-bottom: 6px; border: 1px solid #CBD5E1; }
  .prog-bar-inner { height: 100%; width: 0%; background: linear-gradient(90deg, #1560BD 0%, #0284C7 50%, #2E7D32 100%); background-size: 200% 100%; border-radius: 10px; transition: width 0.25s ease; animation: progPulse 2s linear infinite; }
  .prog-bar-inner.done { animation: none; background: #2E7D32; }
  .prog-bar-inner.err { animation: none; background: #DC2626; }
  @keyframes progPulse { 0% { background-position: 0% 50%; } 100% { background-position: 100% 50%; } }
  .prog-sub { font-size: 0.80rem; color: #475569; margin-bottom: 12px; font-weight: 600; }
  .step-list { display: grid; grid-template-columns: repeat(auto-fill, minmax(330px, 1fr)); gap: 8px; margin-bottom: 10px; }
  .step-row { background: #fff; border: 1px solid #CBD5E1; border-radius: 7px; padding: 8px 10px; font-size: 0.79rem; }
  .step-row.running { border-color: #1560BD; background: #EFF6FF; box-shadow: 0 0 0 2px rgba(21,96,189,0.12); }
  .step-row.done { border-color: #86EFAC; background: #F0FDF4; }
  .step-row.skipped { opacity: 0.58; background: #F1F5F9; }
  .step-row.error { border-color: #FCA5A5; background: #FEE2E2; }
  .step-top { display: flex; justify-content: space-between; align-items: center; gap: 6px; font-weight: 700; color: #0E2841; margin-bottom: 4px; }
  .step-pct { font-weight: 800; font-size: 0.76rem; color: #1560BD; white-space: nowrap; }
  .step-row.done .step-pct { color: #166534; }
  .step-row.error .step-pct { color: #991B1B; }
  .step-mini-bg { width: 100%; height: 6px; background: #E2E8F0; border-radius: 4px; overflow: hidden; margin-bottom: 3px; }
  .step-mini-fill { height: 100%; border-radius: 4px; transition: width 0.2s ease; }
  .step-det { font-size: 0.71rem; color: #475569; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
  .spin-ico { display: inline-block; animation: spinRot 1s linear infinite; }
  @keyframes spinRot { 0% { transform: rotate(0deg); } 100% { transform: rotate(360deg); } }
</style>
<div id="img-lightbox" onclick="if(event.target.id==='img-lightbox') this.style.display='none';">
  <div style="color:#fff; font-weight:800; margin-bottom:10px; display:flex; gap:16px; align-items:center;">
    <span id="lb-title"></span>
    <a id="lb-dl" class="btn btn-primary btn-sm" download>⬇️ Salvar como...</a>
    <button class="btn btn-sm" onclick="document.getElementById('img-lightbox').style.display='none';">✖ Fechar</button>
  </div>
  <img id="lb-img" src="" alt="Pré-visualização">
</div>
<script>
state.progJobs = { "2041": null, "2042": null, "2043": null };
state.progTimers = { "2041": null, "2042": null, "2043": null };
state.limpezaAviso = { "2041": null, "2042": null, "2043": null };

function _escHtml(s) {
  return String(s == null ? "" : s).replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/"/g,"&quot;").replace(/'/g,"&#39;");
}

function _fmtElapsed(seg) {
  const s = Math.max(0, Math.floor(seg || 0));
  const m = Math.floor(s / 60);
  const r = s % 60;
  return `${String(m).padStart(2, "0")}:${String(r).padStart(2, "0")}`;
}

function abrirLightbox(btnEl) {
  const urlPrev = btnEl.getAttribute("data-prev");
  const urlDl = btnEl.getAttribute("data-dl");
  const titulo = btnEl.getAttribute("data-title");
  document.getElementById("lb-title").textContent = titulo;
  document.getElementById("lb-img").src = urlPrev;
  const aDl = document.getElementById("lb-dl");
  aDl.href = urlDl;
  aDl.download = titulo;
  document.getElementById("img-lightbox").style.display = "flex";
}

function _renderStepsGrid(passos) {
  if (!passos || !passos.length) return "";
  return `<div class="step-list">${passos.map(p => {
    const ico = p.status === "done" ? "✅" :
                (p.status === "running" ? `<span class="spin-ico">🔄</span>` :
                (p.status === "skipped" ? "⏭️" :
                (p.status === "error" ? "❌" : "⏳")));
    const pctTxt = p.status === "skipped" ? "Pulado" : `${p.pct}%`;
    const fillCor = p.status === "done" ? "#2E7D32" : (p.status === "error" ? "#DC2626" : (p.cor || "#1560BD"));
    return `<div class="step-row ${p.status}">
      <div class="step-top">
        <span>${ico} ${_escHtml(p.label)}</span>
        <span class="step-pct">${pctTxt}</span>
      </div>
      <div class="step-mini-bg"><div class="step-mini-fill" style="width:${p.status === "skipped" ? 0 : p.pct}%; background:${fillCor};"></div></div>
      <div class="step-det" title="${_escHtml(p.detalhe)}">${_escHtml(p.detalhe || (p.status === "pending" ? "Aguardando..." : ""))}</div>
    </div>`;
  }).join("")}</div>`;
}

function _atualizarPainelProgressoDOM(cod, snap) {
  const box = document.getElementById(`prog-box-${cod}`);
  if (!box) return;
  if (!snap || !snap.ok) {
    box.innerHTML = "";
    return;
  }
  const ehErr = snap.status === "error";
  const ehDone = snap.status === "done";
  const icoHead = ehDone ? "✅" : (ehErr ? "❌" : `<span class="spin-ico">⚙️</span>`);
  const logsHtml = _escHtml((snap.logs || []).join("\n"));
  box.innerHTML = `
    <div class="prog-panel ${ehErr ? "err" : ""}">
      <div class="prog-head">
        <div class="prog-title">${icoHead} ${_escHtml(snap.etapa_atual)}</div>
        <div class="prog-badges">
          <span class="prog-time-badge">⏱️ ${_fmtElapsed(snap.elapsed_s)}</span>
          <span class="prog-pct-badge">${Math.round(snap.pct_geral)}%</span>
        </div>
      </div>
      <div class="prog-bar-outer">
        <div class="prog-bar-inner ${ehDone ? "done" : (ehErr ? "err" : "")}" style="width:${Math.min(100, snap.pct_geral)}%;"></div>
      </div>
      <div class="prog-sub">${_escHtml(snap.detalhe_atual || (ehDone ? "Todos os arquivos estão prontos abaixo." : "Processando..."))}</div>
      ${_renderStepsGrid(snap.passos)}
      <div class="log-box" id="prog-log-${cod}" style="max-height:165px;">${logsHtml || "Aguardando saída dos motores..."}</div>
    </div>`;
  const logEl = document.getElementById(`prog-log-${cod}`);
  if (logEl) logEl.scrollTop = logEl.scrollHeight;
}

function _iniciarPollingProgresso(cod, jobId) {
  if (state.progTimers[cod]) {
    clearInterval(state.progTimers[cod]);
    state.progTimers[cod] = null;
  }
  const tick = async () => {
    try {
      const snap = await api(`/api/projeto/${cod}/progresso/${encodeURIComponent(jobId)}`);
      if (!snap || !snap.ok) return;
      state.progJobs[cod] = snap;
      _atualizarPainelProgressoDOM(cod, snap);
      if (snap.status === "done") {
        clearInterval(state.progTimers[cod]);
        state.progTimers[cod] = null;
        if (snap.manifest) state.extracaoInfo[cod] = snap.manifest;
        renderAll();
      } else if (snap.status === "error") {
        clearInterval(state.progTimers[cod]);
        state.progTimers[cod] = null;
        const b1 = document.getElementById(`btn-ext-of-${cod}`);
        const b2 = document.getElementById(`btn-ext-sim-${cod}`);
        if (b1) b1.disabled = false;
        if (b2) b2.disabled = false;
      }
    } catch (e) {}
  };
  tick();
  state.progTimers[cod] = setInterval(tick, 350);
}

async function carregarUltimasExtracoes() {
  for (const cod of ["2041", "2042", "2043"]) {
    try {
      const r = await api(`/api/projeto/${cod}/ultima_extracao`);
      if (r && r.ok) state.extracaoInfo[cod] = r;
    } catch (e) {}
    try {
      const pa = await api(`/api/projeto/${cod}/progresso_ativo`);
      if (pa && pa.ok && pa.status === "running") {
        state.progJobs[cod] = pa;
        _iniciarPollingProgresso(cod, pa.job_id);
      }
    } catch (e) {}
  }
}

const _origFazerLogin = fazerLogin;
fazerLogin = async function() {
  await _origFazerLogin();
  if (state.user) {
    await carregarUltimasExtracoes();
    renderAll();
  }
};

function _renderGrupoBotoes(cod, grupo, mapaObj, permitirPreview) {
  const entries = Object.entries(mapaObj || {});
  if (!entries.length) return `<span style="font-size:0.80rem; color:#64748B;">Nenhum arquivo gerado neste grupo.</span>`;
  return entries.map(([k, info]) => {
    const urlDl = `/api/projeto/${cod}/download/arquivo/${grupo}/${encodeURIComponent(k)}`;
    const urlPrev = `/api/projeto/${cod}/preview/arquivo/${grupo}/${encodeURIComponent(k)}`;
    const ehImg = info.tipo === "imagem";
    const icon = info.tipo === "pdf" ? "📄" : (ehImg ? "🖼️" : ((info.tipo === "excel" || info.tipo === "csv") ? "📊" : "⬇️"));
    const nmEsc = _escHtml(info.nome);
    const lbEsc = _escHtml(info.label);
    const tipParts = [];
    if (info.origem_uso) tipParts.push("Origem: " + info.origem_uso);
    if (info.orig_nome && info.orig_nome !== info.nome) tipParts.push("Upload original: " + info.orig_nome);
    const tipAttr = tipParts.length ? ` title="${_escHtml(tipParts.join(' | '))}"` : "";
    return `<div class="dl-item">
      <a class="btn btn-sm" style="border:none; padding:4px 8px;" href="${urlDl}" download="${nmEsc}"${tipAttr}>${icon} ${lbEsc}</a>
      ${(permitirPreview && ehImg) ? `<button class="btn btn-sm" style="padding:3px 7px;" title="Visualizar imagem" data-prev="${urlPrev}" data-dl="${urlDl}" data-title="${nmEsc}" onclick="abrirLightbox(this)">👁️</button>` : ""}
    </div>`;
  }).join("");
}

buildUploadHTML = function(cod, ehBloqueio) {
  const nomesProj = { "2041": "2041 - PARÁ", "2042": "2042 - AMAPÁ", "2043": "2043 - GOIÁS" };
  const ext = state.extracaoInfo[cod];
  const pj = state.progJobs[cod];
  const rodando = !!(pj && pj.status === "running");
  const temSMC = cod === "2041";
  const hojeIso = new Date().toISOString().slice(0, 10);

  let progInicialHtml = "";
  if (pj && (pj.status === "running" || pj.status === "error")) {
    const ehErr = pj.status === "error";
    const logsHtml = _escHtml((pj.logs || []).join("\n"));
    progInicialHtml = `
      <div class="prog-panel ${ehErr ? "err" : ""}">
        <div class="prog-head">
          <div class="prog-title">${ehErr ? "❌" : `<span class="spin-ico">⚙️</span>`} ${_escHtml(pj.etapa_atual)}</div>
          <div class="prog-badges">
            <span class="prog-time-badge">⏱️ ${_fmtElapsed(pj.elapsed_s)}</span>
            <span class="prog-pct-badge">${Math.round(pj.pct_geral)}%</span>
          </div>
        </div>
        <div class="prog-bar-outer"><div class="prog-bar-inner ${ehErr ? "err" : ""}" style="width:${Math.min(100, pj.pct_geral)}%;"></div></div>
        <div class="prog-sub">${_escHtml(pj.detalhe_atual || "Processando...")}</div>
        ${_renderStepsGrid(pj.passos)}
        <div class="log-box" id="prog-log-${cod}" style="max-height:165px;">${logsHtml}</div>
      </div>`;
  }

  let boxRes = "";
  const avLimp = state.limpezaAviso[cod];
  if (!ext && !rodando && avLimp && avLimp.ok) {
    const txtPend = (avLimp.pendentes && avLimp.pendentes.length)
      ? `<div style="color:#92400E; margin-top:4px; font-weight:700;">⚠️ ${avLimp.pendentes.length} arquivo(s) não puderam ser removidos por estarem em uso: ${_escHtml(avLimp.pendentes.join(', '))}</div>`
      : "";
    boxRes = `
      <div style="margin-top:14px; background:#F0FDF4; border:2px solid #2E7D32; border-radius:8px; padding:14px 18px; font-size:0.85rem; color:#14532D;">
        <strong>✅ Banco SQLite atualizado e material temporário excluído (${_escHtml(avLimp.limpeza_em || '')})</strong>
        <div style="margin-top:4px;">
          Registros mantidos no SQLite: <strong>${fmtInt(avLimp.salvos)}</strong> &nbsp;•&nbsp;
          Excluídos do disco: <strong>${fmtInt(avLimp.arquivos_excluidos)} arquivo(s)</strong> e <strong>${fmtInt(avLimp.pastas_excluidas)} pasta(s)</strong>
          (<strong>${fmtDec(avLimp.mb_liberados, 2)} MB</strong> liberados).
        </div>
        ${txtPend}
      </div>`;
  }
  if (ext && ext.ok && !rodando) {
    const logsHtml = _escHtml((ext.logs || []).join("\n"));
    const etapasHtml = (ext.passos_resumo && ext.passos_resumo.length) ? _renderStepsGrid(ext.passos_resumo) : "";
    boxRes = `
      <div class="save-box">
        <h4>✅ Extração Concluída (${_escHtml(ext.gerado_em)}) — Ref.: ${_escHtml(ext.data_ref)} | Semana Qui-Qua: ${_escHtml(ext.periodo_ctrl)}</h4>
        <p style="font-size:0.85rem; margin-bottom:10px;">
          Registros prontos para SQLite: <strong>${fmtInt(ext.total_registros)}</strong>
          (<strong>${fmtInt(ext.qtd_prod)}</strong> Produção • <strong>${fmtInt(ext.qtd_lev)}</strong> Levantamento).
          O local de salvamento é escolhido por você no diálogo <em>"Salvar como..."</em> do navegador.
        </p>

        <div style="display:flex; gap:10px; flex-wrap:wrap; align-items:center; margin-bottom:8px;">
          <button id="btn-save-sqlite-${cod}" class="btn btn-green" onclick="gravarBancoSQLite('${cod}')" ${ext.total_registros > 0 ? "" : "disabled"}>💾 Enviar e Gravar Dados no Banco Interno (SQLite)</button>
          <a class="btn btn-navy btn-sm" href="/api/projeto/${cod}/download/zip" download="${_escHtml(ext.zip_nome)}">📦 Baixar Pacote Completo (.zip)</a>
        </div>
        <div style="background:#FFFBEB; border:1px solid #F59E0B; color:#92400E; border-radius:6px; padding:7px 10px; font-size:0.79rem; font-weight:700; margin-bottom:6px;">
          ⚠️ Salve localmente todos os arquivos que deseja manter antes de gravar no banco. Ao clicar em <em>"Enviar e Gravar Dados no Banco Interno (SQLite)"</em>, todos os arquivos temporários desta extração (Excel, bases, imagens, PDFs, alertas e .zip) serão excluídos automaticamente, mantendo apenas os registros no SQLite.
        </div>

        <div class="dl-section">
          <div class="dl-sec-title">1. Arquivos Raiz Atualizados — Prompts 2041/2042/2043 (.xlsx com abas, colunas e relatórios internos):</div>
          <div class="dl-grid">${_renderGrupoBotoes(cod, "arquivos_raiz", ext.arquivos_raiz, false)}</div>
        </div>

        <div class="dl-section">
          <div class="dl-sec-title">2. Imagens de Controle e PDFs dos Arquivos Raiz (Folha Resumo 3 Dias + Análise POS-PROJ.):</div>
          <div class="dl-grid">${_renderGrupoBotoes(cod, "midias_raiz", ext.midias_raiz, true)}</div>
        </div>

        <div class="dl-section">
          <div class="dl-sec-title">3. Relatórios Cronológicos — Controle de Atividades (${_escHtml(ext.periodo_ctrl)}):</div>
          <div class="dl-grid">${_renderGrupoBotoes(cod, "arquivos_ctrl", ext.arquivos_ctrl, true)}</div>
        </div>

        ${Object.keys(ext.alertas || {}).length ? `
        <div class="dl-section">
          <div class="dl-sec-title">4. Alertas de Novos Colaboradores Detectados:</div>
          <div class="dl-grid">${_renderGrupoBotoes(cod, "alertas", ext.alertas, false)}</div>
        </div>` : ""}

        <div class="dl-section">
          <div class="dl-sec-title" style="display:flex; align-items:center; justify-content:space-between; flex-wrap:wrap; gap:8px;">
            <span>5. Arquivos Base Utilizados para Extração (.xlsx / .xlsm / .csv):</span>
            ${ext.zip_bases_nome ? `<a class="btn btn-sm" style="background:#E6F0FA; border-color:#1560BD; color:#0E2841;" href="/api/projeto/${cod}/download/arquivo/zip_bases/bases" download="${_escHtml(ext.zip_bases_nome)}">📦 Baixar Apenas Bases (.zip)</a>` : ""}
          </div>
          <div class="dl-grid">
            ${Object.keys(ext.arquivos_base || {}).length
              ? _renderGrupoBotoes(cod, "arquivos_base", ext.arquivos_base, false)
              : `<span style="font-size:0.80rem; color:#64748B;">Nenhum arquivo base enviado nesta execução (ex.: modo simulação).</span>`}
          </div>
        </div>

        <details style="margin-top:12px;">
          <summary style="cursor:pointer; font-size:0.82rem; font-weight:800; color:#0E2841;">🧾 Ver Passo a Passo Executado e Log Detalhado</summary>
          <div style="margin-top:8px;">${etapasHtml}</div>
          <div class="log-box">${logsHtml}</div>
        </details>
      </div>`;
  }

  return `
    ${ehBloqueio ? `
      <div class="upload-gate">
        <h4>📂 Upload de Arquivos Raiz e Base — Projeto ${nomesProj[cod]}</h4>
        <p>Envie os arquivos raiz e bases para executar as regras reais (${cod} + controle_atividades). Nenhuma informação é exibida até gravar no SQLite.</p>
      </div>` : `
      <div class="sec-title">⚙️ Upload, Extração Unificada (${cod} + Controle de Atividades) e Banco SQLite</div>
      <div class="sec-sub">Todos os arquivos são processados em pasta temporária; você escolhe onde salvar no "Salvar como..." do navegador.</div>`}

    <div class="sec-title" style="font-size:0.90rem; margin-top:6px;">1. Quais processos executar e Data de Referência Cronológica:</div>
    <div class="chk-row">
      <label><input id="ck-p-${cod}" type="checkbox" checked> Projetos</label>
      <label><input id="ck-f-${cod}" type="checkbox" checked> Fiscalização</label>
      <label><input id="ck-a-${cod}" type="checkbox" checked> Ambiental</label>
      ${temSMC ? `<label><input id="ck-s-${cod}" type="checkbox" checked> SMC</label>` : ""}
      <label style="margin-left:10px;"><input id="ck-ctrl-${cod}" type="checkbox" checked> Gerar Controle de Atividades (Qui-Qua)</label>
      <label><input id="ck-an-${cod}" type="checkbox" checked> Exportar Análise POS-PROJ. (PDF/JPEG)</label>
      <label style="margin-left:auto;">Data Ref.: <input id="dt-ref-${cod}" type="date" class="form-control" style="width:155px; padding:4px 8px;" value="${hojeIso}"></label>
    </div>

    <div class="sec-title" style="font-size:0.90rem;">2. Arquivos Raiz por Disciplina (.xlsx) — recebem os dados nas folhas/colunas oficiais:</div>
    <div class="upload-grid">
      <div class="upload-box"><label>📘 Raiz — Projetos (.xlsx)</label><input id="u-raiz-proj-${cod}" type="file" accept=".xlsx,.xlsm" class="form-control"></div>
      <div class="upload-box"><label>📙 Raiz — Fiscalização (.xlsx)</label><input id="u-raiz-fisc-${cod}" type="file" accept=".xlsx,.xlsm" class="form-control"></div>
      <div class="upload-box"><label>📗 Raiz — Ambiental (.xlsx)</label><input id="u-raiz-amb-${cod}" type="file" accept=".xlsx,.xlsm" class="form-control"></div>
      ${temSMC ? `<div class="upload-box"><label>📕 Raiz — SMC (.xlsx)</label><input id="u-raiz-smc-${cod}" type="file" accept=".xlsx,.xlsm" class="form-control"></div>` : ""}
    </div>

    <div class="sec-title" style="font-size:0.90rem;">3. Arquivos Base de Extração (ou CONTROLE_ATIVIDADES_*.xlsx direto):</div>
    <div class="upload-box" style="margin-bottom:10px;">
      <input id="u-bases-${cod}" type="file" multiple accept=".xlsx,.xlsm,.csv" class="form-control">
    </div>

    <div class="sec-title" style="font-size:0.90rem;">4. Opcionais (data.xlsx / PAINEL DE DADOS DOS COLABORADORES / Logo_afaplan_1 e 2):</div>
    <div class="upload-box" style="margin-bottom:14px;">
      <input id="u-extras-${cod}" type="file" multiple accept=".xlsx,.xlsm,.png,.jpg,.jpeg" class="form-control">
    </div>

    <div style="display:flex; gap:12px; flex-wrap:wrap;">
      <button id="btn-ext-of-${cod}" class="btn btn-primary" ${rodando ? "disabled" : ""} onclick="executarExtracao('${cod}', false)">🚀 Processar Extração Oficial (${cod} + Controle)</button>
      <button id="btn-ext-sim-${cod}" class="btn" ${rodando ? "disabled" : ""} onclick="executarExtracao('${cod}', true)">🧪 Simular Extração de Teste (${cod})</button>
    </div>
    <div id="msg-ext-${cod}" style="margin-top:8px; font-size:0.84rem; font-weight:700; color:#1560BD;"></div>
    <div id="prog-box-${cod}">${progInicialHtml}</div>
    ${boxRes}
  `;
};

executarExtracao = async function(cod, simular) {
  const b1 = document.getElementById(`btn-ext-of-${cod}`);
  const b2 = document.getElementById(`btn-ext-sim-${cod}`);
  const msg = document.getElementById(`msg-ext-${cod}`);
  if (b1) b1.disabled = true;
  if (b2) b2.disabled = true;
  state.limpezaAviso[cod] = null;
  msg.textContent = "📤 Enviando arquivos para a pasta isolada e iniciando acompanhamento passo a passo...";

  const fd = new FormData();
  fd.append("simular", simular ? "1" : "0");
  fd.append("data_ref", (document.getElementById(`dt-ref-${cod}`) || {}).value || "");
  fd.append("forcar_analise", (document.getElementById(`ck-an-${cod}`) || {}).checked ? "1" : "0");
  fd.append("rodar_controle", (document.getElementById(`ck-ctrl-${cod}`) || {}).checked ? "1" : "0");
  fd.append("disc_Projetos", (document.getElementById(`ck-p-${cod}`) || {}).checked ? "1" : "0");
  fd.append("disc_Fiscalização", (document.getElementById(`ck-f-${cod}`) || {}).checked ? "1" : "0");
  fd.append("disc_Ambiental", (document.getElementById(`ck-a-${cod}`) || {}).checked ? "1" : "0");
  const ckS = document.getElementById(`ck-s-${cod}`);
  fd.append("disc_SMC", (ckS && ckS.checked) ? "1" : "0");

  for (const [disc, idEl] of [["Projetos", `u-raiz-proj-${cod}`], ["Fiscalização", `u-raiz-fisc-${cod}`], ["Ambiental", `u-raiz-amb-${cod}`], ["SMC", `u-raiz-smc-${cod}`]]) {
    const el = document.getElementById(idEl);
    if (el && el.files && el.files[0]) fd.append(`raiz_${disc}`, el.files[0]);
  }
  const elB = document.getElementById(`u-bases-${cod}`);
  if (elB && elB.files) { for (const f of elB.files) fd.append("bases", f); }
  const elE = document.getElementById(`u-extras-${cod}`);
  if (elE && elE.files) { for (const f of elE.files) fd.append("extras", f); }

  try {
    const res = await api(`/api/projeto/${cod}/extrair`, { method: "POST", body: fd });
    if (res.ok && res.async && res.job_id) {
      msg.textContent = "";
      state.progJobs[cod] = res.progresso;
      _atualizarPainelProgressoDOM(cod, res.progresso);
      _iniciarPollingProgresso(cod, res.job_id);
    } else if (res.ok) {
      state.extracaoInfo[cod] = res;
      renderAll();
    } else {
      msg.textContent = "❌ Erro: " + (res.error || "Falha na extração");
      if (b1) b1.disabled = false;
      if (b2) b2.disabled = false;
    }
  } catch (err) {
    msg.textContent = "❌ Erro de comunicação: " + err;
    if (b1) b1.disabled = false;
    if (b2) b2.disabled = false;
  }
};

gravarBancoSQLite = async function(cod) {
  const okConf = confirm(
    "Você já salvou localmente os arquivos raiz, imagens, PDFs, alertas e arquivos base que deseja manter?\n\n" +
    "Ao confirmar, os dados serão gravados no banco interno (SQLite) e TODO o material temporário " +
    "criado/enviado nesta execução (arquivos Excel, bases, imagens JPEG, PDFs, alertas e .zip) " +
    "será EXCLUÍDO do servidor, deixando apenas as informações registradas no SQLite."
  );
  if (!okConf) return;

  const btn = document.getElementById(`btn-save-sqlite-${cod}`);
  const txtOrig = btn ? btn.textContent : "";
  if (btn) {
    btn.disabled = true;
    btn.textContent = "⏳ Gravando no SQLite e excluindo arquivos temporários...";
  }
  try {
    const res = await api(`/api/projeto/${cod}/salvar_banco`, { method: "POST" });
    if (res.ok) {
      if (state.progTimers && state.progTimers[cod]) {
        clearInterval(state.progTimers[cod]);
        state.progTimers[cod] = null;
      }
      state.extracaoInfo[cod] = null;
      state.progJobs[cod] = null;
      state.limpezaAviso[cod] = res;
      await atualizarStatus();
      const avisoPend = (res.pendentes && res.pendentes.length)
        ? `\n⚠️ ${res.pendentes.length} arquivo(s) em uso não puderam ser excluídos:\n` + res.pendentes.join("\n")
        : "";
      alert(
        `✅ ${fmtInt(res.salvos)} registro(s) gravado(s) com sucesso no SQLite (${cod})!\n` +
        `🗑️ Material temporário excluído: ${fmtInt(res.arquivos_excluidos)} arquivo(s) e ${fmtInt(res.pastas_excluidas)} pasta(s) (${fmtDec(res.mb_liberados, 2)} MB liberados).\n` +
        `Apenas os dados do banco SQLite foram mantidos.` + avisoPend
      );
      state.submenu[cod] = "SEMANAL";
      renderAll();
    } else {
      if (btn) { btn.disabled = false; btn.textContent = txtOrig; }
      alert("Erro ao gravar no banco: " + (res.error || "Falha inesperada"));
    }
  } catch (err) {
    if (btn) { btn.disabled = false; btn.textContent = txtOrig; }
    alert("Erro de comunicação ao gravar no banco: " + err);
  }
};
</script>
"""


# ==============================================================================
# EXTENSÃO V4: EVOLUÇÃO EM 2 SEMANAS (PROJETOS + LEVANTAMENTO) NO APROVEITAMENTO INDIVIDUAL
# ==============================================================================

def _fmt_km_br(val):
    v = round(float(val or 0.0), 2)
    if v == 0:
        return "0"
    if abs(v - round(v)) < 1e-6:
        return str(int(round(v)))
    return f"{v:.2f}".rstrip("0").rstrip(".").replace(".", ",")


def _calc_delta_evol(v1, v2, decimais=0):
    a = round(float(v1 or 0.0), decimais) if decimais > 0 else int(round(float(v1 or 0.0)))
    b = round(float(v2 or 0.0), decimais) if decimais > 0 else int(round(float(v2 or 0.0)))
    diff = round(b - a, decimais) if decimais > 0 else int(b - a)
    if a == 0 and b == 0:
        return {"s1": a, "s2": b, "diff": diff, "pct": 0.0, "pct_txt": "0%", "tend": "igual"}
    if a == 0 and b > 0:
        return {"s1": a, "s2": b, "diff": diff, "pct": None, "pct_txt": "Novo", "tend": "up"}
    pct = round(((b - a) / a) * 100.0, 1)
    sinal = "+" if pct > 0 else ""
    pct_txt = f"{sinal}{str(pct).replace('.', ',')}%"
    tend = "up" if diff > 0 else ("down" if diff < 0 else "igual")
    return {"s1": a, "s2": b, "diff": diff, "pct": pct, "pct_txt": pct_txt, "tend": tend}


def _montar_linha_semana_colaborador(df_c, qui_ini, uf, modo_orig="CONSOLIDADO"):
    dias_lbl = ["Qui", "Sex", "Sáb", "Dom", "Seg", "Ter", "Qua"]
    datas_sem = [qui_ini + timedelta(days=i) for i in range(7)]
    qua_fim = qui_ini + timedelta(days=6)

    if df_c is None or df_c.empty:
        sub_sem = pd.DataFrame()
    else:
        sub_sem = df_c[(df_c["data_dt"].dt.date >= qui_ini) & (df_c["data_dt"].dt.date <= qua_fim)].copy()
        if modo_orig == "PRODUCAO":
            sub_sem = sub_sem[sub_sem["origem_tipo"] == "PRODUCAO"].copy()
        elif modo_orig == "LEVANTAMENTO":
            sub_sem = sub_sem[sub_sem["origem_tipo"] == "LEVANTAMENTO"].copy()

    dias_header = []
    celulas = []
    feriados_sem = []
    dias_atv = 0
    dias_prod = 0
    dias_lev = 0
    dias_sem_acao = 0
    fez_prod = False
    fez_lev = False
    s_proj = 0
    s_proj_prod = 0
    s_proj_lev = 0
    s_post = 0
    s_ucs = 0
    s_km_amb = 0.0
    s_km_fisc = 0.0

    for i, d in enumerate(datas_sem):
        d_iso = d.strftime("%Y-%m-%d")
        d_curta = d.strftime("%d/%m")
        fer = nome_feriado(d, uf)
        eh_fds = d.weekday() >= 5
        dias_header.append({
            "dia": dias_lbl[i],
            "data_curta": d_curta,
            "data_iso": d_iso,
            "feriado": fer,
            "eh_fds": eh_fds,
        })
        if fer:
            feriados_sem.append({"data": d_curta, "nome": fer})
            celulas.append({
                "tipo": "FERIADO",
                "dia": dias_lbl[i],
                "data_curta": d_curta,
                "data_iso": d_iso,
                "feriado": fer,
                "tarefas": [],
            })
            continue

        sub_d = sub_sem[sub_sem["data"] == d_iso] if not sub_sem.empty else pd.DataFrame()
        if sub_d.empty:
            if not eh_fds:
                dias_sem_acao += 1
            celulas.append({
                "tipo": "SEM_ACAO" if not eh_fds else "FDS",
                "dia": dias_lbl[i],
                "data_curta": d_curta,
                "data_iso": d_iso,
                "feriado": None,
                "tarefas": [],
            })
            continue

        dias_atv += 1
        teve_p_dia = False
        teve_l_dia = False
        tarefas = []
        # Ordena Produção antes de Levantamento e depois por item/disciplina
        sub_d_ord = sub_d.copy()
        sub_d_ord["_ord_orig"] = sub_d_ord["origem_tipo"].apply(lambda x: 0 if x != "LEVANTAMENTO" else 1)
        for (_, orig_t, item_c, disc_c), sg in sub_d_ord.groupby(["_ord_orig", "origem_tipo", "item_contrato", "disciplina"], sort=True):
            qp = int(sg["qtd_projetos"].sum())
            qpo = int(round(float(sg["qtd_postes"].sum())))
            quc = int(round(float(sg["qtd_ucs"].sum())))
            qka = round(float(sg["qtd_km_amb"].sum()), 2)
            qkf = round(float(sg["qtd_km_fisc"].sum()), 2)
            s_proj += qp
            s_post += qpo
            s_ucs += quc
            s_km_amb += qka
            s_km_fisc += qkf

            eh_l = (orig_t == "LEVANTAMENTO")
            if eh_l:
                fez_lev = True
                teve_l_dia = True
                s_proj_lev += qp
            else:
                fez_prod = True
                teve_p_dia = True
                s_proj_prod += qp

            partes = [f"{qp} proj."]
            if disc_c == "Ambiental" and qka > 0:
                partes.append(f"{_fmt_km_br(qka)} km")
            elif disc_c == "SMC" and (quc > 0 or qpo > 0):
                partes.append(f"{quc if quc > 0 else qpo} UCs")
            elif qpo > 0:
                partes.append(f"{qpo} post.")
            elif qkf > 0:
                partes.append(f"{_fmt_km_br(qkf)} km")

            tarefas.append({
                "origem": "Levantamento" if eh_l else "Projetos",
                "badge": f"Lev. • {disc_c}" if eh_l else f"Proj. • {item_c}",
                "disciplina": disc_c,
                "eh_lev": eh_l,
                "metrica": " • ".join(partes),
            })

        if teve_p_dia:
            dias_prod += 1
        if teve_l_dia:
            dias_lev += 1

        celulas.append({
            "tipo": "ATIVO",
            "dia": dias_lbl[i],
            "data_curta": d_curta,
            "data_iso": d_iso,
            "feriado": None,
            "tarefas": tarefas,
        })

    s_km = round(s_km_amb + s_km_fisc, 2)
    origs = []
    if fez_prod:
        origs.append("Projetos")
    if fez_lev:
        origs.append("Levantamento")

    resumo_met = f"{s_proj} proj."
    if s_post > 0:
        resumo_met += f" • {s_post} post."
    if s_ucs > 0:
        resumo_met += f" • {s_ucs} UCs"
    if s_km > 0:
        resumo_met += f" • {s_km:.1f} km".replace(".", ",")

    return {
        "qui": qui_ini.strftime("%Y-%m-%d"),
        "qua": qua_fim.strftime("%Y-%m-%d"),
        "label": f"{qui_ini.strftime('%d/%m/%Y')} a {qua_fim.strftime('%d/%m/%Y')}",
        "label_curto": f"{qui_ini.strftime('%d/%m')} a {qua_fim.strftime('%d/%m')}",
        "dias_header": dias_header,
        "feriados": feriados_sem,
        "celulas": celulas,
        "dias_ativos": dias_atv,
        "dias_prod": dias_prod,
        "dias_lev": dias_lev,
        "dias_sem_acao": dias_sem_acao,
        "origens": " + ".join(origs) if origs else "Sem Ação",
        "resumo_metrica": resumo_met if dias_atv > 0 else "",
        "totais": {
            "projetos": s_proj,
            "projetos_prod": s_proj_prod,
            "projetos_lev": s_proj_lev,
            "postes": s_post,
            "ucs": s_ucs,
            "km": s_km,
            "km_amb": round(s_km_amb, 2),
            "km_fisc": round(s_km_fisc, 2),
        },
    }


def montar_aproveitamento_individual_v4(cod_projeto: str, colaborador: str = None, tipo_filtro: str = "7d",
                                        semana_qui: str = None, dia_especifico: str = None,
                                        sem_evol: str = None, modo_evol: str = "CONSOLIDADO"):
    cfg = PROJETOS_CONFIG[cod_projeto]
    df_all = carregar_df_projeto(cod_projeto)
    colabs = listar_colaboradores_projeto(cod_projeto)
    if not colabs and not df_all.empty:
        colabs = [
            {"nome": n, "telefone": "Não informado", "funcao": "Não informada", "disciplina": "Projetos"}
            for n in sorted(df_all["colaborador"].unique())
        ]
    if not colabs:
        return {"loaded": False, "projeto": cfg}

    if not colaborador or not any(c["nome"] == colaborador for c in colabs):
        colaborador = colabs[0]["nome"]

    if modo_evol not in ("CONSOLIDADO", "PRODUCAO", "LEVANTAMENTO"):
        modo_evol = "CONSOLIDADO"

    ficha = next((c for c in colabs if c["nome"] == colaborador), colabs[0])
    df_c = df_all[df_all["colaborador"] == colaborador].copy() if not df_all.empty else pd.DataFrame()

    semanas = []
    if not df_all.empty:
        datas_u = df_all["data_dt"].dropna().dt.date.unique()
        semanas = [
            {
                "qui": s[0].strftime("%Y-%m-%d"),
                "qua": s[1].strftime("%Y-%m-%d"),
                "label": f"{s[0].strftime('%d/%m/%Y')} a {s[1].strftime('%d/%m/%Y')}",
            }
            for s in sorted({obter_semana_qui_qua(d) for d in datas_u}, reverse=True)
        ]

    # Define as 2 semanas consecutivas (Quinta a Quarta): Semana 1 (Anterior) e Semana 2 (Atual/Referência)
    if sem_evol:
        try:
            qui_s2 = obter_semana_qui_qua(datetime.strptime(sem_evol, "%Y-%m-%d").date())[0]
        except Exception:
            qui_s2 = datetime.strptime(semanas[0]["qui"], "%Y-%m-%d").date() if semanas else obter_semana_qui_qua(date.today())[0]
    elif semanas:
        qui_s2 = datetime.strptime(semanas[0]["qui"], "%Y-%m-%d").date()
    else:
        qui_s2 = obter_semana_qui_qua(date.today())[0]
    qui_s1 = qui_s2 - timedelta(days=7)
    qua_s2 = qui_s2 + timedelta(days=6)

    sem1 = _montar_linha_semana_colaborador(df_c, qui_s1, cfg["uf"], modo_orig=modo_evol)
    sem2 = _montar_linha_semana_colaborador(df_c, qui_s2, cfg["uf"], modo_orig=modo_evol)

    t1, t2 = sem1["totais"], sem2["totais"]
    d_dias = _calc_delta_evol(sem1["dias_ativos"], sem2["dias_ativos"], decimais=0)
    d_proj = _calc_delta_evol(t1["projetos"], t2["projetos"], decimais=0)
    d_proj_prod = _calc_delta_evol(t1["projetos_prod"], t2["projetos_prod"], decimais=0)
    d_proj_lev = _calc_delta_evol(t1["projetos_lev"], t2["projetos_lev"], decimais=0)
    d_post = _calc_delta_evol(t1["postes"], t2["postes"], decimais=0)
    d_ucs = _calc_delta_evol(t1["ucs"], t2["ucs"], decimais=0)
    d_km = _calc_delta_evol(t1["km"], t2["km"], decimais=2)

    if sem1["dias_ativos"] == 0 and sem2["dias_ativos"] == 0:
        status_geral = {"texto": "Sem atividade nas 2 semanas", "classe": "igual"}
    elif sem1["dias_ativos"] == 0 and sem2["dias_ativos"] > 0:
        status_geral = {"texto": "Retomou atividade", "classe": "up"}
    elif t2["projetos"] > t1["projetos"] or (t2["projetos"] == t1["projetos"] and sem2["dias_ativos"] > sem1["dias_ativos"]):
        status_geral = {"texto": "Evolução positiva", "classe": "up"}
    elif t2["projetos"] < t1["projetos"] or (t2["projetos"] == t1["projetos"] and sem2["dias_ativos"] < sem1["dias_ativos"]):
        status_geral = {"texto": "Queda na produção", "classe": "down"}
    else:
        status_geral = {"texto": "Desempenho estável", "classe": "igual"}

    # Inclui a opção selecionada no combo mesmo que fora de semanas com registro
    semanas_evol_opts = list(semanas)
    qui_s2_iso = qui_s2.strftime("%Y-%m-%d")
    if not any(s["qui"] == qui_s2_iso for s in semanas_evol_opts):
        semanas_evol_opts.insert(0, {
            "qui": qui_s2_iso,
            "qua": qua_s2.strftime("%Y-%m-%d"),
            "label": f"{qui_s2.strftime('%d/%m/%Y')} a {qua_s2.strftime('%d/%m/%Y')}",
        })

    evolucao_2sem = {
        "colaborador": colaborador,
        "modo": modo_evol,
        "sem_evol_sel": qui_s2_iso,
        "semanas_opcoes": semanas_evol_opts,
        "periodo_14d_label": f"{qui_s1.strftime('%d/%m/%Y')} a {qua_s2.strftime('%d/%m/%Y')}",
        "semana_1": sem1,
        "semana_2": sem2,
        "status_geral": status_geral,
        "evolucao": {
            "dias_ativos": d_dias,
            "projetos": d_proj,
            "projetos_prod": d_proj_prod,
            "projetos_lev": d_proj_lev,
            "postes": d_post,
            "ucs": {**d_ucs, "exibir": bool(cfg["tem_smc"] or t1["ucs"] > 0 or t2["ucs"] > 0)},
            "km": {**d_km, "exibir": bool(t1["km"] > 0 or t2["km"] > 0)},
        },
        "totais_14d": {
            "dias_ativos": sem1["dias_ativos"] + sem2["dias_ativos"],
            "projetos": t1["projetos"] + t2["projetos"],
            "projetos_prod": t1["projetos_prod"] + t2["projetos_prod"],
            "projetos_lev": t1["projetos_lev"] + t2["projetos_lev"],
            "postes": t1["postes"] + t2["postes"],
            "ucs": t1["ucs"] + t2["ucs"],
            "km": round(t1["km"] + t2["km"], 2),
        },
    }

    dias_prod = int(df_c[df_c["origem_tipo"] == "PRODUCAO"]["data"].nunique()) if not df_c.empty else 0
    dias_lev = int(df_c[df_c["origem_tipo"] == "LEVANTAMENTO"]["data"].nunique()) if not df_c.empty else 0
    picos_ind = _calcular_tabela_picos(df_c, cod_projeto, por_disciplina=False, mostrar_origem=True) if not df_c.empty else []

    if not df_c.empty:
        dt_ref = df_c["data_dt"].max().date()
        if tipo_filtro == "dia" and dia_especifico:
            dt_ini = dt_fim = datetime.strptime(dia_especifico, "%Y-%m-%d").date()
            lbl_per = f"Dia específico: {dt_ini.strftime('%d/%m/%Y')}"
        elif tipo_filtro == "semana" and semana_qui:
            dt_ini = datetime.strptime(semana_qui, "%Y-%m-%d").date()
            dt_fim = dt_ini + timedelta(days=6)
            lbl_per = f"Semana: {dt_ini.strftime('%d/%m/%Y')} a {dt_fim.strftime('%d/%m/%Y')}"
        elif tipo_filtro == "14d":
            dt_ini, dt_fim = qui_s1, qua_s2
            lbl_per = f"2 Semanas (Qui a Qua): {dt_ini.strftime('%d/%m/%Y')} a {dt_fim.strftime('%d/%m/%Y')}"
        else:
            dt_ini = dt_ref - timedelta(days=6)
            dt_fim = dt_ref
            lbl_per = f"Últimos 7 dias: {dt_ini.strftime('%d/%m/%Y')} a {dt_fim.strftime('%d/%m/%Y')}"
        df_per = df_c[(df_c["data_dt"].dt.date >= dt_ini) & (df_c["data_dt"].dt.date <= dt_fim)].sort_values("data", ascending=False)
    else:
        lbl_per = "Sem atividades"
        df_per = pd.DataFrame()

    atividades_per = []
    for _, r in df_per.iterrows():
        atividades_per.append({
            "data": pd.to_datetime(r["data"]).strftime("%d/%m/%Y"),
            "data_iso": str(r["data"]),
            "origem": "Levantamento" if r["origem_tipo"] == "LEVANTAMENTO" else "Produção",
            "item": str(r["item_contrato"]),
            "disciplina": str(r["disciplina"]),
            "etapa": str(r["etapa"]),
            "projetos": int(r["qtd_projetos"]),
            "postes": int(round(float(r["qtd_postes"]))),
            "ucs": int(round(float(r["qtd_ucs"]))),
            "km": round(float(r["qtd_km_amb"] + r["qtd_km_fisc"]), 2),
        })

    conn = get_conn()
    cur = conn.cursor()
    cur.execute(
        "SELECT nome, telefone, funcao, disciplina, "
        "COALESCE(grupo_eqtl, '') AS grupo_eqtl, "
        "COALESCE(frente_eqtl, 'PROD') AS frente_eqtl, "
        "COALESCE(status_cor, '') AS status_cor "
        "FROM colaboradores WHERE projeto = ? ORDER BY nome ASC",
        (cod_projeto,),
    )
    colabs_ext = [dict(r) for r in cur.fetchall()]
    if colabs_ext:
        colabs = colabs_ext
        ficha = next((c for c in colabs if c["nome"] == colaborador), colabs[0])

    cur.execute(
        "SELECT id, data_conversa, COALESCE(anotacao, '') AS anotacao, "
        "COALESCE(acao, '') AS acao, "
        "COALESCE(grupo_eqtl, '') AS grupo_eqtl, "
        "COALESCE(frente_eqtl, 'PROD') AS frente_eqtl, "
        "COALESCE(status_cor, '') AS status_cor, "
        "registrado_por, registrado_em, COALESCE(editado_em, '') AS editado_em "
        "FROM conversas_kpi WHERE projeto = ? AND colaborador = ? "
        "ORDER BY data_conversa DESC, id DESC",
        (cod_projeto, colaborador),
    )
    conversas = [dict(r) for r in cur.fetchall()]

    frente_ficha = (ficha.get("frente_eqtl") or ("FISC" if ficha.get("disciplina") == "Fiscalização" else "PROD")).upper()
    if frente_ficha not in ("PROD", "FISC"):
        frente_ficha = "PROD"
    grupo_ficha = ficha.get("grupo_eqtl") or ""
    if not grupo_ficha and conversas:
        grupo_ficha = next((c["grupo_eqtl"] for c in conversas if c.get("grupo_eqtl")), "")
    if grupo_ficha not in ("Levantadores", "Projetistas"):
        grupo_ficha = "Levantadores" if dias_lev > dias_prod else "Projetistas"
    ficha["frente_eqtl"] = frente_ficha
    ficha["grupo_eqtl"] = grupo_ficha
    ficha["status_cor"] = ficha.get("status_cor") or ""

    cur.execute(
        "SELECT id, projeto, COALESCE(frente_eqtl, 'PROD') AS frente_eqtl, "
        "COALESCE(grupo_eqtl, 'Levantadores') AS grupo_eqtl, "
        "COALESCE(data_acao, '') AS data_acao, acao, "
        "registrado_por, registrado_em, COALESCE(editado_em, '') AS editado_em "
        "FROM acoes_grupo_eqtl WHERE projeto = ? "
        "ORDER BY CASE WHEN data_acao = '' THEN 1 ELSE 0 END ASC, data_acao DESC, id DESC",
        (cod_projeto,),
    )
    acoes_grupo_projeto = [dict(r) for r in cur.fetchall()]
    conn.close()

    acoes_grupo = [
        a for a in acoes_grupo_projeto
        if a["frente_eqtl"] == frente_ficha and a["grupo_eqtl"] == grupo_ficha
    ]

    return {
        "loaded": True,
        "projeto": cfg,
        "colaboradores": colabs,
        "ficha": ficha,
        "dias_prod": dias_prod,
        "dias_lev": dias_lev,
        "picos": picos_ind,
        "semanas": semanas,
        "periodo_label": lbl_per,
        "atividades_periodo": atividades_per,
        "conversas": conversas,
        "acoes_grupo": acoes_grupo,
        "acoes_grupo_projeto": acoes_grupo_projeto,
        "evolucao_2sem": evolucao_2sem,
    }


def _api_individual_v4(cod):
    if cod not in PROJETOS_CONFIG:
        return jsonify({"ok": False}), 404
    colab = request.args.get("colaborador") or None
    tipo = request.args.get("tipo") or "7d"
    sem = request.args.get("semana") or None
    dia = request.args.get("dia") or None
    sem_evol = request.args.get("sem_evol") or None
    modo_evol = request.args.get("modo_evol") or "CONSOLIDADO"
    return jsonify(montar_aproveitamento_individual_v4(
        cod,
        colaborador=colab,
        tipo_filtro=tipo,
        semana_qui=sem,
        dia_especifico=dia,
        sem_evol=sem_evol,
        modo_evol=modo_evol,
    ))


app.view_functions["api_individual"] = _api_individual_v4

_UI_PATCH_V4_HTML = r"""
<style>
  .evol-card { background: #fff; border: 1px solid #CBD5E1; border-radius: 8px; padding: 14px 16px; margin: 16px 0; box-shadow: 0 1px 4px rgba(14,40,65,0.06); }
  .evol-header { display: flex; justify-content: space-between; align-items: flex-end; flex-wrap: wrap; gap: 12px; margin-bottom: 12px; }
  .evol-controls { display: flex; align-items: flex-end; gap: 12px; flex-wrap: wrap; }
  .evol-week-badge { display: inline-block; font-size: 0.70rem; font-weight: 800; padding: 2px 7px; border-radius: 10px; margin-top: 4px; background: #0E2841; color: #fff; }
  .evol-week-badge.s1 { background: #475569; }
  .evol-week-badge.s2 { background: #1560BD; }
  .evol-week-period { font-size: 0.74rem; font-weight: 600; color: #334155; margin-top: 3px; }
  table.evol-table thead.evol-sub-head th { background: #1E3A5F; color: #fff; font-size: 0.78rem; padding: 6px 7px; border: 1px solid #0E2841; }
  .evol-kpi-strip { display: grid; grid-template-columns: repeat(auto-fit, minmax(165px, 1fr)); gap: 10px; margin-top: 10px; }
  .evol-kpi-box { background: #F8FAFC; border: 1px solid #CBD5E1; border-radius: 7px; padding: 9px 11px; }
  .evol-kpi-lbl { font-size: 0.69rem; font-weight: 800; color: #475569; text-transform: uppercase; letter-spacing: 0.25px; }
  .evol-kpi-vals { font-size: 0.92rem; font-weight: 800; color: #0E2841; margin: 3px 0 4px 0; display: flex; align-items: center; gap: 5px; flex-wrap: wrap; }
  .evol-kpi-arrow { color: #64748B; font-weight: 700; font-size: 0.84rem; }
  .delta-badge { display: inline-block; padding: 2px 7px; border-radius: 10px; font-size: 0.71rem; font-weight: 800; white-space: nowrap; }
  .delta-badge.up { background: #DCFCE7; color: #166534; border: 1px solid #86EFAC; }
  .delta-badge.down { background: #FEE2E2; color: #991B1B; border: 1px solid #FCA5A5; }
  .delta-badge.igual { background: #E2E8F0; color: #334155; border: 1px solid #CBD5E1; }
  .evol-status-pill { display: inline-flex; align-items: center; gap: 5px; padding: 4px 10px; border-radius: 12px; font-size: 0.78rem; font-weight: 800; }
  .evol-status-pill.up { background: #DCFCE7; color: #166534; border: 1px solid #86EFAC; }
  .evol-status-pill.down { background: #FEE2E2; color: #991B1B; border: 1px solid #FCA5A5; }
  .evol-status-pill.igual { background: #E2E8F0; color: #334155; border: 1px solid #CBD5E1; }
  .evol-total-14d { margin-top: 8px; font-size: 0.80rem; color: #334155; background: #EFF6FF; border: 1px solid #BFDBFE; border-radius: 6px; padding: 7px 12px; display: flex; justify-content: space-between; flex-wrap: wrap; gap: 8px; }
</style>
<script>
state.indEvolSem = { "2041": "", "2042": "", "2043": "" };
state.indEvolModo = { "2041": "CONSOLIDADO", "2042": "CONSOLIDADO", "2043": "CONSOLIDADO" };

function _renderLinhaMatrizEvol(nomeColab, semObj, rotuloSem, classeBadge, uf) {
  const thDias = semObj.dias_header.map(d =>
    `<th>${_escHtml(d.dia)} (${_escHtml(d.data_curta)})${d.feriado ? "<br>[FER]" : ""}</th>`
  ).join("");
  const tds = semObj.celulas.map(c => {
    if (c.tipo === "FERIADO") return `<td class="feriado" title="${_escHtml(c.feriado)}">FERIADO</td>`;
    if (c.tipo === "SEM_ACAO") return `<td class="sem-acao">Sem Ação</td>`;
    if (c.tipo === "FDS") return `<td>-</td>`;
    const itens = c.tarefas.map(t => `
      <div class="task-item">
        <span class="pill ${t.eh_lev ? "pill-lev" : "pill-" + _escHtml(t.disciplina)}">${_escHtml(t.badge)}</span>
        <span class="task-met">${_escHtml(t.metrica)}</span>
      </div>`).join("");
    return `<td><div class="task-stack">${itens}</div></td>`;
  }).join("");

  const colAcao = semObj.dias_ativos > 0
    ? `<td class="acao-ok">
         <div>${semObj.dias_ativos} dia(s)</div>
         <div style="font-size:0.72rem; color:#0E2841;">${_escHtml(semObj.origens)}</div>
         <div style="font-size:0.74rem; color:#166534;">${_escHtml(semObj.resumo_metrica)}</div>
       </td>`
    : `<td class="acao-zero">Sem Ação</td>`;

  const ferNota = (semObj.feriados && semObj.feriados.length)
    ? `<div style="font-size:0.68rem; color:#92400E; margin-top:2px;">Feriado: ${_escHtml(semObj.feriados.map(f => f.data + " " + f.nome).join(", "))}</div>`
    : "";

  return `
    <thead class="evol-sub-head">
      <tr>
        <th class="left">${_escHtml(rotuloSem)} (${_escHtml(uf)})</th>
        ${thDias}
        <th>Ação &amp; Soma Semana<br>(Proj. + Lev.)</th>
      </tr>
    </thead>
    <tbody>
      <tr>
        <td class="colab-cell">
          <div>${_escHtml(nomeColab)}</div>
          <span class="evol-week-badge ${classeBadge}">${_escHtml(rotuloSem)}</span>
          <div class="evol-week-period">${_escHtml(semObj.label_curto)}</div>
          ${ferNota}
        </td>
        ${tds}
        ${colAcao}
      </tr>
    </tbody>`;
}

function _renderDeltaCard(titulo, obj, unid, dec) {
  const fmtV = (v) => dec > 0 ? fmtDec(v, dec) : fmtInt(v);
  const seta = obj.tend === "up" ? "▲" : (obj.tend === "down" ? "▼" : "=");
  const diffSinal = obj.diff > 0 ? "+" : "";
  const diffTxt = `${diffSinal}${fmtV(obj.diff)}${unid ? " " + unid : ""}`;
  return `
    <div class="evol-kpi-box">
      <div class="evol-kpi-lbl">${_escHtml(titulo)}</div>
      <div class="evol-kpi-vals">
        <span style="color:#475569;">${fmtV(obj.s1)}</span>
        <span class="evol-kpi-arrow">→</span>
        <span>${fmtV(obj.s2)}</span>
      </div>
      <div style="display:flex; gap:5px; align-items:center; flex-wrap:wrap;">
        <span class="delta-badge ${obj.tend}">${seta} ${_escHtml(obj.pct_txt)}</span>
        <span style="font-size:0.71rem; color:#475569; font-weight:700;">(${_escHtml(diffTxt)})</span>
      </div>
    </div>`;
}

function _buildEvolucao2SemHTML(cod, ev, uf) {
  if (!ev) return "";
  const optsSem = (ev.semanas_opcoes || []).map(s =>
    `<option value="${_escHtml(s.qui)}" ${s.qui === ev.sem_evol_sel ? "selected" : ""}>${_escHtml(s.label)}</option>`
  ).join("");
  const modoAtual = ev.modo || "CONSOLIDADO";
  const radiosModo = [
    ["CONSOLIDADO", "Consolidado (Proj. + Lev.)"],
    ["PRODUCAO", "Somente Projetos"],
    ["LEVANTAMENTO", "Somente Levantamento"]
  ].map(([val, lbl]) => `
    <label class="radio-opt" style="font-size:0.81rem;">
      <input type="radio" name="em_${cod}" ${modoAtual === val ? "checked" : ""} onchange="state.indEvolModo['${cod}']='${val}'; renderAll();"> ${lbl}
    </label>`).join("");

  const e = ev.evolucao;
  const st = ev.status_geral || { texto: "Estável", classe: "igual" };
  const stIco = st.classe === "up" ? "📈" : (st.classe === "down" ? "📉" : "➖");
  const tot = ev.totais_14d;

  return `
    <div class="evol-card">
      <div class="evol-header">
        <div>
          <div class="sec-title" style="display:flex; align-items:center; gap:8px; flex-wrap:wrap;">
            📅 Atividade do Colaborador em 2 Semanas (Evolução — Proj. + Lev.)
            <span class="evol-status-pill ${st.classe}">${stIco} ${_escHtml(st.texto)}</span>
          </div>
          <div class="sec-sub" style="margin-bottom:4px;">
            Período de 14 dias (Quinta a Quarta): <strong>${_escHtml(ev.periodo_14d_label)}</strong>
            &nbsp;•&nbsp; S1 (Anterior): <strong>${_escHtml(ev.semana_1.label)}</strong>
            &nbsp;•&nbsp; S2 (Referência): <strong>${_escHtml(ev.semana_2.label)}</strong>
          </div>
          <div class="radio-row" style="margin:4px 0 0 0; gap:12px;">${radiosModo}</div>
        </div>
        <div class="evol-controls">
          <div>
            <label style="font-size:0.75rem; font-weight:700; display:block; margin-bottom:2px; color:#0E2841;">2ª Semana (Referência Qui-Qua):</label>
            <select class="form-control" style="min-width:230px; padding:6px 10px; font-size:0.84rem;" onchange="state.indEvolSem['${cod}']=this.value; renderAll();">${optsSem}</select>
          </div>
        </div>
      </div>

      <div class="table-wrap" style="margin-bottom:10px;">
        <table class="afa-table evol-table">
          ${_renderLinhaMatrizEvol(ev.colaborador, ev.semana_1, "Semana 1 • Anterior", "s1", uf)}
          ${_renderLinhaMatrizEvol(ev.colaborador, ev.semana_2, "Semana 2 • Atual", "s2", uf)}
        </table>
      </div>

      <div class="evol-kpi-strip">
        ${_renderDeltaCard("Dias Ativos (Qui–Qua)", e.dias_ativos, "dia(s)", 0)}
        ${_renderDeltaCard("Entregas (Proj. + Lev.)", e.projetos, "proj.", 0)}
        ${_renderDeltaCard("Projetos (Produção)", e.projetos_prod, "proj.", 0)}
        ${_renderDeltaCard("Levantamento (Qtd.)", e.projetos_lev, "lev.", 0)}
        ${_renderDeltaCard("Postes", e.postes, "post.", 0)}
        ${e.ucs.exibir ? _renderDeltaCard("UCs (SMC)", e.ucs, "UCs", 0) : ""}
        ${e.km.exibir ? _renderDeltaCard("KM (Amb. / Fisc.)", e.km, "km", 2) : ""}
      </div>

      <div class="evol-total-14d">
        <span><strong>Acumulado das 2 Semanas (${_escHtml(ev.periodo_14d_label)}):</strong> ${tot.dias_ativos} dia(s) ativo(s)</span>
        <span><strong>${fmtInt(tot.projetos)}</strong> proj. (${fmtInt(tot.projetos_prod)} Produção • ${fmtInt(tot.projetos_lev)} Levantamento)${tot.postes > 0 ? ` • <strong>${fmtInt(tot.postes)}</strong> post.` : ""}${tot.ucs > 0 ? ` • <strong>${fmtInt(tot.ucs)}</strong> UCs` : ""}${tot.km > 0 ? ` • <strong>${fmtDec(tot.km, 2)}</strong> km` : ""}</span>
      </div>
    </div>`;
}

async function salvarFichaBtn(btn) {
  await salvarFicha(btn.getAttribute("data-cod"), btn.getAttribute("data-colab"));
}

async function criarConvBtn(btn) {
  await criarConv(btn.getAttribute("data-cod"), btn.getAttribute("data-colab"));
}

const _origRenderTelaProjetoV3 = renderTelaProjeto;
renderTelaProjeto = async function(mc, cod) {
  const sub = state.submenu[cod] || "SEMANAL";
  if (!state.statusProjetos[cod] || sub !== "INDIVIDUAL") {
    return await _origRenderTelaProjetoV3(mc, cod);
  }

  const subBar = `
    <div class="submenu-bar">
      <button class="submenu-btn" onclick="state.submenu['${cod}']='SEMANAL'; renderAll();">📋 GESTÃO SEMANAL (PROJ. + LEV.)</button>
      <button class="submenu-btn active" onclick="state.submenu['${cod}']='INDIVIDUAL'; renderAll();">👤 APROVEITAMENTO INDIVIDUAL</button>
      <button class="submenu-btn" onclick="state.submenu['${cod}']='ACOES_GRUPO'; renderAll();">📌 AÇÕES DO GRUPO</button>
      <button class="submenu-btn" onclick="state.submenu['${cod}']='PANORAMA'; renderAll();">📊 PANORAMA GERAL DO PROJETO</button>
      <button class="submenu-btn" onclick="state.submenu['${cod}']='UPLOAD'; renderAll();">⚙️ UPLOAD, EXTRAÇÃO E BANCO DE DADOS</button>
    </div>`;

  const qs = new URLSearchParams({
    colaborador: state.indColab[cod] || "",
    tipo: state.indFiltro[cod] || "7d",
    semana: state.indSem[cod] || "",
    dia: state.indDia[cod] || "",
    sem_evol: state.indEvolSem[cod] || "",
    modo_evol: state.indEvolModo[cod] || "CONSOLIDADO"
  });
  const data = await api(`/api/projeto/${cod}/individual?${qs.toString()}`);
  if (!data.loaded) {
    mc.innerHTML = subBar + `<div class="upload-gate"><h4>Sem colaboradores cadastrados</h4><p>Importe os arquivos do projeto para visualizar o aproveitamento individual.</p></div>`;
    return;
  }

  const f = data.ficha;
  const hojeIso = new Date().toISOString().slice(0, 10);
  state.indColab[cod] = f.nome;
  if (data.evolucao_2sem && !state.indEvolSem[cod]) {
    state.indEvolSem[cod] = data.evolucao_2sem.sem_evol_sel;
  }

  const optsCol = data.colaboradores.map(c =>
    `<option value="${_escHtml(c.nome)}" ${c.nome === f.nome ? "selected" : ""}>${_escHtml(c.nome)}</option>`
  ).join("");
  const optsSem = data.semanas.map(s =>
    `<option value="${_escHtml(s.qui)}" ${s.qui === state.indSem[cod] ? "selected" : ""}>${_escHtml(s.label)}</option>`
  ).join("");

  const rowsAtv = data.atividades_periodo.length
    ? data.atividades_periodo.map(a => `
        <tr>
          <td><strong>${_escHtml(a.data)}</strong></td>
          <td style="font-weight:700; color:${a.origem === "Levantamento" ? "#0284C7" : "#1560BD"};">${_escHtml(a.origem)}</td>
          <td class="left"><span class="pill ${a.origem === "Levantamento" ? "pill-lev" : "pill-" + _escHtml(a.disciplina)}">${_escHtml(a.item)}</span> ${_escHtml(a.etapa)}</td>
          <td><strong>${fmtInt(a.projetos)}</strong></td>
          <td>${fmtInt(a.postes)}</td>
          <td>${fmtInt(a.ucs)}</td>
          <td>${fmtDec(a.km, 2)}</td>
        </tr>`).join("")
    : `<tr><td colspan="7" style="color:#64748B; padding:14px;">Nenhuma atividade registrada neste período.</td></tr>`;

  const convHTML = data.conversas.length
    ? data.conversas.map(cv => {
        if (state.editConvId === cv.id) {
          return `
            <div class="conv-card" style="background:#EFF6FF;">
              <div class="form-group"><label>Data da Conversa</label><input id="ed-dt-${cv.id}" type="date" class="form-control" value="${_escHtml(cv.data_conversa)}"></div>
              <div class="form-group"><label>Editar Justificativa</label><textarea id="ed-txt-${cv.id}" rows="3" class="form-control">${_escHtml(cv.anotacao)}</textarea></div>
              <div style="display:flex; gap:8px;">
                <button class="btn btn-primary btn-sm" onclick="salvarEdicaoConv(${cv.id})">💾 Salvar Alteração</button>
                <button class="btn btn-sm" onclick="state.editConvId=null; renderAll();">Cancelar</button>
              </div>
            </div>`;
        }
        return `
          <div class="conv-card">
            <div class="conv-meta">
              <span>📅 ${_escHtml(cv.data_conversa)} &nbsp;|&nbsp; Registrado em: ${_escHtml(cv.registrado_em)} (${_escHtml(cv.registrado_por)})${cv.editado_em ? " • Editado" : ""}</span>
              <span style="display:flex; gap:6px;">
                <button class="btn btn-sm" onclick="state.editConvId=${cv.id}; renderAll();">✏️ Editar</button>
                <button class="btn btn-danger btn-sm" onclick="excluirConv(${cv.id})">🗑️ Excluir</button>
              </span>
            </div>
            <div style="font-size:0.88rem;">${_escHtml(cv.anotacao)}</div>
          </div>`;
      }).join("")
    : `<div style="color:#64748B; font-style:italic; font-size:0.86rem;">Nenhuma conversa de KPI registrada para este colaborador.</div>`;

  const evolHTML = _buildEvolucao2SemHTML(cod, data.evolucao_2sem, data.projeto.uf);
  const fNomeEsc = _escHtml(f.nome);

  mc.innerHTML = subBar + `
    <div style="display:flex; gap:14px; align-items:end; flex-wrap:wrap; margin-bottom:12px;">
      <div style="min-width:340px;">
        <label style="font-size:0.82rem; font-weight:700; display:block; margin-bottom:4px;">Selecione o Colaborador</label>
        <select class="form-control" onchange="state.indColab['${cod}']=this.value; state.editConvId=null; renderAll();">${optsCol}</select>
      </div>
    </div>

    <div class="ficha-card">
      <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px;">
        <div style="font-size:1.1rem; font-weight:800;">👤 ${fNomeEsc}</div>
        <button class="btn btn-sm" onclick="document.getElementById('box-edit-ficha').style.display = document.getElementById('box-edit-ficha').style.display==='none'?'block':'none'">✏️ Editar Ficha</button>
      </div>
      <div class="ficha-info">
        <span><strong>📞 Telefone:</strong> ${_escHtml(f.telefone)}</span>
        <span><strong>💼 Função:</strong> ${_escHtml(f.funcao)}</span>
        <span><strong>🏷️ Disciplina:</strong> <span class="pill pill-${_escHtml(f.disciplina)}">${_escHtml(f.disciplina)}</span></span>
        <span><strong>📁 Projeto:</strong> ${_escHtml(data.projeto.nome)}</span>
      </div>
      <div id="box-edit-ficha" style="display:none; margin-top:12px; padding-top:12px; border-top:1px solid #CBD5E1;">
        <div style="display:grid; grid-template-columns:1fr 1.2fr 1fr auto; gap:10px; align-items:end;">
          <div><label style="font-size:0.78rem;font-weight:700;">Telefone</label><input id="f-tel" class="form-control" value="${_escHtml(f.telefone)}"></div>
          <div><label style="font-size:0.78rem;font-weight:700;">Função</label><input id="f-func" class="form-control" value="${_escHtml(f.funcao)}"></div>
          <div><label style="font-size:0.78rem;font-weight:700;">Disciplina</label>
            <select id="f-disc" class="form-control">${["Projetos","Fiscalização","Ambiental","SMC"].map(d => `<option ${d===f.disciplina?"selected":""}>${d}</option>`).join("")}</select>
          </div>
          <button class="btn btn-primary" data-cod="${cod}" data-colab="${fNomeEsc}" onclick="salvarFichaBtn(this)">💾 Salvar</button>
        </div>
      </div>
    </div>

    <div class="ind-bar">
      <span>${fNomeEsc}</span>
      <span>Dias c/ Produção: ${data.dias_prod} &nbsp;|&nbsp; Dias c/ Levantamento: ${data.dias_lev}</span>
    </div>
    ${buildTabelaPicos(data.picos, true)}

    ${evolHTML}

    <div class="radio-row" style="margin-top:12px;">
      <span>Filtro de Desempenho:</span>
      <label class="radio-opt"><input type="radio" name="if_${cod}" ${state.indFiltro[cod]==="7d"?"checked":""} onchange="state.indFiltro['${cod}']='7d'; renderAll();"> Últimos 7 dias</label>
      <label class="radio-opt"><input type="radio" name="if_${cod}" ${state.indFiltro[cod]==="14d"?"checked":""} onchange="state.indFiltro['${cod}']='14d'; renderAll();"> 2 Semanas (14d)</label>
      <label class="radio-opt"><input type="radio" name="if_${cod}" ${state.indFiltro[cod]==="semana"?"checked":""} onchange="state.indFiltro['${cod}']='semana'; renderAll();"> Selecionar Semana</label>
      <label class="radio-opt"><input type="radio" name="if_${cod}" ${state.indFiltro[cod]==="dia"?"checked":""} onchange="state.indFiltro['${cod}']='dia'; renderAll();"> Dia Específico</label>
      ${state.indFiltro[cod]==="semana" ? `<select class="form-control" style="width:230px;" onchange="state.indSem['${cod}']=this.value; renderAll();">${optsSem}</select>` : ""}
      ${state.indFiltro[cod]==="dia" ? `<input type="date" class="form-control" style="width:170px;" value="${_escHtml(state.indDia[cod] || hojeIso)}" onchange="state.indDia['${cod}']=this.value; renderAll();">` : ""}
      <span style="color:#1560BD; font-size:0.83rem;">📅 ${_escHtml(data.periodo_label)}</span>
    </div>

    <div class="table-wrap"><table class="afa-table">
      <thead><tr><th>Data</th><th>Origem</th><th class="left">Item / Etapa</th><th>Projetos</th><th>Postes</th><th>UCs</th><th>KM</th></tr></thead>
      <tbody>${rowsAtv}</tbody>
    </table></div>

    <div class="two-col">
      <div>
        <div class="sec-title">📝 Novo Registro de Conversa / Justificativa de KPI</div>
        <div class="form-group" style="margin-top:8px;"><label>Data da Conversa</label><input id="new-conv-dt" type="date" class="form-control" value="${hojeIso}"></div>
        <div class="form-group"><label>Justificativa / Alinhamento</label><textarea id="new-conv-txt" rows="4" class="form-control" placeholder="Registre feedbacks, justificativas e planos de ação..."></textarea></div>
        <button class="btn btn-primary btn-full" data-cod="${cod}" data-colab="${fNomeEsc}" onclick="criarConvBtn(this)">💾 Salvar Conversa no Banco SQLite</button>
      </div>
      <div>
        <div class="sec-title">📜 Histórico de Conversas de KPI (Editar / Excluir)</div>
        <div style="margin-top:8px;">${convHTML}</div>
      </div>
    </div>`;
};
</script>
"""




# ==============================================================================
# 8. EXTENSÃO V6 — CONVERSAS & AÇÕES POR DATA (SQLITE + EXCEL PADRÃO EQTL)
# ==============================================================================

import re
import json
import zlib
import base64
import unicodedata

SEED_CONVERSAS_EQTL_B64 = (
    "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"
    "+V//PzQZYP0="
)


def _norm_eqtl(s):
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"\s+", " ", s.strip().lower())


def _hash_eqtl_key(*parts):
    raw = "|".join(str(p or "").strip() for p in parts)
    return hashlib.sha1(raw.encode("utf-8")).hexdigest()[:24]


def _resolver_nome_colab_eqtl(cod_projeto, nome_planilha, cur=None):
    nm = re.sub(r"\s+", " ", str(nome_planilha or "").strip())
    if not nm:
        return ""
    candidatos = []
    if cur is not None:
        cur.execute("SELECT nome FROM colaboradores WHERE projeto = ?", (cod_projeto,))
        candidatos.extend([r[0] for r in cur.fetchall()])
    try:
        mc = _carregar_modulo_embutido(f"ctrl_{cod_projeto}", f"res_ctrl_{cod_projeto}")
        candidatos.extend(getattr(mc, "COLABORADORES_OFICIAIS_FALLBACK", []))
    except Exception:
        pass
    vistos = []
    seen = set()
    for c in candidatos:
        if c and c not in seen:
            seen.add(c)
            vistos.append(c)

    nm_n = _norm_eqtl(nm)
    for c in vistos:
        if _norm_eqtl(c) == nm_n:
            return c
    stop = {"dos", "das", "de", "da", "do", "e"}
    toks = [t for t in nm_n.split() if len(t) >= 3 and t not in stop]
    if toks:
        hits = [c for c in vistos if all(t in _norm_eqtl(c).split() for t in toks)]
        if len(hits) == 1:
            return hits[0]
    return nm


def _aplicar_seed_conversas_eqtl(cur):
    payload = json.loads(zlib.decompress(base64.b64decode(SEED_CONVERSAS_EQTL_B64)).decode("utf-8"))
    agora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")

    for cb in payload.get("colabs", []):
        cod = cb["projeto"]
        nm = cb["nome"]
        grp = cb.get("grupo_eqtl", "")
        frt = cb.get("frente_eqtl", "PROD")
        cor = cb.get("status_cor", "")
        ord_e = int(cb.get("ordem_eqtl") or 9999)
        disc = cb.get("disciplina") or ("Fiscalização" if frt == "FISC" else "Projetos")
        cur.execute(
            "INSERT OR IGNORE INTO colaboradores (projeto, nome, telefone, funcao, disciplina, grupo_eqtl, frente_eqtl, status_cor, ordem_eqtl) "
            "VALUES (?, ?, 'Não informado', ?, ?, ?, ?, ?, ?)",
            (cod, nm, grp or "Colaborador", disc, grp, frt, cor, ord_e),
        )
        cur.execute(
            "UPDATE colaboradores SET "
            "grupo_eqtl = CASE WHEN ? <> '' THEN ? ELSE grupo_eqtl END, "
            "frente_eqtl = CASE WHEN ? <> '' THEN ? ELSE frente_eqtl END, "
            "status_cor = CASE WHEN ? <> '' THEN ? ELSE status_cor END, "
            "ordem_eqtl = CASE WHEN ? < ordem_eqtl THEN ? ELSE ordem_eqtl END "
            "WHERE projeto = ? AND nome = ?",
            (grp, grp, frt, frt, cor, cor, ord_e, ord_e, cod, nm),
        )

    for cv in payload.get("convs", []):
        cur.execute(
            "INSERT OR IGNORE INTO conversas_kpi "
            "(projeto, colaborador, data_conversa, anotacao, acao, grupo_eqtl, frente_eqtl, status_cor, "
            "registrado_por, registrado_em, editado_em, origem_chave) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?, 'Importação EQTL', ?, '', ?)",
            (
                cv["projeto"],
                cv["colaborador"],
                cv["data_conversa"],
                cv["anotacao"],
                cv.get("acao", ""),
                cv.get("grupo_eqtl", ""),
                cv.get("frente_eqtl", "PROD"),
                cv.get("status_cor", ""),
                agora,
                cv.get("origem_chave", ""),
            ),
        )

    for ac in payload.get("acoes_grupo", []):
        cur.execute(
            "INSERT OR IGNORE INTO acoes_grupo_eqtl "
            "(projeto, frente_eqtl, grupo_eqtl, data_acao, acao, registrado_por, registrado_em, editado_em, origem_chave) "
            "VALUES (?, ?, ?, ?, ?, 'Importação EQTL', ?, '', ?)",
            (
                ac["projeto"],
                ac.get("frente_eqtl", "PROD"),
                ac.get("grupo_eqtl", "Levantadores"),
                ac.get("data_acao", ""),
                ac["acao"],
                agora,
                ac.get("origem_chave", ""),
            ),
        )


def _normalizar_status_cor(val):
    v = str(val or "").strip().upper()
    if v in ("VERMELHO", "RED", "CRITICO", "DEMITIDO"):
        return "VERMELHO"
    if v in ("AMARELO", "YELLOW", "ATENCAO"):
        return "AMARELO"
    if v in ("VERDE", "GREEN", "OK", "META"):
        return "VERDE"
    return ""


def _normalizar_grupo_eqtl(val):
    v = _norm_eqtl(val)
    if "levant" in v:
        return "Levantadores"
    if "projet" in v:
        return "Projetistas"
    return ""


def _normalizar_frente_eqtl(val):
    v = str(val or "").strip().upper()
    return "FISC" if "FISC" in v else "PROD"


def _api_update_colaborador_v6(cod):
    if cod not in PROJETOS_CONFIG:
        return jsonify({"ok": False, "error": "Projeto inválido"}), 404
    body = request.get_json(force=True)
    nome = str(body.get("nome") or "").strip()
    if not nome:
        return jsonify({"ok": False, "error": "Colaborador obrigatório"}), 400
    tel = str(body.get("telefone") or "").strip()
    func = str(body.get("funcao") or "").strip()
    disc = str(body.get("disciplina") or "Projetos").strip()
    grp = _normalizar_grupo_eqtl(body.get("grupo_eqtl"))
    frt = _normalizar_frente_eqtl(body.get("frente_eqtl") or ("FISC" if disc == "Fiscalização" else "PROD"))
    cor = _normalizar_status_cor(body.get("status_cor"))

    conn = get_conn()
    cur = conn.cursor()
    cur.execute(
        """
        INSERT INTO colaboradores (projeto, nome, telefone, funcao, disciplina, grupo_eqtl, frente_eqtl, status_cor)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT(projeto, nome) DO UPDATE SET
            telefone = excluded.telefone,
            funcao = excluded.funcao,
            disciplina = excluded.disciplina,
            grupo_eqtl = CASE WHEN excluded.grupo_eqtl <> '' THEN excluded.grupo_eqtl ELSE colaboradores.grupo_eqtl END,
            frente_eqtl = CASE WHEN excluded.frente_eqtl <> '' THEN excluded.frente_eqtl ELSE colaboradores.frente_eqtl END,
            status_cor = excluded.status_cor
        """,
        (cod, nome, tel, func, disc, grp, frt, cor),
    )
    conn.commit()
    conn.close()
    return jsonify({"ok": True})


def _api_create_conversa_v6(cod):
    if cod not in PROJETOS_CONFIG:
        return jsonify({"ok": False, "error": "Projeto inválido"}), 404
    body = request.get_json(force=True)
    colab = str(body.get("colaborador") or "").strip()
    if not colab:
        return jsonify({"ok": False, "error": "Colaborador não informado."}), 400

    dt_conv = str(body.get("data_conversa") or date.today().strftime("%Y-%m-%d")).strip()
    anotacao = str(body.get("anotacao") or "").strip()
    acao = str(body.get("acao") or "").strip()
    if not anotacao and not acao:
        return jsonify({"ok": False, "error": "Informe a justificativa ou a ação a ser tomada antes de salvar."}), 400

    grp = _normalizar_grupo_eqtl(body.get("grupo_eqtl")) or "Projetistas"
    frt = _normalizar_frente_eqtl(body.get("frente_eqtl"))
    cor = _normalizar_status_cor(body.get("status_cor"))
    reg_por = str(body.get("registrado_por") or "Gestor").strip()
    agora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    salvar_grupo = bool(body.get("salvar_como_acao_grupo"))

    conn = get_conn()
    cur = conn.cursor()
    ch_ui = _hash_eqtl_key("CONV_UI", cod, frt, grp, colab, dt_conv, anotacao, acao, agora)
    cur.execute(
        """
        INSERT INTO conversas_kpi (
            projeto, colaborador, data_conversa, anotacao, acao,
            grupo_eqtl, frente_eqtl, status_cor, registrado_por, registrado_em, editado_em, origem_chave
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, '', ?)
        """,
        (cod, colab, dt_conv, anotacao, acao, grp, frt, cor, reg_por, agora, ch_ui),
    )

    cur.execute(
        "INSERT OR IGNORE INTO colaboradores (projeto, nome, telefone, funcao, disciplina, grupo_eqtl, frente_eqtl, status_cor) "
        "VALUES (?, ?, 'Não informado', ?, ?, ?, ?, ?)",
        (cod, colab, grp, "Fiscalização" if frt == "FISC" else "Projetos", grp, frt, cor),
    )
    cur.execute(
        "UPDATE colaboradores SET grupo_eqtl = ?, frente_eqtl = ?, status_cor = ? WHERE projeto = ? AND nome = ?",
        (grp, frt, cor, cod, colab),
    )

    if salvar_grupo and acao:
        ch_ag_ui = _hash_eqtl_key("ACAO_GRP_UI", cod, frt, grp, dt_conv, acao, agora)
        cur.execute(
            """
            INSERT INTO acoes_grupo_eqtl (
                projeto, frente_eqtl, grupo_eqtl, data_acao, acao, registrado_por, registrado_em, editado_em, origem_chave
            ) VALUES (?, ?, ?, ?, ?, ?, ?, '', ?)
            """,
            (cod, frt, grp, dt_conv, acao, reg_por, agora, ch_ag_ui),
        )

    conn.commit()
    conn.close()
    return jsonify({"ok": True})


def _api_edit_conversa_v6(conv_id):
    body = request.get_json(force=True)
    dt_conv = str(body.get("data_conversa") or "").strip()
    anotacao = str(body.get("anotacao") or "").strip()
    acao = str(body.get("acao") or "").strip()
    if not dt_conv:
        return jsonify({"ok": False, "error": "Data da conversa é obrigatória."}), 400
    if not anotacao and not acao:
        return jsonify({"ok": False, "error": "Preencha ao menos a justificativa ou a ação."}), 400

    grp = _normalizar_grupo_eqtl(body.get("grupo_eqtl"))
    frt = _normalizar_frente_eqtl(body.get("frente_eqtl"))
    cor = _normalizar_status_cor(body.get("status_cor"))
    agora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")

    conn = get_conn()
    cur = conn.cursor()
    cur.execute("SELECT projeto, colaborador FROM conversas_kpi WHERE id = ?", (conv_id,))
    row = cur.fetchone()
    if not row:
        conn.close()
        return jsonify({"ok": False, "error": "Registro não encontrado."}), 404

    cur.execute(
        """
        UPDATE conversas_kpi
        SET data_conversa = ?, anotacao = ?, acao = ?,
            grupo_eqtl = CASE WHEN ? <> '' THEN ? ELSE grupo_eqtl END,
            frente_eqtl = ?, status_cor = ?, editado_em = ?
        WHERE id = ?
        """,
        (dt_conv, anotacao, acao, grp, grp, frt, cor, agora, conv_id),
    )
    cur.execute(
        "UPDATE colaboradores SET "
        "grupo_eqtl = CASE WHEN ? <> '' THEN ? ELSE grupo_eqtl END, "
        "frente_eqtl = ?, status_cor = ? "
        "WHERE projeto = ? AND nome = ?",
        (grp, grp, frt, cor, row["projeto"], row["colaborador"]),
    )
    conn.commit()
    conn.close()
    return jsonify({"ok": True})


@app.route("/api/projeto/<cod>/acoes_grupo", methods=["POST"])
def api_create_acao_grupo(cod):
    if cod not in PROJETOS_CONFIG:
        return jsonify({"ok": False, "error": "Projeto inválido"}), 404
    body = request.get_json(force=True)
    acao = str(body.get("acao") or "").strip()
    if not acao:
        return jsonify({"ok": False, "error": "Descreva a ação do grupo antes de salvar."}), 400
    dt_acao = str(body.get("data_acao") or "").strip()
    grp = _normalizar_grupo_eqtl(body.get("grupo_eqtl")) or "Levantadores"
    frt = _normalizar_frente_eqtl(body.get("frente_eqtl"))
    reg_por = str(body.get("registrado_por") or "Gestor").strip()
    agora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")

    conn = get_conn()
    cur = conn.cursor()
    cur.execute(
        """
        INSERT INTO acoes_grupo_eqtl (
            projeto, frente_eqtl, grupo_eqtl, data_acao, acao, registrado_por, registrado_em, editado_em
        ) VALUES (?, ?, ?, ?, ?, ?, ?, '')
        """,
        (cod, frt, grp, dt_acao, acao, reg_por, agora),
    )
    conn.commit()
    conn.close()
    return jsonify({"ok": True})


@app.route("/api/acoes_grupo/<int:acao_id>", methods=["PUT"])
def api_edit_acao_grupo(acao_id):
    body = request.get_json(force=True)
    acao = str(body.get("acao") or "").strip()
    if not acao:
        return jsonify({"ok": False, "error": "Texto da ação não pode ficar vazio."}), 400
    dt_acao = str(body.get("data_acao") or "").strip()
    grp = _normalizar_grupo_eqtl(body.get("grupo_eqtl"))
    frt = _normalizar_frente_eqtl(body.get("frente_eqtl"))
    agora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")

    conn = get_conn()
    cur = conn.cursor()
    cur.execute(
        """
        UPDATE acoes_grupo_eqtl
        SET data_acao = ?, acao = ?,
            grupo_eqtl = CASE WHEN ? <> '' THEN ? ELSE grupo_eqtl END,
            frente_eqtl = ?, editado_em = ?
        WHERE id = ?
        """,
        (dt_acao, acao, grp, grp, frt, agora, acao_id),
    )
    conn.commit()
    conn.close()
    return jsonify({"ok": True})


@app.route("/api/acoes_grupo/<int:acao_id>", methods=["DELETE"])
def api_delete_acao_grupo(acao_id):
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("DELETE FROM acoes_grupo_eqtl WHERE id = ?", (acao_id,))
    conn.commit()
    conn.close()
    return jsonify({"ok": True})


def _fmt_data_eqtl_curta(dt_iso, ano_ref=None):
    s = str(dt_iso or "").strip()
    if not s:
        return ""
    try:
        dt = datetime.strptime(s[:10], "%Y-%m-%d").date()
        if ano_ref and dt.year != ano_ref:
            return dt.strftime("%d/%m/%Y")
        return dt.strftime("%d/%m")
    except Exception:
        return s


def _rich_text_acoes(blocos_acao, font_name="Calibri", font_size=10):
    """
    Constrói CellRichText com 'Ação DD/MM:' sublinhado conforme o padrão visual
    de 'Resumo das Ações EQTL.xlsx', com fallback seguro para texto simples.
    """
    if not blocos_acao:
        return None
    try:
        from openpyxl.cell.rich_text import CellRichText, TextBlock
        from openpyxl.cell.text import InlineFont
        f_hdr = InlineFont(rFont=font_name, sz=font_size, u="single")
        f_txt = InlineFont(rFont=font_name, sz=font_size)
        partes = []
        for idx, (dt_iso, txt_ac) in enumerate(blocos_acao):
            corpo = str(txt_ac or "").strip()
            if not corpo:
                continue
            prefixo = "\n" if partes else ""
            if dt_iso:
                dm = _fmt_data_eqtl_curta(dt_iso)
                partes.append(TextBlock(f_hdr, f"{prefixo}Ação {dm}:"))
                partes.append(TextBlock(f_txt, f"\n{corpo}"))
            else:
                partes.append(TextBlock(f_txt, f"{prefixo}{corpo}"))
        if partes:
            return CellRichText(partes)
    except Exception:
        pass

    linhas = []
    for dt_iso, txt_ac in blocos_acao:
        corpo = str(txt_ac or "").strip()
        if not corpo:
            continue
        if dt_iso:
            linhas.append(f"Ação {_fmt_data_eqtl_curta(dt_iso)}:\n{corpo}")
        else:
            linhas.append(corpo)
    return "\n".join(linhas)


def _estimar_altura_linha_excel(textos_larguras, min_h=28.0):
    max_linhas = 1
    for txt, col_w in textos_larguras:
        if not txt:
            continue
        s = str(txt)
        eff_w = max(12, int((col_w or 24) * 0.90))
        tot_l = 0
        for par in s.split("\n"):
            tot_l += max(1, (len(par) + eff_w - 1) // eff_w)
        if tot_l > max_linhas:
            max_linhas = tot_l
    return max(min_h, round(max_linhas * 14.5 + 8.0, 1))


def gerar_excel_resumo_conversas_eqtl(cod_projeto=None, escopo="projeto"):
    """
    Gera workbook .xlsx idêntico ao padrão visual de 'Resumo das Ações EQTL.xlsx',
    com abas 'Resumo Conversas <UF>' e 'Resumo Conversas <UF> (FISC)', blocos lado a lado
    de Levantadores (cols B:D) e Projetistas (cols F:H), cores de status no colaborador,
    justificativas cronológicas por data e ações datadas sublinhadas.
    """
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    conn = get_conn()
    cur = conn.cursor()

    if escopo == "todos" or not cod_projeto:
        projetos_alvo = ["2041", "2043", "2042"]
    else:
        projetos_alvo = [cod_projeto]

    cur.execute(
        "SELECT projeto, colaborador, data_conversa, COALESCE(anotacao, '') AS anotacao, "
        "COALESCE(acao, '') AS acao, COALESCE(grupo_eqtl, '') AS grupo_eqtl, "
        "COALESCE(frente_eqtl, 'PROD') AS frente_eqtl, COALESCE(status_cor, '') AS status_cor, id "
        "FROM conversas_kpi ORDER BY data_conversa ASC, id ASC"
    )
    todas_convs = [dict(r) for r in cur.fetchall()]

    cur.execute(
        "SELECT projeto, COALESCE(frente_eqtl, 'PROD') AS frente_eqtl, "
        "COALESCE(grupo_eqtl, 'Levantadores') AS grupo_eqtl, "
        "COALESCE(data_acao, '') AS data_acao, acao, id "
        "FROM acoes_grupo_eqtl ORDER BY CASE WHEN data_acao = '' THEN 1 ELSE 0 END ASC, data_acao ASC, id ASC"
    )
    todas_acoes_grp = [dict(r) for r in cur.fetchall()]

    cur.execute(
        "SELECT projeto, nome, disciplina, COALESCE(grupo_eqtl, '') AS grupo_eqtl, "
        "COALESCE(frente_eqtl, 'PROD') AS frente_eqtl, COALESCE(status_cor, '') AS status_cor, "
        "COALESCE(ordem_eqtl, 9999) AS ordem_eqtl "
        "FROM colaboradores"
    )
    meta_colabs = {(r["projeto"], r["nome"]): dict(r) for r in cur.fetchall()}
    conn.close()

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    f_sec = Font(name="Calibri", size=11, bold=True, color="FF0E2841")
    f_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFFFF")
    f_col = Font(name="Calibri", size=10, bold=True, color="FF333033")
    f_txt = Font(name="Calibri", size=10, bold=False, color="FF000000")

    fill_hdr = PatternFill(fill_type="solid", fgColor="FF333033")
    fill_white = PatternFill(fill_type="solid", fgColor="FFFFFFFF")
    fill_grp_row = PatternFill(fill_type="solid", fgColor="FFE6F0FA")
    fills_status = {
        "VERMELHO": PatternFill(fill_type="solid", fgColor="FFFF0000"),
        "AMARELO": PatternFill(fill_type="solid", fgColor="FFFFFF00"),
        "VERDE": PatternFill(fill_type="solid", fgColor="FF00B050"),
    }

    thin = Side(style="thin", color="FFBFBFBF")
    borda_padrao = Border(left=thin, right=thin, top=thin, bottom=thin)
    borda_acao_merge = Border(left=thin, right=thin)

    al_hdr = Alignment(horizontal="center", vertical="center", wrap_text=True)
    al_col = Alignment(horizontal="left", vertical="center", wrap_text=True)
    al_just = Alignment(horizontal="left", vertical="center", wrap_text=True)
    al_acao = Alignment(horizontal="center", vertical="top", wrap_text=True)

    abas_criadas = 0
    for frente in ("PROD", "FISC"):
        for cod in projetos_alvo:
            uf = PROJETOS_CONFIG[cod]["uf"]
            convs_f = [
                c for c in todas_convs
                if c["projeto"] == cod and (c.get("frente_eqtl") or "PROD").upper() == frente
            ]
            acoes_f = [
                a for a in todas_acoes_grp
                if a["projeto"] == cod and (a.get("frente_eqtl") or "PROD").upper() == frente
            ]

            if not convs_f and not acoes_f:
                if escopo == "todos" or cod == "2042" or frente == "FISC":
                    continue

            titulo_aba = f"Resumo Conversas {uf}" if frente == "PROD" else f"Resumo Conversas {uf} (FISC)"
            ws = wb.create_sheet(title=titulo_aba[:31])
            abas_criadas += 1

            larguras = {"A": 3.7, "B": 27.1, "C": 69.8, "D": 24.5, "E": 2.0, "F": 25.8, "G": 55.0, "H": 22.5}
            for col_l, w_val in larguras.items():
                ws.column_dimensions[col_l].width = w_val

            ws["B2"] = "Levantadores"
            ws["B2"].font = f_sec
            ws["F2"] = "Projetistas"
            ws["F2"].font = f_sec
            ws.row_dimensions[2].height = 20

            headers = [(2, "Colaborador"), (3, "Justificativa da Liderança"), (4, "Ação"),
                       (6, "Colaborador"), (7, "Justificativa da Liderança"), (8, "Ação")]
            for c_idx, h_txt in headers:
                cell = ws.cell(3, c_idx, h_txt)
                cell.font = f_hdr
                cell.fill = fill_hdr
                cell.alignment = al_hdr
                cell.border = borda_padrao
            ws.row_dimensions[3].height = 22

            grupos_dados = {}
            for grp_nome in ("Levantadores", "Projetistas"):
                por_colab = {}
                ordem_colabs = []
                for c in convs_f:
                    g_c = c.get("grupo_eqtl") or meta_colabs.get((cod, c["colaborador"]), {}).get("grupo_eqtl") or "Projetistas"
                    if g_c != grp_nome:
                        continue
                    nm = c["colaborador"]
                    if nm not in por_colab:
                        por_colab[nm] = {"itens": [], "status_cor": ""}
                        ordem_colabs.append(nm)
                    por_colab[nm]["itens"].append(c)
                    if c.get("status_cor"):
                        por_colab[nm]["status_cor"] = c["status_cor"]
                for nm in ordem_colabs:
                    if not por_colab[nm]["status_cor"]:
                        por_colab[nm]["status_cor"] = meta_colabs.get((cod, nm), {}).get("status_cor", "")
                ordem_orig_idx = {n: idx for idx, n in enumerate(ordem_colabs)}
                ordem_colabs.sort(key=lambda n: (int(meta_colabs.get((cod, n), {}).get("ordem_eqtl", 9999)), ordem_orig_idx.get(n, 9999)))

                acoes_grp = [a for a in acoes_f if a.get("grupo_eqtl") == grp_nome]
                tem_acao_ind = any(
                    str(it.get("acao") or "").strip()
                    for nm in ordem_colabs for it in por_colab[nm]["itens"]
                )
                grupos_dados[grp_nome] = {
                    "ordem": ordem_colabs,
                    "por_colab": por_colab,
                    "acoes_grp": acoes_grp,
                    "tem_acao_ind": tem_acao_ind,
                }

            linhas_lado = {}
            for grp_nome in ("Levantadores", "Projetistas"):
                gd = grupos_dados[grp_nome]
                n_rows = len(gd["ordem"])
                if gd["tem_acao_ind"] and gd["acoes_grp"]:
                    n_rows += 1
                elif n_rows == 0 and gd["acoes_grp"]:
                    n_rows = 1
                linhas_lado[grp_nome] = n_rows

            max_data_rows = max(1, linhas_lado["Levantadores"], linhas_lado["Projetistas"])
            alturas_linhas = {r_i: 26.0 for r_i in range(4, 4 + max_data_rows)}

            for grp_nome, col_n, col_j, col_a, w_j, w_a in [
                ("Levantadores", 2, 3, 4, 69.8, 24.5),
                ("Projetistas", 6, 7, 8, 55.0, 22.5),
            ]:
                gd = grupos_dados[grp_nome]
                ordem = gd["ordem"]
                por_colab = gd["por_colab"]
                acoes_grp = gd["acoes_grp"]
                tem_acao_ind = gd["tem_acao_ind"]
                col_letter_a = openpyxl.utils.get_column_letter(col_a)

                anos = {
                    int(it["data_conversa"][:4])
                    for nm in ordem for it in por_colab[nm]["itens"]
                    if len(str(it.get("data_conversa", ""))) >= 4 and str(it["data_conversa"])[:4].isdigit()
                }
                ano_ref = max(anos) if len(anos) == 1 else None

                cur_row = 4
                for nm in ordem:
                    info_c = por_colab[nm]
                    c_nm = ws.cell(cur_row, col_n, nm)
                    c_nm.font = f_col
                    c_nm.alignment = al_col
                    c_nm.border = borda_padrao
                    st_cor = info_c["status_cor"]
                    if st_cor in fills_status:
                        c_nm.fill = fills_status[st_cor]

                    linhas_j = []
                    blocos_a_ind = []
                    for it in info_c["itens"]:
                        dm = _fmt_data_eqtl_curta(it.get("data_conversa"), ano_ref=ano_ref)
                        just_t = str(it.get("anotacao") or "").strip()
                        acao_t = str(it.get("acao") or "").strip()
                        if just_t:
                            linhas_j.append(f"{dm}: {just_t}" if dm else just_t)
                        if acao_t:
                            blocos_a_ind.append((it.get("data_conversa", ""), acao_t))

                    txt_j_final = "\n".join(linhas_j)
                    c_ju = ws.cell(cur_row, col_j, txt_j_final)
                    c_ju.font = f_txt
                    c_ju.alignment = al_just
                    c_ju.border = borda_padrao
                    if frente == "PROD" and (cod == "2043" and grp_nome == "Projetistas" or (cod == "2041" and grp_nome == "Levantadores" and cur_row == 4)):
                        c_ju.fill = fill_white

                    txt_a_plain = ""
                    if tem_acao_ind:
                        c_ac = ws.cell(cur_row, col_a)
                        rt = _rich_text_acoes(blocos_a_ind, font_name="Calibri", font_size=10)
                        if rt is not None:
                            c_ac.value = rt
                        c_ac.font = f_txt
                        c_ac.alignment = al_acao
                        c_ac.border = borda_padrao
                        txt_a_plain = "\n".join(f"Ação {_fmt_data_eqtl_curta(d)}:\n{t}" for d, t in blocos_a_ind)

                    h_est = _estimar_altura_linha_excel([(txt_j_final, w_j), (txt_a_plain, w_a)], min_h=28.0)
                    if h_est > alturas_linhas[cur_row]:
                        alturas_linhas[cur_row] = h_est
                    cur_row += 1

                if acoes_grp:
                    blocos_grp = [(a.get("data_acao", ""), a.get("acao", "")) for a in acoes_grp]
                    rt_grp = _rich_text_acoes(blocos_grp, font_name="Calibri", font_size=10)
                    txt_grp_plain = "\n".join(
                        (f"Ação {_fmt_data_eqtl_curta(d)}:\n{t}" if d else t) for d, t in blocos_grp
                    )

                    if not tem_acao_ind and ordem:
                        end_merge = cur_row - 1
                        top_c = ws.cell(4, col_a)
                        if rt_grp is not None:
                            top_c.value = rt_grp
                        top_c.font = f_txt
                        top_c.alignment = al_acao
                        if frente == "PROD" and grp_nome == "Levantadores":
                            top_c.fill = fill_white
                        for r_m in range(4, end_merge + 1):
                            ws.cell(r_m, col_a).border = borda_acao_merge
                        if end_merge > 4:
                            ws.merge_cells(f"{col_letter_a}4:{col_letter_a}{end_merge}")
                        h_necessaria = _estimar_altura_linha_excel([(txt_grp_plain, w_a)], min_h=40.0)
                        h_atual_soma = sum(alturas_linhas[r_m] for r_m in range(4, end_merge + 1))
                        if h_necessaria > h_atual_soma:
                            extra_por_linha = (h_necessaria - h_atual_soma) / max(1, (end_merge - 4 + 1))
                            for r_m in range(4, end_merge + 1):
                                alturas_linhas[r_m] = round(alturas_linhas[r_m] + extra_por_linha, 1)
                    else:
                        c_gn = ws.cell(cur_row, col_n, f"Ações Gerais ({grp_nome})")
                        c_gn.font = f_col
                        c_gn.fill = fill_grp_row
                        c_gn.alignment = al_col
                        c_gn.border = borda_padrao

                        c_gj = ws.cell(cur_row, col_j, "Plano de ação consolidado da equipe por data")
                        c_gj.font = f_txt
                        c_gj.fill = fill_grp_row
                        c_gj.alignment = al_just
                        c_gj.border = borda_padrao

                        c_ga = ws.cell(cur_row, col_a)
                        if rt_grp is not None:
                            c_ga.value = rt_grp
                        c_ga.font = f_txt
                        c_ga.fill = fill_grp_row
                        c_ga.alignment = al_acao
                        c_ga.border = borda_padrao

                        h_est_g = _estimar_altura_linha_excel([(txt_grp_plain, w_a)], min_h=42.0)
                        if h_est_g > alturas_linhas[cur_row]:
                            alturas_linhas[cur_row] = h_est_g

            for r_i, h_val in alturas_linhas.items():
                ws.row_dimensions[r_i].height = h_val

    if abas_criadas == 0:
        ws = wb.create_sheet(title="Resumo Conversas")
        ws["B2"] = "Nenhum registro encontrado"

    export_dir = os.path.join(WORKSPACE_DIR, "_exports_conversas")
    os.makedirs(export_dir, exist_ok=True)
    ts = datetime.now().strftime("%Y_%m_%d_%H%M%S")
    if escopo == "todos" or not cod_projeto:
        nome_arq = f"{ts} - Resumo_Conversas_e_Acoes_EQTL_Geral.xlsx"
    else:
        uf = PROJETOS_CONFIG[cod_projeto]["uf"]
        nome_arq = f"{ts} - Resumo_Conversas_e_Acoes_{cod_projeto}_{uf}.xlsx"
    caminho_out = os.path.join(export_dir, nome_arq)
    wb.save(caminho_out)
    return caminho_out, nome_arq


@app.route("/api/projeto/<cod>/conversas/exportar_excel")
def api_exportar_conversas_projeto(cod):
    if cod not in PROJETOS_CONFIG:
        return jsonify({"ok": False, "error": "Projeto inválido"}), 404
    escopo = request.args.get("escopo", "projeto").strip().lower()
    caminho, nome = gerar_excel_resumo_conversas_eqtl(cod_projeto=cod, escopo=escopo)
    return send_file(caminho, as_attachment=True, download_name=nome)


@app.route("/api/conversas/exportar_excel_geral")
def api_exportar_conversas_geral():
    caminho, nome = gerar_excel_resumo_conversas_eqtl(cod_projeto=None, escopo="todos")
    return send_file(caminho, as_attachment=True, download_name=nome)


def _importar_planilha_conversas_eqtl(caminho_xlsx, registrado_por="Importação Excel"):
    import openpyxl

    wb = openpyxl.load_workbook(caminho_xlsx, data_only=True)
    conn = get_conn()
    cur = conn.cursor()
    agora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")

    def _cor_cell(cell):
        fl = cell.fill
        if not fl or not fl.fill_type or not fl.fgColor or fl.fgColor.type != "rgb":
            return ""
        rgb = str(fl.fgColor.rgb or "").upper()[-6:]
        if rgb in ("FF0000", "C00000", "E11D48", "DC2626"):
            return "VERMELHO"
        if rgb in ("FFFF00", "FFC000", "FACC15", "EAB308"):
            return "AMARELO"
        if rgb in ("00B050", "92D050", "00FF00", "22C55E", "2E7D32"):
            return "VERDE"
        return ""

    def _map_aba(sh_nm):
        sn = _norm_eqtl(sh_nm)
        if "resumo conversas" not in sn:
            return None, None
        frt = "FISC" if "fisc" in sn else "PROD"
        if re.search(r"\bpa\b", sn) or "para" in sn:
            return "2041", frt
        if re.search(r"\bap\b", sn) or "amapa" in sn:
            return "2042", frt
        if re.search(r"\bgo\b", sn) or "goias" in sn:
            return "2043", frt
        return None, None

    def _split_txt(text, is_action=False):
        if text is None:
            return []
        s = str(text).replace("\r\n", "\n").replace("\r", "\n").strip()
        if not s:
            return []
        if is_action:
            pat = re.compile(r"(?:^|\n)\s*(?:A[çc][ãa]o\s+)?(?P<d>\d{1,2})/(?P<m>\d{1,2})(?:/(?P<y>\d{2,4}))?\s*:\s*", re.I)
        else:
            pat = re.compile(
                r"(?:^|\n|\s*\|\s*|\.\s+)"
                r"(?P<d>\d{1,2})/(?P<m>\d{1,2})(?:/(?P<y>\d{2,4}))?"
                r"(?:\s*[:–-]\s*|\s+(?=já\s+fez\s))",
                re.I,
            )
        valid = []
        for m in pat.finditer(s):
            d, mo = int(m.group("d")), int(m.group("m"))
            yr = m.group("y")
            y = 2026 if not yr else (2000 + int(yr) if len(yr) == 2 else int(yr))
            if not (2024 <= y <= 2027):
                continue
            try:
                dt = date(y, mo, d)
            except ValueError:
                continue
            valid.append((m, dt, f"{d:02d}/{mo:02d}"))
        if not valid:
            return [("", s)]
        out = []
        lead = s[:valid[0][0].start()].strip(" |\n.")
        if lead:
            out.append(("", lead))
        raw_dts = [x[1] for x in valid]
        for i, (m, dt, raw_dm) in enumerate(valid):
            sb = m.end()
            eb = valid[i + 1][0].start() if i + 1 < len(valid) else len(s)
            body = s[sb:eb].strip()
            if i + 1 < len(valid) and valid[i + 1][0].group(0).lstrip().startswith("."):
                body = body.rstrip() + "."
            body = re.sub(r"^\.\s*", "", body)
            body = re.sub(r"\s*\|\s*$", "", body).strip()
            if not body:
                continue
            dt_u = dt
            if not is_action and i > 0 and i + 1 < len(valid):
                if raw_dts[i - 1].month == 12 and raw_dts[i + 1].month == 12 and dt.month == 2:
                    try:
                        dt_u = date(dt.year, 12, dt.day)
                        body = f"[Data grafada como {raw_dm} na planilha] " + body
                    except ValueError:
                        pass
            out.append((dt_u.strftime("%Y-%m-%d"), body))
        return out

    novas_convs = 0
    novas_acoes_grp = 0
    abas_lidas = 0
    vistas_c = {}
    vistas_a = {}

    for sh in wb.sheetnames:
        cod, frt = _map_aba(sh)
        if not cod:
            continue
        abas_lidas += 1
        ws = wb[sh]
        for grp, col_n, col_j, col_a in [("Levantadores", 2, 3, 4), ("Projetistas", 6, 7, 8)]:
            eh_mesclado_grp = any(
                rng.min_col <= col_a <= rng.max_col and rng.min_row == 4
                for rng in ws.merged_cells.ranges
            )
            colabs_validos = []
            for r in range(4, ws.max_row + 1):
                nm_raw = ws.cell(r, col_n).value
                if not nm_raw or not str(nm_raw).strip():
                    continue
                nm_str = str(nm_raw).strip()
                if nm_str.lower().startswith("ações gerais"):
                    av_g = ws.cell(r, col_a).value
                    for dt_iso, corpo in _split_txt(av_g, is_action=True):
                        bk = (cod, frt, grp, dt_iso, corpo)
                        occ = vistas_a.get(bk, 0)
                        vistas_a[bk] = occ + 1
                        ch = _hash_eqtl_key("ACAO_GRP", *bk, occ)
                        cur.execute(
                            "INSERT OR IGNORE INTO acoes_grupo_eqtl "
                            "(projeto, frente_eqtl, grupo_eqtl, data_acao, acao, registrado_por, registrado_em, editado_em, origem_chave) "
                            "VALUES (?, ?, ?, ?, ?, ?, ?, '', ?)",
                            (cod, frt, grp, dt_iso, corpo, registrado_por, agora, ch),
                        )
                        novas_acoes_grp += cur.rowcount
                    continue

                nm = _resolver_nome_colab_eqtl(cod, nm_str, cur=cur)
                cor = _cor_cell(ws.cell(r, col_n))
                colabs_validos.append((r, nm, cor))

                cur.execute(
                    "INSERT OR IGNORE INTO colaboradores (projeto, nome, telefone, funcao, disciplina, grupo_eqtl, frente_eqtl, status_cor) "
                    "VALUES (?, ?, 'Não informado', ?, ?, ?, ?, ?)",
                    (cod, nm, grp, "Fiscalização" if frt == "FISC" else "Projetos", grp, frt, cor),
                )
                if cor:
                    cur.execute(
                        "UPDATE colaboradores SET grupo_eqtl = ?, frente_eqtl = ?, status_cor = ? WHERE projeto = ? AND nome = ?",
                        (grp, frt, cor, cod, nm),
                    )

                just_ents = _split_txt(ws.cell(r, col_j).value, is_action=False)
                acao_ind_map = {}
                if not eh_mesclado_grp:
                    for dt_a, txt_a in _split_txt(ws.cell(r, col_a).value, is_action=True):
                        acao_ind_map.setdefault(dt_a, []).append(txt_a)

                for dt_iso, corpo in just_ents:
                    dt_final = dt_iso or date.today().strftime("%Y-%m-%d")
                    ac_unida = "\n".join(acao_ind_map.pop(dt_iso, []))
                    bk = (cod, frt, grp, nm, dt_iso, corpo)
                    occ = vistas_c.get(bk, 0)
                    vistas_c[bk] = occ + 1
                    ch = _hash_eqtl_key("CONV", *bk, occ)
                    cur.execute(
                        "INSERT OR IGNORE INTO conversas_kpi "
                        "(projeto, colaborador, data_conversa, anotacao, acao, grupo_eqtl, frente_eqtl, status_cor, "
                        "registrado_por, registrado_em, editado_em, origem_chave) "
                        "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, '', ?)",
                        (cod, nm, dt_final, corpo, ac_unida, grp, frt, cor, registrado_por, agora, ch),
                    )
                    novas_convs += cur.rowcount

                for dt_rem, lista_ac in acao_ind_map.items():
                    ac_unida = "\n".join(lista_ac)
                    dt_final = dt_rem or date.today().strftime("%Y-%m-%d")
                    bk = (cod, frt, grp, nm, dt_rem, "", ac_unida)
                    occ = vistas_c.get(bk, 0)
                    vistas_c[bk] = occ + 1
                    ch = _hash_eqtl_key("CONV_AC", *bk, occ)
                    cur.execute(
                        "INSERT OR IGNORE INTO conversas_kpi "
                        "(projeto, colaborador, data_conversa, anotacao, acao, grupo_eqtl, frente_eqtl, status_cor, "
                        "registrado_por, registrado_em, editado_em, origem_chave) "
                        "VALUES (?, ?, ?, '', ?, ?, ?, ?, ?, ?, '', ?)",
                        (cod, nm, dt_final, ac_unida, grp, frt, cor, registrado_por, agora, ch),
                    )
                    novas_convs += cur.rowcount

            if eh_mesclado_grp or len(colabs_validos) <= 1:
                vistos_a_txt = set()
                for r in range(4, ws.max_row + 1):
                    av = ws.cell(r, col_a).value
                    if av and str(av).strip() and str(av).strip() not in vistos_a_txt:
                        vistos_a_txt.add(str(av).strip())
                        for dt_iso, corpo in _split_txt(av, is_action=True):
                            bk = (cod, frt, grp, dt_iso, corpo)
                            occ = vistas_a.get(bk, 0)
                            vistas_a[bk] = occ + 1
                            ch = _hash_eqtl_key("ACAO_GRP", *bk, occ)
                            cur.execute(
                                "INSERT OR IGNORE INTO acoes_grupo_eqtl "
                                "(projeto, frente_eqtl, grupo_eqtl, data_acao, acao, registrado_por, registrado_em, editado_em, origem_chave) "
                                "VALUES (?, ?, ?, ?, ?, ?, ?, '', ?)",
                                (cod, frt, grp, dt_iso, corpo, registrado_por, agora, ch),
                            )
                            novas_acoes_grp += cur.rowcount

    conn.commit()
    conn.close()
    return {"ok": True, "abas_lidas": abas_lidas, "novas_conversas": novas_convs, "novas_acoes_grupo": novas_acoes_grp}


@app.route("/api/conversas/importar_excel", methods=["POST"])
def api_importar_conversas_excel():
    fs = request.files.get("arquivo")
    if not fs or not fs.filename:
        return jsonify({"ok": False, "error": "Selecione um arquivo .xlsx de Resumo das Ações."}), 400
    reg_por = str(request.form.get("registrado_por") or "Importação Excel").strip()
    imp_dir = os.path.join(WORKSPACE_DIR, "_imports_conversas")
    os.makedirs(imp_dir, exist_ok=True)
    tmp_path = os.path.join(imp_dir, f"{datetime.now().strftime('%Y%m%d_%H%M%S_%f')}_{_sanear_nome_arquivo_upload(fs.filename)}")
    try:
        fs.save(tmp_path)
        res = _importar_planilha_conversas_eqtl(tmp_path, registrado_por=reg_por)
        return jsonify(res)
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 500
    finally:
        try:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)
        except OSError:
            pass


app.view_functions["api_update_colaborador"] = _api_update_colaborador_v6
app.view_functions["api_create_conversa"] = _api_create_conversa_v6
app.view_functions["api_edit_conversa"] = _api_edit_conversa_v6

_UI_PATCH_V6_HTML = r"""
<style>
  .acao-box-card {
    margin-top: 8px;
    background: #FFFBEB;
    border: 1px solid #F59E0B;
    border-left: 4px solid #D97706;
    border-radius: 5px;
    padding: 7px 10px;
    font-size: 0.84rem;
    color: #78350F;
    white-space: pre-line;
  }
  .acao-box-title {
    font-size: 0.75rem;
    font-weight: 800;
    text-transform: uppercase;
    color: #B45309;
    text-decoration: underline;
    margin-bottom: 3px;
    display: block;
  }
  .just-box-text {
    font-size: 0.86rem;
    color: #0E2841;
    white-space: pre-line;
  }
  .eqtl-tag {
    display: inline-block;
    padding: 1px 7px;
    border-radius: 10px;
    font-size: 0.70rem;
    font-weight: 800;
    border: 1px solid #CBD5E1;
    background: #F1F5F9;
    color: #0E2841;
  }
  .eqtl-cor-VERMELHO { background: #FEE2E2; color: #991B1B; border-color: #F87171; }
  .eqtl-cor-AMARELO { background: #FEF9C3; color: #854D0E; border-color: #FACC15; }
  .eqtl-cor-VERDE { background: #DCFCE7; color: #166534; border-color: #4ADE80; }
  .grp-acoes-panel {
    margin-top: 16px;
    background: #F8FAFC;
    border: 1px solid #CBD5E1;
    border-top: 3px solid #0E2841;
    border-radius: 8px;
    padding: 12px 14px;
  }
  .conv-toolbar {
    display: flex;
    justify-content: space-between;
    align-items: center;
    flex-wrap: wrap;
    gap: 8px;
    margin-bottom: 10px;
    padding: 8px 10px;
    background: #F1F5F9;
    border: 1px solid #CBD5E1;
    border-radius: 6px;
  }
</style>
<script>
state.convFiltro = { "2041": "TODOS", "2042": "TODOS", "2043": "TODOS" };
state.editAcaoGrpId = null;

function _fmtDataBR(iso) {
  if (!iso || iso.length < 10) return iso || "Sem data";
  return `${iso.slice(8, 10)}/${iso.slice(5, 7)}/${iso.slice(0, 4)}`;
}

function _fmtDataCurtaBR(iso) {
  if (!iso || iso.length < 10) return iso || "";
  return `${iso.slice(8, 10)}/${iso.slice(5, 7)}`;
}

function _badgeStatusCorHTML(cor) {
  const c = String(cor || "").toUpperCase();
  if (c === "VERMELHO") return `<span class="eqtl-tag eqtl-cor-VERMELHO">🔴 Crítico / Demissão</span>`;
  if (c === "AMARELO") return `<span class="eqtl-tag eqtl-cor-AMARELO">🟡 Atenção</span>`;
  if (c === "VERDE") return `<span class="eqtl-tag eqtl-cor-VERDE">🟢 Meta OK</span>`;
  return "";
}

salvarFicha = async function(cod, nome) {
  await api(`/api/projeto/${cod}/colaborador`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      nome,
      telefone: (document.getElementById("f-tel") || {}).value || "",
      funcao: (document.getElementById("f-func") || {}).value || "",
      disciplina: (document.getElementById("f-disc") || {}).value || "Projetos",
      grupo_eqtl: (document.getElementById("f-grupo-eqtl") || {}).value || "",
      frente_eqtl: (document.getElementById("f-frente-eqtl") || {}).value || "PROD",
      status_cor: (document.getElementById("f-status-cor") || {}).value || ""
    })
  });
  renderAll();
};

criarConv = async function(cod, colaborador) {
  const anotacao = ((document.getElementById("new-conv-txt") || {}).value || "").trim();
  const acao = ((document.getElementById("new-conv-acao") || {}).value || "").trim();
  const data_conversa = (document.getElementById("new-conv-dt") || {}).value || "";
  const grupo_eqtl = (document.getElementById("new-conv-grupo") || {}).value || "Projetistas";
  const frente_eqtl = (document.getElementById("new-conv-frente") || {}).value || "PROD";
  const status_cor = (document.getElementById("new-conv-cor") || {}).value || "";
  const salvar_como_acao_grupo = !!((document.getElementById("new-conv-ck-grp") || {}).checked);

  if (!anotacao && !acao) {
    alert("Escreva a justificativa ou a ação a ser tomada antes de salvar.");
    return;
  }
  const res = await api(`/api/projeto/${cod}/conversas`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      colaborador,
      data_conversa,
      anotacao,
      acao,
      grupo_eqtl,
      frente_eqtl,
      status_cor,
      salvar_como_acao_grupo,
      registrado_por: (state.user && state.user.nome_completo) || "Gestor"
    })
  });
  if (!res.ok) {
    alert("Erro ao salvar registro: " + (res.error || ""));
    return;
  }
  renderAll();
};

salvarEdicaoConv = async function(id) {
  const anotacao = ((document.getElementById(`ed-txt-${id}`) || {}).value || "").trim();
  const acao = ((document.getElementById(`ed-acao-${id}`) || {}).value || "").trim();
  const data_conversa = (document.getElementById(`ed-dt-${id}`) || {}).value || "";
  const grupo_eqtl = (document.getElementById(`ed-grp-${id}`) || {}).value || "";
  const frente_eqtl = (document.getElementById(`ed-frt-${id}`) || {}).value || "PROD";
  const status_cor = (document.getElementById(`ed-cor-${id}`) || {}).value || "";
  if (!anotacao && !acao) {
    alert("Preencha a justificativa ou a ação antes de salvar.");
    return;
  }
  const res = await api(`/api/conversas/${id}`, {
    method: "PUT",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ data_conversa, anotacao, acao, grupo_eqtl, frente_eqtl, status_cor })
  });
  if (!res.ok) {
    alert("Erro ao atualizar registro: " + (res.error || ""));
    return;
  }
  state.editConvId = null;
  renderAll();
};

async function criarAcaoGrupoBtn(btn) {
  const cod = btn.getAttribute("data-cod");
  const frente_eqtl = btn.getAttribute("data-frente") || "PROD";
  const grupo_eqtl = btn.getAttribute("data-grupo") || "Levantadores";
  const data_acao = (document.getElementById("new-agrp-dt") || {}).value || "";
  const acao = ((document.getElementById("new-agrp-txt") || {}).value || "").trim();
  if (!acao) {
    alert("Descreva a ação do grupo antes de salvar.");
    return;
  }
  const res = await api(`/api/projeto/${cod}/acoes_grupo`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      frente_eqtl,
      grupo_eqtl,
      data_acao,
      acao,
      registrado_por: (state.user && state.user.nome_completo) || "Gestor"
    })
  });
  if (!res.ok) {
    alert("Erro ao salvar ação do grupo: " + (res.error || ""));
    return;
  }
  renderAll();
}

async function salvarEdicaoAcaoGrupo(id) {
  const data_acao = (document.getElementById(`ed-agrp-dt-${id}`) || {}).value || "";
  const acao = ((document.getElementById(`ed-agrp-txt-${id}`) || {}).value || "").trim();
  const frente_eqtl = (document.getElementById(`ed-agrp-frt-${id}`) || {}).value || "PROD";
  const grupo_eqtl = (document.getElementById(`ed-agrp-grp-${id}`) || {}).value || "Levantadores";
  if (!acao) {
    alert("O texto da ação não pode ficar vazio.");
    return;
  }
  const res = await api(`/api/acoes_grupo/${id}`, {
    method: "PUT",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ data_acao, acao, frente_eqtl, grupo_eqtl })
  });
  if (!res.ok) {
    alert("Erro ao atualizar ação do grupo: " + (res.error || ""));
    return;
  }
  state.editAcaoGrpId = null;
  renderAll();
}

async function excluirAcaoGrupo(id) {
  if (!confirm("Deseja realmente excluir esta ação geral do grupo?")) return;
  await api(`/api/acoes_grupo/${id}`, { method: "DELETE" });
  renderAll();
}

async function importarExcelConversas(inputEl) {
  if (!inputEl || !inputEl.files || !inputEl.files[0]) return;
  const fd = new FormData();
  fd.append("arquivo", inputEl.files[0]);
  fd.append("registrado_por", (state.user && state.user.nome_completo) || "Importação Excel");
  try {
    const res = await api("/api/conversas/importar_excel", { method: "POST", body: fd });
    if (res.ok) {
      alert(
        `✅ Importação concluída (${res.abas_lidas} aba(s) lida(s)):\n` +
        `• ${fmtInt(res.novas_conversas)} nova(s) conversa(s)/justificativa(s) registrada(s)\n` +
        `• ${fmtInt(res.novas_acoes_grupo)} nova(s) ação(ões) geral(is) de grupo registrada(s)`
      );
      renderAll();
    } else {
      alert("Erro na importação: " + (res.error || "Falha ao ler planilha"));
    }
  } catch (err) {
    alert("Erro de comunicação ao importar planilha: " + err);
  } finally {
    inputEl.value = "";
  }
}

const _origBuildPanoramaHTMLV6 = buildPanoramaHTML;
buildPanoramaHTML = function(data, isHome) {
  const baseHtml = _origBuildPanoramaHTMLV6(data, isHome);
  if (!isHome) return baseHtml;
  const barraEqtl = `
    <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px; background:#EFF6FF; border:1px solid #BFDBFE; border-radius:8px; padding:10px 14px; margin-bottom:14px;">
      <div style="font-size:0.84rem; color:#0E2841;">
        <strong>🗒️ Conversas de Liderança &amp; Plano de Ação (Padrão EQTL):</strong>
        Exporte ou importe a planilha consolidada com todas as justificativas e ações divididas por data.
      </div>
      <div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center;">
        <a class="btn btn-navy btn-sm" href="/api/conversas/exportar_excel_geral">📊 Baixar Excel Conversas &amp; Ações (PA + GO + AP)</a>
        <label class="btn btn-sm" style="cursor:pointer; margin:0;">
          📤 Importar Excel (.xlsx)
          <input type="file" accept=".xlsx,.xlsm" style="display:none;" onchange="importarExcelConversas(this)">
        </label>
      </div>
    </div>`;
  return barraEqtl + baseHtml;
};

const _origRenderTelaProjetoV4 = renderTelaProjeto;
renderTelaProjeto = async function(mc, cod) {
  const sub = state.submenu[cod] || "SEMANAL";
  if (!state.statusProjetos[cod] || sub !== "INDIVIDUAL") {
    return await _origRenderTelaProjetoV4(mc, cod);
  }

  const subBar = `
    <div class="submenu-bar">
      <button class="submenu-btn" onclick="state.submenu['${cod}']='SEMANAL'; renderAll();">📋 GESTÃO SEMANAL (PROJ. + LEV.)</button>
      <button class="submenu-btn active" onclick="state.submenu['${cod}']='INDIVIDUAL'; renderAll();">👤 APROVEITAMENTO INDIVIDUAL</button>
      <button class="submenu-btn" onclick="state.submenu['${cod}']='ACOES_GRUPO'; renderAll();">📌 AÇÕES DO GRUPO</button>
      <button class="submenu-btn" onclick="state.submenu['${cod}']='PANORAMA'; renderAll();">📊 PANORAMA GERAL DO PROJETO</button>
      <button class="submenu-btn" onclick="state.submenu['${cod}']='UPLOAD'; renderAll();">⚙️ UPLOAD, EXTRAÇÃO E BANCO DE DADOS</button>
    </div>`;

  const qs = new URLSearchParams({
    colaborador: state.indColab[cod] || "",
    tipo: state.indFiltro[cod] || "7d",
    semana: state.indSem[cod] || "",
    dia: state.indDia[cod] || "",
    sem_evol: state.indEvolSem[cod] || "",
    modo_evol: state.indEvolModo[cod] || "CONSOLIDADO"
  });
  const data = await api(`/api/projeto/${cod}/individual?${qs.toString()}`);
  if (!data.loaded) {
    mc.innerHTML = subBar + `<div class="upload-gate"><h4>Sem colaboradores cadastrados</h4><p>Importe os arquivos do projeto para visualizar o aproveitamento individual.</p></div>`;
    return;
  }

  const f = data.ficha;
  const hojeIso = new Date().toISOString().slice(0, 10);
  state.indColab[cod] = f.nome;
  if (data.evolucao_2sem && !state.indEvolSem[cod]) {
    state.indEvolSem[cod] = data.evolucao_2sem.sem_evol_sel;
  }

  const optsCol = data.colaboradores.map(c =>
    `<option value="${_escHtml(c.nome)}" ${c.nome === f.nome ? "selected" : ""}>${_escHtml(c.nome)}</option>`
  ).join("");
  const optsSem = data.semanas.map(s =>
    `<option value="${_escHtml(s.qui)}" ${s.qui === state.indSem[cod] ? "selected" : ""}>${_escHtml(s.label)}</option>`
  ).join("");

  const rowsAtv = data.atividades_periodo.length
    ? data.atividades_periodo.map(a => `
        <tr>
          <td><strong>${_escHtml(a.data)}</strong></td>
          <td style="font-weight:700; color:${a.origem === "Levantamento" ? "#0284C7" : "#1560BD"};">${_escHtml(a.origem)}</td>
          <td class="left"><span class="pill ${a.origem === "Levantamento" ? "pill-lev" : "pill-" + _escHtml(a.disciplina)}">${_escHtml(a.item)}</span> ${_escHtml(a.etapa)}</td>
          <td><strong>${fmtInt(a.projetos)}</strong></td>
          <td>${fmtInt(a.postes)}</td>
          <td>${fmtInt(a.ucs)}</td>
          <td>${fmtDec(a.km, 2)}</td>
        </tr>`).join("")
    : `<tr><td colspan="7" style="color:#64748B; padding:14px;">Nenhuma atividade registrada neste período.</td></tr>`;

  const filtroConv = state.convFiltro[cod] || "TODOS";
  const convFiltradas = (data.conversas || []).filter(cv => {
    if (filtroConv === "COM_ACAO") return !!(cv.acao && cv.acao.trim());
    if (filtroConv === "SO_JUST") return !(cv.acao && cv.acao.trim());
    return true;
  });

  const convHTML = convFiltradas.length
    ? convFiltradas.map(cv => {
        if (state.editConvId === cv.id) {
          return `
            <div class="conv-card" style="background:#EFF6FF;">
              <div style="display:grid; grid-template-columns:1fr 1fr 1fr 1fr; gap:8px; margin-bottom:8px;">
                <div><label style="font-size:0.75rem; font-weight:700;">Data</label><input id="ed-dt-${cv.id}" type="date" class="form-control" value="${_escHtml(cv.data_conversa)}"></div>
                <div><label style="font-size:0.75rem; font-weight:700;">Grupo</label>
                  <select id="ed-grp-${cv.id}" class="form-control">
                    <option value="Levantadores" ${(cv.grupo_eqtl || f.grupo_eqtl) === "Levantadores" ? "selected" : ""}>Levantadores</option>
                    <option value="Projetistas" ${(cv.grupo_eqtl || f.grupo_eqtl) === "Projetistas" ? "selected" : ""}>Projetistas</option>
                  </select>
                </div>
                <div><label style="font-size:0.75rem; font-weight:700;">Aba</label>
                  <select id="ed-frt-${cv.id}" class="form-control">
                    <option value="PROD" ${(cv.frente_eqtl || f.frente_eqtl) === "PROD" ? "selected" : ""}>Produção</option>
                    <option value="FISC" ${(cv.frente_eqtl || f.frente_eqtl) === "FISC" ? "selected" : ""}>FISC</option>
                  </select>
                </div>
                <div><label style="font-size:0.75rem; font-weight:700;">Status / Cor</label>
                  <select id="ed-cor-${cv.id}" class="form-control">
                    <option value="" ${!(cv.status_cor || f.status_cor) ? "selected" : ""}>Sem cor</option>
                    <option value="VERDE" ${(cv.status_cor || f.status_cor) === "VERDE" ? "selected" : ""}>🟢 Verde</option>
                    <option value="AMARELO" ${(cv.status_cor || f.status_cor) === "AMARELO" ? "selected" : ""}>🟡 Amarelo</option>
                    <option value="VERMELHO" ${(cv.status_cor || f.status_cor) === "VERMELHO" ? "selected" : ""}>🔴 Vermelho</option>
                  </select>
                </div>
              </div>
              <div class="form-group"><label>Justificativa da Liderança</label><textarea id="ed-txt-${cv.id}" rows="3" class="form-control">${_escHtml(cv.anotacao || "")}</textarea></div>
              <div class="form-group"><label>Ação a Ser Tomada (${_fmtDataCurtaBR(cv.data_conversa)})</label><textarea id="ed-acao-${cv.id}" rows="3" class="form-control" placeholder="Registre as ações numeradas para este dia...">${_escHtml(cv.acao || "")}</textarea></div>
              <div style="display:flex; gap:8px;">
                <button class="btn btn-primary btn-sm" onclick="salvarEdicaoConv(${cv.id})">💾 Salvar Alteração</button>
                <button class="btn btn-sm" onclick="state.editConvId=null; renderAll();">Cancelar</button>
              </div>
            </div>`;
        }
        const dtBr = _fmtDataBR(cv.data_conversa);
        const dtCurta = _fmtDataCurtaBR(cv.data_conversa);
        const tagGrp = cv.grupo_eqtl ? `<span class="eqtl-tag">${_escHtml(cv.grupo_eqtl)}</span>` : "";
        const tagFrt = `<span class="eqtl-tag">${_escHtml(cv.frente_eqtl || "PROD")}</span>`;
        const tagCor = _badgeStatusCorHTML(cv.status_cor);
        const justHtml = (cv.anotacao && cv.anotacao.trim())
          ? `<div class="just-box-text"><strong>${dtCurta}:</strong> ${_escHtml(cv.anotacao)}</div>`
          : "";
        const acaoHtml = (cv.acao && cv.acao.trim())
          ? `<div class="acao-box-card"><span class="acao-box-title">Ação ${dtCurta}:</span>${_escHtml(cv.acao)}</div>`
          : "";

        return `
          <div class="conv-card">
            <div class="conv-meta">
              <span style="display:flex; align-items:center; gap:5px; flex-wrap:wrap;">
                📅 <strong>${dtBr}</strong> ${tagGrp} ${tagFrt} ${tagCor}
                <span style="color:#64748B; font-weight:600;">• ${_escHtml(cv.registrado_em)} (${_escHtml(cv.registrado_por)})${cv.editado_em ? " • Editado" : ""}</span>
              </span>
              <span style="display:flex; gap:6px;">
                <button class="btn btn-sm" onclick="state.editConvId=${cv.id}; renderAll();">✏️ Editar</button>
                <button class="btn btn-danger btn-sm" onclick="excluirConv(${cv.id})">🗑️ Excluir</button>
              </span>
            </div>
            ${justHtml}
            ${acaoHtml}
          </div>`;
      }).join("")
    : `<div style="color:#64748B; font-style:italic; font-size:0.86rem; padding:6px 0;">Nenhum registro encontrado neste filtro para este colaborador.</div>`;

  const acoesGrpLista = data.acoes_grupo || [];
  const acoesGrpHTML = acoesGrpLista.length
    ? acoesGrpLista.map(ag => {
        if (state.editAcaoGrpId === ag.id) {
          return `
            <div class="conv-card" style="background:#EFF6FF; margin-top:6px;">
              <div style="display:grid; grid-template-columns:1fr 1fr 1fr; gap:8px; margin-bottom:8px;">
                <div><label style="font-size:0.75rem; font-weight:700;">Data da Ação (opcional)</label><input id="ed-agrp-dt-${ag.id}" type="date" class="form-control" value="${_escHtml(ag.data_acao || "")}"></div>
                <div><label style="font-size:0.75rem; font-weight:700;">Grupo</label>
                  <select id="ed-agrp-grp-${ag.id}" class="form-control">
                    <option value="Levantadores" ${ag.grupo_eqtl === "Levantadores" ? "selected" : ""}>Levantadores</option>
                    <option value="Projetistas" ${ag.grupo_eqtl === "Projetistas" ? "selected" : ""}>Projetistas</option>
                  </select>
                </div>
                <div><label style="font-size:0.75rem; font-weight:700;">Aba</label>
                  <select id="ed-agrp-frt-${ag.id}" class="form-control">
                    <option value="PROD" ${ag.frente_eqtl === "PROD" ? "selected" : ""}>Produção</option>
                    <option value="FISC" ${ag.frente_eqtl === "FISC" ? "selected" : ""}>FISC</option>
                  </select>
                </div>
              </div>
              <div class="form-group"><label>Ação Geral do Grupo</label><textarea id="ed-agrp-txt-${ag.id}" rows="3" class="form-control">${_escHtml(ag.acao || "")}</textarea></div>
              <div style="display:flex; gap:8px;">
                <button class="btn btn-primary btn-sm" onclick="salvarEdicaoAcaoGrupo(${ag.id})">💾 Salvar</button>
                <button class="btn btn-sm" onclick="state.editAcaoGrpId=null; renderAll();">Cancelar</button>
              </div>
            </div>`;
        }
        const titAcao = ag.data_acao ? `Ação ${_fmtDataCurtaBR(ag.data_acao)} (${_fmtDataBR(ag.data_acao)}):` : "Ação Geral (Sem data específica):";
        return `
          <div class="acao-box-card" style="margin-top:8px;">
            <div style="display:flex; justify-content:space-between; align-items:center; gap:8px; flex-wrap:wrap; margin-bottom:4px;">
              <span class="acao-box-title" style="margin:0;">${titAcao}</span>
              <span style="display:flex; gap:5px;">
                <button class="btn btn-sm" style="padding:2px 7px; font-size:0.72rem;" onclick="state.editAcaoGrpId=${ag.id}; renderAll();">✏️ Editar</button>
                <button class="btn btn-danger btn-sm" style="padding:2px 7px; font-size:0.72rem;" onclick="excluirAcaoGrupo(${ag.id})">🗑️ Excluir</button>
              </span>
            </div>
            <div>${_escHtml(ag.acao)}</div>
          </div>`;
      }).join("")
    : `<div style="color:#64748B; font-style:italic; font-size:0.82rem; margin-top:6px;">Nenhuma ação geral cadastrada para ${f.grupo_eqtl} (${f.frente_eqtl}).</div>`;

  const evolHTML = _buildEvolucao2SemHTML(cod, data.evolucao_2sem, data.projeto.uf);
  const fNomeEsc = _escHtml(f.nome);
  const ufProj = _escHtml(data.projeto.uf);

  mc.innerHTML = subBar + `
    <div style="display:flex; gap:14px; align-items:end; justify-content:space-between; flex-wrap:wrap; margin-bottom:12px;">
      <div style="min-width:340px;">
        <label style="font-size:0.82rem; font-weight:700; display:block; margin-bottom:4px;">Selecione o Colaborador</label>
        <select class="form-control" onchange="state.indColab['${cod}']=this.value; state.editConvId=null; renderAll();">${optsCol}</select>
      </div>
      <div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center;">
        <a class="btn btn-green btn-sm" href="/api/projeto/${cod}/conversas/exportar_excel?escopo=projeto">📥 Baixar Excel Conversas &amp; Ações (${ufProj})</a>
        <a class="btn btn-navy btn-sm" href="/api/projeto/${cod}/conversas/exportar_excel?escopo=todos">📊 Baixar Excel Geral (PA + GO + AP)</a>
        <label class="btn btn-sm" style="cursor:pointer; margin:0;">
          📤 Importar Excel (.xlsx)
          <input type="file" accept=".xlsx,.xlsm" style="display:none;" onchange="importarExcelConversas(this)">
        </label>
      </div>
    </div>

    <div class="ficha-card">
      <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px;">
        <div style="font-size:1.1rem; font-weight:800;">👤 ${fNomeEsc}</div>
        <button class="btn btn-sm" onclick="document.getElementById('box-edit-ficha').style.display = document.getElementById('box-edit-ficha').style.display==='none'?'block':'none'">✏️ Editar Ficha</button>
      </div>
      <div class="ficha-info">
        <span><strong>📞 Telefone:</strong> ${_escHtml(f.telefone)}</span>
        <span><strong>💼 Função:</strong> ${_escHtml(f.funcao)}</span>
        <span><strong>🏷️ Disciplina:</strong> <span class="pill pill-${_escHtml(f.disciplina)}">${_escHtml(f.disciplina)}</span></span>
        <span><strong>👥 Grupo EQTL:</strong> <span class="eqtl-tag">${_escHtml(f.grupo_eqtl)} (${_escHtml(f.frente_eqtl)})</span></span>
        ${f.status_cor ? `<span>${_badgeStatusCorHTML(f.status_cor)}</span>` : ""}
        <span><strong>📁 Projeto:</strong> ${_escHtml(data.projeto.nome)}</span>
      </div>
      <div id="box-edit-ficha" style="display:none; margin-top:12px; padding-top:12px; border-top:1px solid #CBD5E1;">
        <div style="display:grid; grid-template-columns:1fr 1.2fr 1fr 1fr 0.9fr 1fr auto; gap:8px; align-items:end;">
          <div><label style="font-size:0.75rem;font-weight:700;">Telefone</label><input id="f-tel" class="form-control" value="${_escHtml(f.telefone)}"></div>
          <div><label style="font-size:0.75rem;font-weight:700;">Função</label><input id="f-func" class="form-control" value="${_escHtml(f.funcao)}"></div>
          <div><label style="font-size:0.75rem;font-weight:700;">Disciplina</label>
            <select id="f-disc" class="form-control">${["Projetos","Fiscalização","Ambiental","SMC"].map(d => `<option ${d===f.disciplina?"selected":""}>${d}</option>`).join("")}</select>
          </div>
          <div><label style="font-size:0.75rem;font-weight:700;">Grupo EQTL</label>
            <select id="f-grupo-eqtl" class="form-control">
              <option value="Levantadores" ${f.grupo_eqtl==="Levantadores"?"selected":""}>Levantadores</option>
              <option value="Projetistas" ${f.grupo_eqtl==="Projetistas"?"selected":""}>Projetistas</option>
            </select>
          </div>
          <div><label style="font-size:0.75rem;font-weight:700;">Aba</label>
            <select id="f-frente-eqtl" class="form-control">
              <option value="PROD" ${f.frente_eqtl==="PROD"?"selected":""}>Produção</option>
              <option value="FISC" ${f.frente_eqtl==="FISC"?"selected":""}>FISC</option>
            </select>
          </div>
          <div><label style="font-size:0.75rem;font-weight:700;">Status / Cor</label>
            <select id="f-status-cor" class="form-control">
              <option value="" ${!f.status_cor?"selected":""}>Sem cor</option>
              <option value="VERDE" ${f.status_cor==="VERDE"?"selected":""}>🟢 Verde</option>
              <option value="AMARELO" ${f.status_cor==="AMARELO"?"selected":""}>🟡 Amarelo</option>
              <option value="VERMELHO" ${f.status_cor==="VERMELHO"?"selected":""}>🔴 Vermelho</option>
            </select>
          </div>
          <button class="btn btn-primary" data-cod="${cod}" data-colab="${fNomeEsc}" onclick="salvarFichaBtn(this)">💾 Salvar</button>
        </div>
      </div>
    </div>

    <div class="ind-bar">
      <span>${fNomeEsc}</span>
      <span>Dias c/ Produção: ${data.dias_prod} &nbsp;|&nbsp; Dias c/ Levantamento: ${data.dias_lev}</span>
    </div>
    ${buildTabelaPicos(data.picos, true)}

    ${evolHTML}

    <div class="radio-row" style="margin-top:12px;">
      <span>Filtro de Desempenho:</span>
      <label class="radio-opt"><input type="radio" name="if_${cod}" ${state.indFiltro[cod]==="7d"?"checked":""} onchange="state.indFiltro['${cod}']='7d'; renderAll();"> Últimos 7 dias</label>
      <label class="radio-opt"><input type="radio" name="if_${cod}" ${state.indFiltro[cod]==="14d"?"checked":""} onchange="state.indFiltro['${cod}']='14d'; renderAll();"> 2 Semanas (14d)</label>
      <label class="radio-opt"><input type="radio" name="if_${cod}" ${state.indFiltro[cod]==="semana"?"checked":""} onchange="state.indFiltro['${cod}']='semana'; renderAll();"> Selecionar Semana</label>
      <label class="radio-opt"><input type="radio" name="if_${cod}" ${state.indFiltro[cod]==="dia"?"checked":""} onchange="state.indFiltro['${cod}']='dia'; renderAll();"> Dia Específico</label>
      ${state.indFiltro[cod]==="semana" ? `<select class="form-control" style="width:230px;" onchange="state.indSem['${cod}']=this.value; renderAll();">${optsSem}</select>` : ""}
      ${state.indFiltro[cod]==="dia" ? `<input type="date" class="form-control" style="width:170px;" value="${_escHtml(state.indDia[cod] || hojeIso)}" onchange="state.indDia['${cod}']=this.value; renderAll();">` : ""}
      <span style="color:#1560BD; font-size:0.83rem;">📅 ${_escHtml(data.periodo_label)}</span>
    </div>

    <div class="table-wrap"><table class="afa-table">
      <thead><tr><th>Data</th><th>Origem</th><th class="left">Item / Etapa</th><th>Projetos</th><th>Postes</th><th>UCs</th><th>KM</th></tr></thead>
      <tbody>${rowsAtv}</tbody>
    </table></div>

    <div class="two-col">
      <div>
        <div class="sec-title">📝 Novo Registro de Conversa / Justificativa de KPI</div>
        <div style="display:grid; grid-template-columns:1.1fr 1fr 0.85fr 1fr; gap:8px; margin-top:8px; margin-bottom:10px;">
          <div>
            <label style="font-size:0.78rem; font-weight:700; display:block; margin-bottom:3px;">Data da Conversa</label>
            <input id="new-conv-dt" type="date" class="form-control" value="${hojeIso}">
          </div>
          <div>
            <label style="font-size:0.78rem; font-weight:700; display:block; margin-bottom:3px;">Grupo EQTL</label>
            <select id="new-conv-grupo" class="form-control">
              <option value="Levantadores" ${f.grupo_eqtl==="Levantadores"?"selected":""}>Levantadores</option>
              <option value="Projetistas" ${f.grupo_eqtl==="Projetistas"?"selected":""}>Projetistas</option>
            </select>
          </div>
          <div>
            <label style="font-size:0.78rem; font-weight:700; display:block; margin-bottom:3px;">Aba</label>
            <select id="new-conv-frente" class="form-control">
              <option value="PROD" ${f.frente_eqtl==="PROD"?"selected":""}>Produção</option>
              <option value="FISC" ${f.frente_eqtl==="FISC"?"selected":""}>FISC</option>
            </select>
          </div>
          <div>
            <label style="font-size:0.78rem; font-weight:700; display:block; margin-bottom:3px;">Status / Cor</label>
            <select id="new-conv-cor" class="form-control">
              <option value="" ${!f.status_cor?"selected":""}>Sem cor</option>
              <option value="VERDE" ${f.status_cor==="VERDE"?"selected":""}>🟢 Verde</option>
              <option value="AMARELO" ${f.status_cor==="AMARELO"?"selected":""}>🟡 Amarelo</option>
              <option value="VERMELHO" ${f.status_cor==="VERMELHO"?"selected":""}>🔴 Vermelho</option>
            </select>
          </div>
        </div>

        <div class="form-group">
          <label>Justificativa / Alinhamento (Coluna C / G)</label>
          <textarea id="new-conv-txt" rows="3" class="form-control" placeholder="Registre feedbacks, justificativas e retornos do colaborador na data selecionada..."></textarea>
        </div>

        <div class="form-group" style="background:#FFFBEB; border:1px solid #FCD34D; border-radius:6px; padding:9px 10px;">
          <label style="color:#92400E;">⚡ Ação a Ser Tomada — Respeitando o Dia de Registro (Coluna D / H)</label>
          <textarea id="new-conv-acao" rows="3" class="form-control" style="border-color:#F59E0B;" placeholder="1. Descreva as ações definidas para esta data (ex.: 1. Cobrar meta semanal... 2. Ajustar roteirização...)"></textarea>
          <label style="display:flex; align-items:center; gap:6px; margin-top:6px; font-size:0.77rem; font-weight:700; color:#78350F; cursor:pointer;">
            <input id="new-conv-ck-grp" type="checkbox" style="accent-color:#D97706;">
            Registrar também como Ação Geral do Grupo (${_escHtml(f.grupo_eqtl)} — ${_escHtml(f.frente_eqtl)}) nesta data
          </label>
        </div>

        <button class="btn btn-primary btn-full" data-cod="${cod}" data-colab="${fNomeEsc}" onclick="criarConvBtn(this)">💾 Salvar Conversa e Ação no Banco SQLite</button>

        <div class="grp-acoes-panel">
          <div style="font-size:0.88rem; font-weight:800; color:#0E2841;">
            📋 Ações Gerais do Grupo (Coluna D/H — ${ufProj} | ${_escHtml(f.frente_eqtl)} | ${_escHtml(f.grupo_eqtl)})
          </div>
          <div style="font-size:0.76rem; color:#475569; margin-top:2px;">
            Ações consolidadas por data no bloco da equipe (mescladas na coluna Ação da planilha quando não há ações individuais).
          </div>
          <div style="display:grid; grid-template-columns:155px 1fr auto; gap:8px; align-items:end; margin-top:8px;">
            <div>
              <label style="font-size:0.74rem; font-weight:700;">Data da Ação</label>
              <input id="new-agrp-dt" type="date" class="form-control" value="${hojeIso}">
            </div>
            <div>
              <label style="font-size:0.74rem; font-weight:700;">Nova Ação Geral do Grupo</label>
              <input id="new-agrp-txt" type="text" class="form-control" placeholder="Ex.: 1. Reforçar roteirização... 2. Acompanhar meta semanal...">
            </div>
            <button class="btn btn-navy btn-sm" data-cod="${cod}" data-frente="${_escHtml(f.frente_eqtl)}" data-grupo="${_escHtml(f.grupo_eqtl)}" onclick="criarAcaoGrupoBtn(this)">➕ Adicionar</button>
          </div>
          ${acoesGrpHTML}
        </div>
      </div>

      <div>
        <div class="conv-toolbar">
          <div class="sec-title" style="margin:0;">📜 Histórico de Conversas &amp; Ações (${convFiltradas.length})</div>
          <div style="display:flex; gap:6px; align-items:center; flex-wrap:wrap;">
            <select class="form-control" style="width:170px; padding:4px 8px; font-size:0.79rem;" onchange="state.convFiltro['${cod}']=this.value; renderAll();">
              <option value="TODOS" ${filtroConv==="TODOS"?"selected":""}>Todos os registros</option>
              <option value="COM_ACAO" ${filtroConv==="COM_ACAO"?"selected":""}>Com Ação definida</option>
              <option value="SO_JUST" ${filtroConv==="SO_JUST"?"selected":""}>Apenas Justificativa</option>
            </select>
          </div>
        </div>
        <div>${convHTML}</div>
      </div>
    </div>`;
};
</script>
"""



# ==============================================================================
# 9. EXTENSÃO V7 — ISOLAMENTO ESTRITO DE CONVERSAS + SUB-ABA AÇÕES DO GRUPO
#    + BASE DE DADOS RH (FUNÇÃO, TELEFONE, E-MAIL E PROJETO ESPECÍFICO)
# ==============================================================================

SEED_RH_BASE_B64 = (
    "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"
)


def _norm_space_v7(s):
    return re.sub(r"\s+", " ", str(s or "").strip())


def _norm_nome_chave_v7(s):
    return _norm_eqtl(_norm_space_v7(s))


def _norm_nome_sem_sigla_v7(s):
    """Remove prefixos de sigla de 2 a 4 letras maiúsculas (ex.: 'VRE ', 'ARCO ') apenas para conciliação."""
    raw = _norm_space_v7(s)
    limpo = re.sub(r"^[A-Z]{2,4}\s+(?=[A-ZÀ-Ý][a-zà-ÿ])", "", raw)
    return _norm_eqtl(limpo)


def _fmt_telefone_rh_v7(val):
    raw = _norm_space_v7(val)
    if not raw or raw.lower() == "nan":
        return ""
    d = re.sub(r"\D", "", raw)
    if len(d) in (12, 13) and d.startswith("55"):
        d = d[2:]
    if len(d) == 11:
        return f"({d[:2]}) {d[2:7]}-{d[7:]}"
    if len(d) == 10:
        return f"({d[:2]}) {d[2:6]}-{d[6:]}"
    return raw


def _inferir_disciplina_por_funcao_v7(funcao):
    fn = _norm_eqtl(funcao)
    if any(k in fn for k in ("meio ambiente", "ambiental", "florestal", "geograf", "biolog")):
        return "Ambiental"
    if any(k in fn for k in ("eletrotecn", "eletricista", "fiscal")):
        return "Fiscalização"
    return "Projetos"


def _extrair_codigo_projeto_cc_v7(centro_custo):
    cc = _norm_space_v7(centro_custo)
    m = re.match(r"^(\d{4})\b", cc)
    if m and m.group(1) in PROJETOS_CONFIG:
        return m.group(1)
    cc_u = cc.upper()
    if "LOTE 2" in cc_u or re.search(r"\bPA\b", cc_u) or "PARA" in _norm_eqtl(cc).upper():
        return "2041"
    if "LOTE 5" in cc_u or re.search(r"\bAP\b", cc_u) or "AMAPA" in _norm_eqtl(cc).upper():
        return "2042"
    if "LOTE 7" in cc_u or re.search(r"\bGO\b", cc_u) or "GOIAS" in _norm_eqtl(cc).upper():
        return "2043"
    return ""


def _carregar_registros_rh_excel_v7(caminho_xlsx):
    """Lê apenas campos não sensíveis da planilha RH: Nome, Função, Telefone, E-mail e Centro de Custo."""
    xls = pd.ExcelFile(caminho_xlsx)
    aba_alvo = None
    for sn in xls.sheet_names:
        if _norm_eqtl(sn) == "controle":
            aba_alvo = sn
            break
    if aba_alvo is None:
        for sn in xls.sheet_names:
            df_tst = pd.read_excel(caminho_xlsx, sheet_name=sn, nrows=5, dtype=str)
            cols_n = {_norm_eqtl(c) for c in df_tst.columns}
            if any("nome" in c for c in cols_n) and any("centro de custo" in c or "projeto" in c for c in cols_n):
                aba_alvo = sn
                break
    if aba_alvo is None:
        raise ValueError("Nenhuma aba compatível encontrada (esperada aba 'Controle' com Nome Completo e Centro de Custo).")

    df = pd.read_excel(caminho_xlsx, sheet_name=aba_alvo, dtype=str)
    mapa_cols = {_norm_eqtl(c): c for c in df.columns}

    def _achar_col(termos):
        for t in termos:
            if t in mapa_cols:
                return mapa_cols[t]
        for k, orig in mapa_cols.items():
            if any(t in k for t in termos):
                return orig
        return None

    col_nome = _achar_col(["nome completo", "colaborador", "nome"])
    col_func = _achar_col(["funcao", "cargo"])
    col_tel = _achar_col(["telefone", "celular", "fone"])
    col_email = _achar_col(["e-mail", "email"])
    col_cc = _achar_col(["centro de custo", "projeto especifico", "projeto"])
    col_desl = _achar_col(["data de desligamento", "desligamento"])

    if not col_nome or not col_cc:
        raise ValueError("A planilha precisa conter ao menos as colunas 'Nome Completo' e 'Centro de Custo'.")

    registros = []
    nao_mapeados = 0
    for _, r in df.iterrows():
        cc = _norm_space_v7(r.get(col_cc, ""))
        if not cc or cc.lower() == "nan":
            nao_mapeados += 1
            continue
        cod = _extrair_codigo_projeto_cc_v7(cc)
        if not cod:
            nao_mapeados += 1
            continue
        nome = _norm_space_v7(r.get(col_nome, ""))
        if not nome or nome.lower() == "nan":
            continue
        funcao = _norm_space_v7(r.get(col_func, "")) if col_func else ""
        if funcao.lower() == "nan":
            funcao = ""
        tel = _fmt_telefone_rh_v7(r.get(col_tel, "")) if col_tel else ""
        email = _norm_space_v7(r.get(col_email, "")).lower() if col_email else ""
        if email == "nan":
            email = ""
        desl = _norm_space_v7(r.get(col_desl, "")) if col_desl else ""
        ativo = 0 if (desl and desl.lower() != "nan") else 1
        registros.append({
            "projeto": cod,
            "nome": nome,
            "funcao": funcao,
            "telefone": tel,
            "email": email,
            "projeto_especifico": cc,
            "ativo": ativo,
        })

    return aba_alvo, registros, nao_mapeados


def _aplicar_lote_rh_v7(cur, registros, sobrescrever_preenchidos=True):
    """
    Concilia e aplica registros RH (função, telefone, e-mail e projeto específico) na tabela colaboradores,
    preservando disciplina, grupo_eqtl, frente_eqtl, status_cor e ordem_eqtl já existentes.
    Em caso de nome duplicado na entrada, prioriza o registro ativo.
    """
    dedup = {}
    for rec in registros:
        cod = rec.get("projeto", "")
        if cod not in PROJETOS_CONFIG:
            continue
        chave = (cod, _norm_nome_chave_v7(rec.get("nome", "")))
        if not chave[1]:
            continue
        prev = dedup.get(chave)
        if prev is None or (rec.get("ativo", 1) > prev.get("ativo", 1)):
            dedup[chave] = rec

    cur.execute(
        "SELECT projeto, nome, telefone, funcao, disciplina, "
        "COALESCE(email, '') AS email, COALESCE(projeto_especifico, '') AS projeto_especifico "
        "FROM colaboradores"
    )
    existentes_exact = {}
    existentes_sem_sigla = {}
    for row in cur.fetchall():
        cod_e, nm_e = row[0], row[1]
        k_ex = (cod_e, _norm_nome_chave_v7(nm_e))
        existentes_exact[k_ex] = nm_e
        k_ss = (cod_e, _norm_nome_sem_sigla_v7(nm_e))
        existentes_sem_sigla.setdefault(k_ss, []).append(nm_e)

    atualizados = 0
    inseridos = 0
    por_projeto = {"2041": 0, "2042": 0, "2043": 0}

    for rec in dedup.values():
        cod = rec["projeto"]
        nome_rh = _norm_space_v7(rec.get("nome", ""))
        tel = _fmt_telefone_rh_v7(rec.get("telefone", ""))
        func = _norm_space_v7(rec.get("funcao", ""))
        email = _norm_space_v7(rec.get("email", "")).lower()
        proj_esp = _norm_space_v7(rec.get("projeto_especifico", ""))
        por_projeto[cod] = por_projeto.get(cod, 0) + 1

        k_ex = (cod, _norm_nome_chave_v7(nome_rh))
        nome_alvo = existentes_exact.get(k_ex)
        if not nome_alvo:
            k_ss = (cod, _norm_nome_sem_sigla_v7(nome_rh))
            cands = existentes_sem_sigla.get(k_ss, [])
            if len(cands) == 1:
                nome_alvo = cands[0]

        if nome_alvo:
            if sobrescrever_preenchidos:
                cur.execute(
                    """
                    UPDATE colaboradores SET
                        telefone = CASE WHEN ? <> '' THEN ? ELSE telefone END,
                        funcao = CASE WHEN ? <> '' THEN ? ELSE funcao END,
                        email = CASE WHEN ? <> '' THEN ? ELSE email END,
                        projeto_especifico = CASE WHEN ? <> '' THEN ? ELSE projeto_especifico END
                    WHERE projeto = ? AND nome = ?
                    """,
                    (tel, tel, func, func, email, email, proj_esp, proj_esp, cod, nome_alvo),
                )
            else:
                cur.execute(
                    """
                    UPDATE colaboradores SET
                        telefone = CASE WHEN (telefone = '' OR telefone = 'Não informado') AND ? <> '' THEN ? ELSE telefone END,
                        funcao = CASE WHEN (funcao = '' OR funcao IN ('Não informada','Quadro Oficial','Colaborador','Levantadores','Projetistas')) AND ? <> '' THEN ? ELSE funcao END,
                        email = CASE WHEN COALESCE(email, '') = '' AND ? <> '' THEN ? ELSE email END,
                        projeto_especifico = CASE WHEN COALESCE(projeto_especifico, '') = '' AND ? <> '' THEN ? ELSE projeto_especifico END
                    WHERE projeto = ? AND nome = ?
                    """,
                    (tel, tel, func, func, email, email, proj_esp, proj_esp, cod, nome_alvo),
                )
            atualizados += 1
        else:
            disc = _inferir_disciplina_por_funcao_v7(func)
            frente_def = "FISC" if disc == "Fiscalização" else "PROD"
            cur.execute(
                """
                INSERT OR IGNORE INTO colaboradores
                    (projeto, nome, telefone, funcao, disciplina, email, projeto_especifico, grupo_eqtl, frente_eqtl, status_cor, ordem_eqtl)
                VALUES (?, ?, ?, ?, ?, ?, ?, '', ?, '', 9999)
                """,
                (cod, nome_rh, tel or "Não informado", func or "Não informada", disc, email, proj_esp, frente_def),
            )
            existentes_exact[k_ex] = nome_rh
            k_ss = (cod, _norm_nome_sem_sigla_v7(nome_rh))
            existentes_sem_sigla.setdefault(k_ss, []).append(nome_rh)
            inseridos += 1

    return {
        "total_lidos": len(dedup),
        "atualizados": atualizados,
        "inseridos": inseridos,
        "por_projeto": por_projeto,
    }


def _aplicar_seed_rh_v7(cur):
    registros = json.loads(zlib.decompress(base64.b64decode(SEED_RH_BASE_B64)).decode("utf-8"))
    return _aplicar_lote_rh_v7(cur, registros, sobrescrever_preenchidos=True)


_orig_init_db_v6 = init_db


def _init_db_v7():
    _orig_init_db_v6()
    conn = get_conn()
    cur = conn.cursor()
    _garantir_coluna_sqlite(cur, "colaboradores", "email", "TEXT NOT NULL DEFAULT ''")
    _garantir_coluna_sqlite(cur, "colaboradores", "projeto_especifico", "TEXT NOT NULL DEFAULT ''")

    cur.execute("SELECT valor FROM meta_sistema WHERE chave = 'seed_rh_controle_v7'")
    if not cur.fetchone():
        try:
            res_rh = _aplicar_seed_rh_v7(cur)
            cur.execute(
                "INSERT OR REPLACE INTO meta_sistema (chave, valor) VALUES ('seed_rh_controle_v7', ?)",
                (f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S')} | {json.dumps(res_rh, ensure_ascii=False)}",),
            )
            print(
                f"[RH V7] Base RH carregada: {res_rh['total_lidos']} registros "
                f"({res_rh['atualizados']} atualizados, {res_rh['inseridos']} inseridos) "
                f"PA={res_rh['por_projeto'].get('2041', 0)} AP={res_rh['por_projeto'].get('2042', 0)} GO={res_rh['por_projeto'].get('2043', 0)}",
                flush=True,
            )
        except Exception as exc_rh:
            print(f"[AVISO SEED RH V7] {exc_rh}", flush=True)

    conn.commit()
    conn.close()


init_db = _init_db_v7


def listar_colaboradores_projeto(cod_projeto: str) -> list:
    conn = get_conn()
    cur = conn.cursor()
    cur.execute(
        "SELECT nome, telefone, funcao, disciplina, "
        "COALESCE(email, '') AS email, "
        "COALESCE(projeto_especifico, '') AS projeto_especifico, "
        "COALESCE(grupo_eqtl, '') AS grupo_eqtl, "
        "COALESCE(frente_eqtl, 'PROD') AS frente_eqtl, "
        "COALESCE(status_cor, '') AS status_cor "
        "FROM colaboradores WHERE projeto = ? ORDER BY nome ASC",
        (cod_projeto,),
    )
    rows = [dict(r) for r in cur.fetchall()]
    conn.close()
    return rows


def montar_aproveitamento_individual_v7(cod_projeto: str, colaborador: str = None, tipo_filtro: str = "7d",
                                        semana_qui: str = None, dia_especifico: str = None,
                                        sem_evol: str = None, modo_evol: str = "CONSOLIDADO"):
    res = montar_aproveitamento_individual_v4(
        cod_projeto,
        colaborador=colaborador,
        tipo_filtro=tipo_filtro,
        semana_qui=semana_qui,
        dia_especifico=dia_especifico,
        sem_evol=sem_evol,
        modo_evol=modo_evol,
    )
    if not res.get("loaded"):
        return res

    colab_sel = _norm_space_v7(res["ficha"]["nome"])
    colab_sel_key = colab_sel.lower()

    conn = get_conn()
    cur = conn.cursor()

    cur.execute(
        "SELECT nome, telefone, funcao, disciplina, "
        "COALESCE(email, '') AS email, "
        "COALESCE(projeto_especifico, '') AS projeto_especifico, "
        "COALESCE(grupo_eqtl, '') AS grupo_eqtl, "
        "COALESCE(frente_eqtl, 'PROD') AS frente_eqtl, "
        "COALESCE(status_cor, '') AS status_cor "
        "FROM colaboradores WHERE projeto = ? ORDER BY nome ASC",
        (cod_projeto,),
    )
    colabs_v7 = [dict(r) for r in cur.fetchall()]
    if colabs_v7:
        res["colaboradores"] = colabs_v7
        ficha_db = next(
            (c for c in colabs_v7 if _norm_space_v7(c["nome"]).lower() == colab_sel_key),
            None,
        )
        if ficha_db:
            for k in ("telefone", "funcao", "disciplina", "email", "projeto_especifico", "status_cor"):
                res["ficha"][k] = ficha_db.get(k, res["ficha"].get(k, ""))
            if ficha_db.get("grupo_eqtl") in ("Levantadores", "Projetistas"):
                res["ficha"]["grupo_eqtl"] = ficha_db["grupo_eqtl"]
            if ficha_db.get("frente_eqtl") in ("PROD", "FISC"):
                res["ficha"]["frente_eqtl"] = ficha_db["frente_eqtl"]

    res["ficha"]["email"] = res["ficha"].get("email") or ""
    res["ficha"]["projeto_especifico"] = res["ficha"].get("projeto_especifico") or ""

    # Consulta ESTRITA das conversas SOMENTE do colaborador selecionado
    cur.execute(
        "SELECT id, colaborador, data_conversa, COALESCE(anotacao, '') AS anotacao, "
        "COALESCE(acao, '') AS acao, "
        "COALESCE(grupo_eqtl, '') AS grupo_eqtl, "
        "COALESCE(frente_eqtl, 'PROD') AS frente_eqtl, "
        "COALESCE(status_cor, '') AS status_cor, "
        "registrado_por, registrado_em, COALESCE(editado_em, '') AS editado_em "
        "FROM conversas_kpi "
        "WHERE projeto = ? AND LOWER(TRIM(colaborador)) = LOWER(TRIM(?)) "
        "ORDER BY data_conversa DESC, id DESC",
        (cod_projeto, colab_sel),
    )
    conversas_exatas = [
        dict(r) for r in cur.fetchall()
        if _norm_space_v7(r["colaborador"]).lower() == colab_sel_key
    ]
    res["conversas"] = conversas_exatas

    # Apenas contagem para badge da sub-aba separada (não envia ações de grupo para a tela individual)
    cur.execute("SELECT COUNT(1) FROM acoes_grupo_eqtl WHERE projeto = ?", (cod_projeto,))
    res["acoes_grupo_total"] = int(cur.fetchone()[0])
    res["acoes_grupo"] = []
    res["acoes_grupo_projeto"] = []

    conn.close()
    return res


def _api_individual_v7(cod):
    if cod not in PROJETOS_CONFIG:
        return jsonify({"ok": False}), 404
    colab = request.args.get("colaborador") or None
    tipo = request.args.get("tipo") or "7d"
    sem = request.args.get("semana") or None
    dia = request.args.get("dia") or None
    sem_evol = request.args.get("sem_evol") or None
    modo_evol = request.args.get("modo_evol") or "CONSOLIDADO"
    return jsonify(montar_aproveitamento_individual_v7(
        cod,
        colaborador=colab,
        tipo_filtro=tipo,
        semana_qui=sem,
        dia_especifico=dia,
        sem_evol=sem_evol,
        modo_evol=modo_evol,
    ))


def _api_update_colaborador_v7(cod):
    if cod not in PROJETOS_CONFIG:
        return jsonify({"ok": False, "error": "Projeto inválido"}), 404
    body = request.get_json(force=True)
    nome = _norm_space_v7(body.get("nome"))
    if not nome:
        return jsonify({"ok": False, "error": "Colaborador obrigatório"}), 400
    tel = _fmt_telefone_rh_v7(body.get("telefone")) or _norm_space_v7(body.get("telefone"))
    func = _norm_space_v7(body.get("funcao"))
    email = _norm_space_v7(body.get("email")).lower()
    proj_esp = _norm_space_v7(body.get("projeto_especifico"))
    disc = _norm_space_v7(body.get("disciplina")) or "Projetos"
    grp = _normalizar_grupo_eqtl(body.get("grupo_eqtl"))
    frt = _normalizar_frente_eqtl(body.get("frente_eqtl") or ("FISC" if disc == "Fiscalização" else "PROD"))
    cor = _normalizar_status_cor(body.get("status_cor"))

    conn = get_conn()
    cur = conn.cursor()
    cur.execute(
        """
        INSERT INTO colaboradores
            (projeto, nome, telefone, funcao, disciplina, email, projeto_especifico, grupo_eqtl, frente_eqtl, status_cor)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT(projeto, nome) DO UPDATE SET
            telefone = excluded.telefone,
            funcao = excluded.funcao,
            disciplina = excluded.disciplina,
            email = excluded.email,
            projeto_especifico = excluded.projeto_especifico,
            grupo_eqtl = CASE WHEN excluded.grupo_eqtl <> '' THEN excluded.grupo_eqtl ELSE colaboradores.grupo_eqtl END,
            frente_eqtl = CASE WHEN excluded.frente_eqtl <> '' THEN excluded.frente_eqtl ELSE colaboradores.frente_eqtl END,
            status_cor = excluded.status_cor
        """,
        (cod, nome, tel, func, disc, email, proj_esp, grp, frt, cor),
    )
    conn.commit()
    conn.close()
    return jsonify({"ok": True})


@app.route("/api/projeto/<cod>/acoes_grupo", methods=["GET"])
def api_listar_acoes_grupo_v7(cod):
    if cod not in PROJETOS_CONFIG:
        return jsonify({"ok": False, "error": "Projeto inválido"}), 404
    conn = get_conn()
    cur = conn.cursor()
    cur.execute(
        "SELECT id, projeto, COALESCE(frente_eqtl, 'PROD') AS frente_eqtl, "
        "COALESCE(grupo_eqtl, 'Levantadores') AS grupo_eqtl, "
        "COALESCE(data_acao, '') AS data_acao, acao, "
        "registrado_por, registrado_em, COALESCE(editado_em, '') AS editado_em "
        "FROM acoes_grupo_eqtl WHERE projeto = ? "
        "ORDER BY CASE WHEN data_acao = '' THEN 1 ELSE 0 END ASC, data_acao DESC, id DESC",
        (cod,),
    )
    acoes = [dict(r) for r in cur.fetchall()]
    conn.close()

    contagem = {
        "PROD|Levantadores": 0,
        "PROD|Projetistas": 0,
        "FISC|Levantadores": 0,
        "FISC|Projetistas": 0,
    }
    for a in acoes:
        ch = f"{a['frente_eqtl']}|{a['grupo_eqtl']}"
        contagem[ch] = contagem.get(ch, 0) + 1

    return jsonify({
        "ok": True,
        "projeto": PROJETOS_CONFIG[cod],
        "acoes_grupo": acoes,
        "resumo": {"total": len(acoes), "por_frente_grupo": contagem},
    })


@app.route("/api/colaboradores/importar_rh", methods=["POST"])
def api_importar_rh_v7():
    fs = request.files.get("arquivo")
    if not fs or not fs.filename:
        return jsonify({"ok": False, "error": "Selecione um arquivo .xlsx da Base de Dados RH."}), 400
    imp_dir = os.path.join(WORKSPACE_DIR, "_imports_rh")
    os.makedirs(imp_dir, exist_ok=True)
    tmp_path = os.path.join(imp_dir, f"{datetime.now().strftime('%Y%m%d_%H%M%S_%f')}_{_sanear_nome_arquivo_upload(fs.filename)}")
    try:
        fs.save(tmp_path)
        aba_lida, registros, nao_mapeados = _carregar_registros_rh_excel_v7(tmp_path)
        conn = get_conn()
        cur = conn.cursor()
        _garantir_coluna_sqlite(cur, "colaboradores", "email", "TEXT NOT NULL DEFAULT ''")
        _garantir_coluna_sqlite(cur, "colaboradores", "projeto_especifico", "TEXT NOT NULL DEFAULT ''")
        res = _aplicar_lote_rh_v7(cur, registros, sobrescrever_preenchidos=True)
        cur.execute(
            "INSERT OR REPLACE INTO meta_sistema (chave, valor) VALUES ('seed_rh_controle_v7', ?)",
            (f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S')} | import:{fs.filename}",),
        )
        conn.commit()
        conn.close()
        return jsonify({
            "ok": True,
            "aba_lida": aba_lida,
            "nao_mapeados": nao_mapeados,
            **res,
        })
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 500
    finally:
        try:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)
        except OSError:
            pass


app.view_functions["api_individual"] = _api_individual_v7
app.view_functions["api_update_colaborador"] = _api_update_colaborador_v7


_UI_PATCH_V7_HTML = r"""
<style>
  .ficha-grid-v7 {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(230px, 1fr));
    gap: 8px 18px;
    margin-top: 8px;
    font-size: 0.86rem;
  }
  .ficha-grid-v7 .f-item {
    display: flex;
    align-items: center;
    gap: 6px;
    flex-wrap: wrap;
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 6px;
    padding: 6px 10px;
  }
  .ficha-grid-v7 a { color: #1560BD; text-decoration: none; font-weight: 600; }
  .ficha-grid-v7 a:hover { text-decoration: underline; }
  .proj-esp-badge {
    display: inline-block;
    background: #EFF6FF;
    color: #0E2841;
    border: 1px solid #BFDBFE;
    border-radius: 6px;
    padding: 1px 8px;
    font-size: 0.78rem;
    font-weight: 700;
  }
  .ag-kpi-grid {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(150px, 1fr));
    gap: 10px;
    margin-bottom: 14px;
  }
  .ag-kpi-card {
    background: #F8FAFC;
    border: 1px solid #CBD5E1;
    border-top: 3px solid #0E2841;
    border-radius: 8px;
    padding: 10px 12px;
    cursor: pointer;
    transition: all 0.15s ease;
    text-align: left;
  }
  .ag-kpi-card:hover { background: #EFF6FF; border-color: #1560BD; }
  .ag-kpi-card.active { background: #EFF6FF; border-color: #1560BD; border-top-color: #1560BD; box-shadow: 0 0 0 2px rgba(21,96,189,0.14); }
  .ag-kpi-lbl { font-size: 0.72rem; font-weight: 800; color: #475569; text-transform: uppercase; }
  .ag-kpi-num { font-size: 1.35rem; font-weight: 800; color: #0E2841; margin-top: 2px; }
  .ag-panel-card {
    background: #F8FAFC;
    border: 1px solid #CBD5E1;
    border-top: 3px solid #0E2841;
    border-radius: 8px;
    padding: 14px 16px;
  }
  .info-isolamento-v7 {
    margin-top: 10px;
    background: #EFF6FF;
    border: 1px solid #BFDBFE;
    border-radius: 6px;
    padding: 8px 11px;
    font-size: 0.78rem;
    color: #1E3A5F;
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    flex-wrap: wrap;
  }
  .colab-picker-v7 {
    display: flex;
    gap: 10px;
    align-items: end;
    flex-wrap: wrap;
  }
  .btn-tab-badge {
    display: inline-block;
    background: #D97706;
    color: #fff;
    border-radius: 10px;
    padding: 0 6px;
    font-size: 0.70rem;
    font-weight: 800;
    margin-left: 4px;
  }
</style>
<script>
state.agFiltroFrente = { "2041": "TODAS", "2042": "TODAS", "2043": "TODAS" };
state.agFiltroGrupo = { "2041": "TODOS", "2042": "TODOS", "2043": "TODOS" };
state.agFiltroBusca = { "2041": "", "2042": "", "2043": "" };
state.colabBusca = { "2041": "", "2042": "", "2043": "" };

function _normJsV7(s) {
  return String(s || "").normalize("NFKD").replace(/[\u0300-\u036f]/g, "").replace(/\s+/g, " ").trim().toLowerCase();
}

function _buildSubBarV7(cod, activeSub, agCount) {
  const badge = (typeof agCount === "number" && agCount > 0)
    ? ` <span class="btn-tab-badge">${agCount}</span>`
    : "";
  return `
    <div class="submenu-bar">
      <button class="submenu-btn ${activeSub === "SEMANAL" ? "active" : ""}" onclick="state.submenu['${cod}']='SEMANAL'; renderAll();">📋 GESTÃO SEMANAL (PROJ. + LEV.)</button>
      <button class="submenu-btn ${activeSub === "INDIVIDUAL" ? "active" : ""}" onclick="state.submenu['${cod}']='INDIVIDUAL'; renderAll();">👤 APROVEITAMENTO INDIVIDUAL</button>
      <button class="submenu-btn ${activeSub === "ACOES_GRUPO" ? "active" : ""}" onclick="state.submenu['${cod}']='ACOES_GRUPO'; renderAll();">📌 AÇÕES DO GRUPO${badge}</button>
      <button class="submenu-btn ${activeSub === "PANORAMA" ? "active" : ""}" onclick="state.submenu['${cod}']='PANORAMA'; renderAll();">📊 PANORAMA GERAL DO PROJETO</button>
      <button class="submenu-btn ${activeSub === "UPLOAD" ? "active" : ""}" onclick="state.submenu['${cod}']='UPLOAD'; renderAll();">⚙️ UPLOAD, EXTRAÇÃO E BANCO DE DADOS</button>
    </div>`;
}

async function importarBaseRH(inputEl) {
  if (!inputEl || !inputEl.files || !inputEl.files[0]) return;
  const fd = new FormData();
  fd.append("arquivo", inputEl.files[0]);
  try {
    const res = await api("/api/colaboradores/importar_rh", { method: "POST", body: fd });
    if (res.ok) {
      const pp = res.por_projeto || {};
      alert(
        `✅ Base de Dados RH importada (aba: ${res.aba_lida}):\n` +
        `• ${fmtInt(res.total_lidos)} colaborador(es) lido(s) (PA: ${fmtInt(pp["2041"] || 0)} | AP: ${fmtInt(pp["2042"] || 0)} | GO: ${fmtInt(pp["2043"] || 0)})\n` +
        `• ${fmtInt(res.atualizados)} atualizado(s) (função, telefone, e-mail e projeto específico)\n` +
        `• ${fmtInt(res.inseridos)} novo(s) inserido(s)` +
        (res.nao_mapeados ? `\n• ${fmtInt(res.nao_mapeados)} linha(s) sem projeto mapeável ignorada(s)` : "")
      );
      renderAll();
    } else {
      alert("Erro ao importar Base RH: " + (res.error || "Falha ao ler planilha"));
    }
  } catch (err) {
    alert("Erro de comunicação ao importar Base RH: " + err);
  } finally {
    inputEl.value = "";
  }
}

salvarFicha = async function(cod, nome) {
  const res = await api(`/api/projeto/${cod}/colaborador`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      nome,
      telefone: (document.getElementById("f-tel") || {}).value || "",
      email: (document.getElementById("f-email") || {}).value || "",
      funcao: (document.getElementById("f-func") || {}).value || "",
      projeto_especifico: (document.getElementById("f-proj-esp") || {}).value || "",
      disciplina: (document.getElementById("f-disc") || {}).value || "Projetos",
      grupo_eqtl: (document.getElementById("f-grupo-eqtl") || {}).value || "",
      frente_eqtl: (document.getElementById("f-frente-eqtl") || {}).value || "PROD",
      status_cor: (document.getElementById("f-status-cor") || {}).value || ""
    })
  });
  if (res && !res.ok) {
    alert("Erro ao salvar ficha: " + (res.error || ""));
    return;
  }
  renderAll();
};

criarConv = async function(cod, colaborador) {
  const anotacao = ((document.getElementById("new-conv-txt") || {}).value || "").trim();
  const acao = ((document.getElementById("new-conv-acao") || {}).value || "").trim();
  const data_conversa = (document.getElementById("new-conv-dt") || {}).value || "";
  const grupo_eqtl = (document.getElementById("new-conv-grupo") || {}).value || "Projetistas";
  const frente_eqtl = (document.getElementById("new-conv-frente") || {}).value || "PROD";
  const status_cor = (document.getElementById("new-conv-cor") || {}).value || "";

  if (!anotacao && !acao) {
    alert("Escreva a justificativa ou a ação a ser tomada antes de salvar.");
    return;
  }
  const res = await api(`/api/projeto/${cod}/conversas`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      colaborador,
      data_conversa,
      anotacao,
      acao,
      grupo_eqtl,
      frente_eqtl,
      status_cor,
      salvar_como_acao_grupo: false,
      registrado_por: (state.user && state.user.nome_completo) || "Gestor"
    })
  });
  if (!res.ok) {
    alert("Erro ao salvar registro: " + (res.error || ""));
    return;
  }
  renderAll();
};

async function criarAcaoGrupoTabBtn(btn) {
  const cod = btn.getAttribute("data-cod");
  const data_acao = (document.getElementById("new-agrp-dt") || {}).value || "";
  const frente_eqtl = (document.getElementById("new-agrp-frt") || {}).value || "PROD";
  const grupo_eqtl = (document.getElementById("new-agrp-grp") || {}).value || "Projetistas";
  const acao = ((document.getElementById("new-agrp-txt") || {}).value || "").trim();
  if (!acao) {
    alert("Descreva a ação do grupo antes de salvar.");
    return;
  }
  const res = await api(`/api/projeto/${cod}/acoes_grupo`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      frente_eqtl,
      grupo_eqtl,
      data_acao,
      acao,
      registrado_por: (state.user && state.user.nome_completo) || "Gestor"
    })
  });
  if (!res.ok) {
    alert("Erro ao salvar ação do grupo: " + (res.error || ""));
    return;
  }
  renderAll();
}

function filtrarAcaoGrupoCard(cod, frt, grp) {
  state.agFiltroFrente[cod] = frt;
  state.agFiltroGrupo[cod] = grp;
  state.editAcaoGrpId = null;
  renderAll();
}

function filtrarColabDropdownV7(cod, termo) {
  state.colabBusca[cod] = termo;
  const sel = document.getElementById(`sel-colab-${cod}`);
  if (!sel || !window._colabsCacheV7 || !window._colabsCacheV7[cod]) return;
  const t = _normJsV7(termo);
  const atual = state.indColab[cod] || "";
  const lista = window._colabsCacheV7[cod].filter(c => {
    if (!t) return true;
    if (c.nome === atual) return true;
    const alvo = _normJsV7(`${c.nome} ${c.funcao || ""} ${c.email || ""} ${c.projeto_especifico || ""}`);
    return alvo.includes(t);
  });
  sel.innerHTML = lista.length
    ? lista.map(c => `<option value="${_escHtml(c.nome)}" ${c.nome === atual ? "selected" : ""}>${_escHtml(c.nome)}</option>`).join("")
    : `<option value="">Nenhum colaborador encontrado</option>`;
  const cntEl = document.getElementById(`lbl-colab-cnt-${cod}`);
  if (cntEl) cntEl.textContent = `${lista.length} de ${window._colabsCacheV7[cod].length}`;
}

const _origBuildPanoramaHTMLV7 = buildPanoramaHTML;
buildPanoramaHTML = function(data, isHome) {
  let html = _origBuildPanoramaHTMLV7(data, isHome);
  if (!isHome) return html;
  const btnRh = `<label class="btn btn-sm" style="cursor:pointer; margin:0; background:#F8FAFC;">👥 Importar Base RH (.xlsx)<input type="file" accept=".xlsx,.xlsm" style="display:none;" onchange="importarBaseRH(this)"></label>`;
  const anchor = `onchange="importarExcelConversas(this)">\n        </label>`;
  if (html.includes(anchor)) {
    html = html.replace(anchor, anchor + "\n        " + btnRh);
  }
  return html;
};

async function renderAcoesGrupoTabV7(mc, cod) {
  const data = await api(`/api/projeto/${cod}/acoes_grupo`);
  if (!data || !data.ok) {
    mc.innerHTML = _buildSubBarV7(cod, "ACOES_GRUPO", 0) + `<div class="upload-gate"><h4>Erro ao carregar ações do grupo</h4></div>`;
    return;
  }

  const ufProj = _escHtml(data.projeto.uf);
  const todas = data.acoes_grupo || [];
  const resMap = (data.resumo && data.resumo.por_frente_grupo) || {};
  const subBar = _buildSubBarV7(cod, "ACOES_GRUPO", todas.length);

  const fFrt = state.agFiltroFrente[cod] || "TODAS";
  const fGrp = state.agFiltroGrupo[cod] || "TODOS";
  const fBusca = state.agFiltroBusca[cod] || "";
  const buscaNorm = _normJsV7(fBusca);

  const filtradas = todas.filter(ag => {
    if (fFrt !== "TODAS" && ag.frente_eqtl !== fFrt) return false;
    if (fGrp !== "TODOS" && ag.grupo_eqtl !== fGrp) return false;
    if (buscaNorm) {
      const alvo = _normJsV7(`${ag.acao} ${ag.data_acao} ${ag.registrado_por} ${ag.frente_eqtl} ${ag.grupo_eqtl}`);
      if (!alvo.includes(buscaNorm)) return false;
    }
    return true;
  });

  const hojeIso = new Date().toISOString().slice(0, 10);
  const defFrt = fFrt !== "TODAS" ? fFrt : "PROD";
  const defGrp = fGrp !== "TODOS" ? fGrp : "Projetistas";

  const cardsHTML = filtradas.length
    ? filtradas.map(ag => {
        if (state.editAcaoGrpId === ag.id) {
          return `
            <div class="conv-card" style="background:#EFF6FF; margin-top:8px;">
              <div style="display:grid; grid-template-columns:1fr 1fr 1fr; gap:8px; margin-bottom:8px;">
                <div><label style="font-size:0.75rem; font-weight:700;">Data da Ação (opcional)</label><input id="ed-agrp-dt-${ag.id}" type="date" class="form-control" value="${_escHtml(ag.data_acao || "")}"></div>
                <div><label style="font-size:0.75rem; font-weight:700;">Grupo</label>
                  <select id="ed-agrp-grp-${ag.id}" class="form-control">
                    <option value="Levantadores" ${ag.grupo_eqtl === "Levantadores" ? "selected" : ""}>Levantadores</option>
                    <option value="Projetistas" ${ag.grupo_eqtl === "Projetistas" ? "selected" : ""}>Projetistas</option>
                  </select>
                </div>
                <div><label style="font-size:0.75rem; font-weight:700;">Aba / Frente</label>
                  <select id="ed-agrp-frt-${ag.id}" class="form-control">
                    <option value="PROD" ${ag.frente_eqtl === "PROD" ? "selected" : ""}>Produção (PROD)</option>
                    <option value="FISC" ${ag.frente_eqtl === "FISC" ? "selected" : ""}>FISC</option>
                  </select>
                </div>
              </div>
              <div class="form-group"><label>Ação Geral do Grupo</label><textarea id="ed-agrp-txt-${ag.id}" rows="4" class="form-control">${_escHtml(ag.acao || "")}</textarea></div>
              <div style="display:flex; gap:8px;">
                <button class="btn btn-primary btn-sm" onclick="salvarEdicaoAcaoGrupo(${ag.id})">💾 Salvar Alteração</button>
                <button class="btn btn-sm" onclick="state.editAcaoGrpId=null; renderAll();">Cancelar</button>
              </div>
            </div>`;
        }
        const titAcao = ag.data_acao
          ? `AÇÃO ${_fmtDataCurtaBR(ag.data_acao)} (${_fmtDataBR(ag.data_acao)}):`
          : "AÇÃO GERAL (SEM DATA ESPECÍFICA):";
        return `
          <div class="acao-box-card" style="margin-top:10px;">
            <div style="display:flex; justify-content:space-between; align-items:center; gap:8px; flex-wrap:wrap; margin-bottom:6px;">
              <div style="display:flex; align-items:center; gap:6px; flex-wrap:wrap;">
                <span class="acao-box-title" style="margin:0;">${titAcao}</span>
                <span class="eqtl-tag">${_escHtml(ag.frente_eqtl)}</span>
                <span class="eqtl-tag">${_escHtml(ag.grupo_eqtl)}</span>
                <span style="font-size:0.72rem; color:#92400E;">• ${_escHtml(ag.registrado_em || "")} (${_escHtml(ag.registrado_por || "")})${ag.editado_em ? " • Editado" : ""}</span>
              </div>
              <span style="display:flex; gap:5px;">
                <button class="btn btn-sm" style="padding:2px 8px; font-size:0.73rem;" onclick="state.editAcaoGrpId=${ag.id}; renderAll();">✏️ Editar</button>
                <button class="btn btn-danger btn-sm" style="padding:2px 8px; font-size:0.73rem;" onclick="excluirAcaoGrupo(${ag.id})">🗑️ Excluir</button>
              </span>
            </div>
            <div style="line-height:1.48;">${_escHtml(ag.acao)}</div>
          </div>`;
      }).join("")
    : `<div style="color:#64748B; font-style:italic; font-size:0.86rem; padding:14px 4px;">Nenhuma ação geral do grupo encontrada para os filtros selecionados em ${_escHtml(data.projeto.nome)}.</div>`;

  const isCardAct = (fr, gr) => (fFrt === fr && fGrp === gr) ? "active" : "";

  mc.innerHTML = subBar + `
    <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px; margin-bottom:12px;">
      <div>
        <div class="sec-title" style="margin:0;">📌 Ações Gerais do Grupo — ${_escHtml(data.projeto.nome)}</div>
        <div style="font-size:0.80rem; color:#475569; margin-top:2px;">
          Ações consolidadas por data no bloco da equipe (Coluna D/H da planilha Resumo das Ações EQTL). As conversas individuais de cada colaborador ficam isoladas em <strong>👤 Aproveitamento Individual</strong>.
        </div>
      </div>
      <div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center;">
        <a class="btn btn-green btn-sm" href="/api/projeto/${cod}/conversas/exportar_excel?escopo=projeto">📥 Baixar Excel Conversas &amp; Ações (${ufProj})</a>
        <a class="btn btn-navy btn-sm" href="/api/projeto/${cod}/conversas/exportar_excel?escopo=todos">📊 Baixar Excel Geral (PA + GO + AP)</a>
        <label class="btn btn-sm" style="cursor:pointer; margin:0;">
          📤 Importar Excel EQTL (.xlsx)
          <input type="file" accept=".xlsx,.xlsm" style="display:none;" onchange="importarExcelConversas(this)">
        </label>
      </div>
    </div>

    <div class="ag-kpi-grid">
      <button type="button" class="ag-kpi-card ${isCardAct("TODAS", "TODOS")}" onclick="filtrarAcaoGrupoCard('${cod}', 'TODAS', 'TODOS')">
        <div class="ag-kpi-lbl">Total no Projeto (${ufProj})</div>
        <div class="ag-kpi-num">${fmtInt(todas.length)}</div>
      </button>
      <button type="button" class="ag-kpi-card ${isCardAct("PROD", "Levantadores")}" onclick="filtrarAcaoGrupoCard('${cod}', 'PROD', 'Levantadores')">
        <div class="ag-kpi-lbl">PROD | Levantadores</div>
        <div class="ag-kpi-num">${fmtInt(resMap["PROD|Levantadores"] || 0)}</div>
      </button>
      <button type="button" class="ag-kpi-card ${isCardAct("PROD", "Projetistas")}" onclick="filtrarAcaoGrupoCard('${cod}', 'PROD', 'Projetistas')">
        <div class="ag-kpi-lbl">PROD | Projetistas</div>
        <div class="ag-kpi-num">${fmtInt(resMap["PROD|Projetistas"] || 0)}</div>
      </button>
      <button type="button" class="ag-kpi-card ${isCardAct("FISC", "Levantadores")}" onclick="filtrarAcaoGrupoCard('${cod}', 'FISC', 'Levantadores')">
        <div class="ag-kpi-lbl">FISC | Levantadores</div>
        <div class="ag-kpi-num">${fmtInt(resMap["FISC|Levantadores"] || 0)}</div>
      </button>
      <button type="button" class="ag-kpi-card ${isCardAct("FISC", "Projetistas")}" onclick="filtrarAcaoGrupoCard('${cod}', 'FISC', 'Projetistas')">
        <div class="ag-kpi-lbl">FISC | Projetistas</div>
        <div class="ag-kpi-num">${fmtInt(resMap["FISC|Projetistas"] || 0)}</div>
      </button>
    </div>

    <div class="two-col" style="grid-template-columns: 0.9fr 1.45fr; align-items:start;">
      <div class="ag-panel-card">
        <div class="sec-title" style="margin:0 0 8px 0;">➕ Nova Ação Geral do Grupo</div>
        <div style="display:grid; grid-template-columns:1fr 1fr 1fr; gap:8px; margin-bottom:10px;">
          <div>
            <label style="font-size:0.76rem; font-weight:700; display:block; margin-bottom:3px;">Data da Ação</label>
            <input id="new-agrp-dt" type="date" class="form-control" value="${hojeIso}">
          </div>
          <div>
            <label style="font-size:0.76rem; font-weight:700; display:block; margin-bottom:3px;">Aba / Frente</label>
            <select id="new-agrp-frt" class="form-control">
              <option value="PROD" ${defFrt === "PROD" ? "selected" : ""}>Produção (PROD)</option>
              <option value="FISC" ${defFrt === "FISC" ? "selected" : ""}>FISC</option>
            </select>
          </div>
          <div>
            <label style="font-size:0.76rem; font-weight:700; display:block; margin-bottom:3px;">Grupo EQTL</label>
            <select id="new-agrp-grp" class="form-control">
              <option value="Levantadores" ${defGrp === "Levantadores" ? "selected" : ""}>Levantadores</option>
              <option value="Projetistas" ${defGrp === "Projetistas" ? "selected" : ""}>Projetistas</option>
            </select>
          </div>
        </div>
        <div class="form-group">
          <label style="font-size:0.78rem; font-weight:700;">Descrição das Ações Coletivas (Coluna D / H)</label>
          <textarea id="new-agrp-txt" rows="5" class="form-control" placeholder="Ex.:&#10;1. Reforçar roteirização com equipe...&#10;2. Acompanhar meta semanal de 150 postes..."></textarea>
        </div>
        <button class="btn btn-navy btn-full" data-cod="${cod}" onclick="criarAcaoGrupoTabBtn(this)">➕ Adicionar Ação do Grupo</button>
      </div>

      <div class="ag-panel-card">
        <div class="conv-toolbar" style="margin-bottom:8px;">
          <div class="sec-title" style="margin:0;">📋 Ações Cadastradas (${filtradas.length})</div>
          <div style="display:flex; gap:6px; align-items:center; flex-wrap:wrap;">
            <select class="form-control" style="width:140px; padding:4px 8px; font-size:0.79rem;" onchange="state.agFiltroFrente['${cod}']=this.value; renderAll();">
              <option value="TODAS" ${fFrt === "TODAS" ? "selected" : ""}>Todas frentes</option>
              <option value="PROD" ${fFrt === "PROD" ? "selected" : ""}>Produção (PROD)</option>
              <option value="FISC" ${fFrt === "FISC" ? "selected" : ""}>FISC</option>
            </select>
            <select class="form-control" style="width:145px; padding:4px 8px; font-size:0.79rem;" onchange="state.agFiltroGrupo['${cod}']=this.value; renderAll();">
              <option value="TODOS" ${fGrp === "TODOS" ? "selected" : ""}>Todos grupos</option>
              <option value="Levantadores" ${fGrp === "Levantadores" ? "selected" : ""}>Levantadores</option>
              <option value="Projetistas" ${fGrp === "Projetistas" ? "selected" : ""}>Projetistas</option>
            </select>
            <input type="text" class="form-control" style="width:170px; padding:4px 8px; font-size:0.79rem;" placeholder="Buscar texto ou data..." value="${_escHtml(fBusca)}" oninput="state.agFiltroBusca['${cod}']=this.value; clearTimeout(window._agBt); window._agBt=setTimeout(()=>renderAll(), 220);">
          </div>
        </div>
        <div>${cardsHTML}</div>
      </div>
    </div>`;
}

const _origRenderTelaProjetoV6 = renderTelaProjeto;
renderTelaProjeto = async function(mc, cod) {
  const sub = state.submenu[cod] || "SEMANAL";

  if (sub === "ACOES_GRUPO") {
    return await renderAcoesGrupoTabV7(mc, cod);
  }

  if (!state.statusProjetos[cod] || sub !== "INDIVIDUAL") {
    return await _origRenderTelaProjetoV6(mc, cod);
  }

  const qs = new URLSearchParams({
    colaborador: state.indColab[cod] || "",
    tipo: state.indFiltro[cod] || "7d",
    semana: state.indSem[cod] || "",
    dia: state.indDia[cod] || "",
    sem_evol: state.indEvolSem[cod] || "",
    modo_evol: state.indEvolModo[cod] || "CONSOLIDADO"
  });
  const data = await api(`/api/projeto/${cod}/individual?${qs.toString()}`);
  const subBar = _buildSubBarV7(cod, "INDIVIDUAL", data.acoes_grupo_total || 0);
  if (!data.loaded) {
    mc.innerHTML = subBar + `<div class="upload-gate"><h4>Sem colaboradores cadastrados</h4><p>Importe a Base RH ou os arquivos do projeto para visualizar o aproveitamento individual.</p></div>`;
    return;
  }

  const f = data.ficha;
  const hojeIso = new Date().toISOString().slice(0, 10);
  state.indColab[cod] = f.nome;
  if (data.evolucao_2sem && !state.indEvolSem[cod]) {
    state.indEvolSem[cod] = data.evolucao_2sem.sem_evol_sel;
  }

  window._colabsCacheV7 = window._colabsCacheV7 || {};
  window._colabsCacheV7[cod] = data.colaboradores || [];

  const termoBusca = state.colabBusca[cod] || "";
  const tNorm = _normJsV7(termoBusca);
  const colabsLista = (data.colaboradores || []).filter(c => {
    if (!tNorm) return true;
    if (c.nome === f.nome) return true;
    return _normJsV7(`${c.nome} ${c.funcao || ""} ${c.email || ""} ${c.projeto_especifico || ""}`).includes(tNorm);
  });

  const optsCol = colabsLista.map(c =>
    `<option value="${_escHtml(c.nome)}" ${c.nome === f.nome ? "selected" : ""}>${_escHtml(c.nome)}</option>`
  ).join("");
  const optsSem = data.semanas.map(s =>
    `<option value="${_escHtml(s.qui)}" ${s.qui === state.indSem[cod] ? "selected" : ""}>${_escHtml(s.label)}</option>`
  ).join("");

  const rowsAtv = data.atividades_periodo.length
    ? data.atividades_periodo.map(a => `
        <tr>
          <td><strong>${_escHtml(a.data)}</strong></td>
          <td style="font-weight:700; color:${a.origem === "Levantamento" ? "#0284C7" : "#1560BD"};">${_escHtml(a.origem)}</td>
          <td class="left"><span class="pill ${a.origem === "Levantamento" ? "pill-lev" : "pill-" + _escHtml(a.disciplina)}">${_escHtml(a.item)}</span> ${_escHtml(a.etapa)}</td>
          <td><strong>${fmtInt(a.projetos)}</strong></td>
          <td>${fmtInt(a.postes)}</td>
          <td>${fmtInt(a.ucs)}</td>
          <td>${fmtDec(a.km, 2)}</td>
        </tr>`).join("")
    : `<tr><td colspan="7" style="color:#64748B; padding:14px;">Nenhuma atividade registrada neste período.</td></tr>`;

  // Filtro ESTRITO no frontend: exibe SOMENTE conversas do colaborador selecionado
  const filtroConv = state.convFiltro[cod] || "TODOS";
  const nomeAtivoNorm = String(f.nome || "").replace(/\s+/g, " ").trim().toLowerCase();
  const convFiltradas = (data.conversas || []).filter(cv => {
    const cvNomeNorm = String(cv.colaborador || "").replace(/\s+/g, " ").trim().toLowerCase();
    if (cvNomeNorm !== nomeAtivoNorm) return false;
    if (filtroConv === "COM_ACAO") return !!(cv.acao && cv.acao.trim());
    if (filtroConv === "SO_JUST") return !(cv.acao && cv.acao.trim());
    return true;
  });

  const fNomeEsc = _escHtml(f.nome);
  const ufProj = _escHtml(data.projeto.uf);
  const fEmailRaw = String(f.email || "").trim();
  const fEmailHtml = fEmailRaw
    ? `<a href="mailto:${_escHtml(fEmailRaw)}">${_escHtml(fEmailRaw)}</a>`
    : `<span style="color:#64748B;">Não informado</span>`;
  const fProjEspRaw = String(f.projeto_especifico || "").trim();
  const fProjEspHtml = fProjEspRaw
    ? `<span class="proj-esp-badge">${_escHtml(fProjEspRaw)}</span>`
    : `<span style="color:#64748B;">${_escHtml(data.projeto.nome)}</span>`;
  const fTelHtml = (f.telefone && String(f.telefone).trim())
    ? _escHtml(f.telefone)
    : `<span style="color:#64748B;">Não informado</span>`;
  const fFuncHtml = (f.funcao && String(f.funcao).trim())
    ? _escHtml(f.funcao)
    : `<span style="color:#64748B;">Não informada</span>`;

  const convHTML = convFiltradas.length
    ? convFiltradas.map(cv => {
        if (state.editConvId === cv.id) {
          return `
            <div class="conv-card" style="background:#EFF6FF;">
              <div style="display:grid; grid-template-columns:1fr 1fr 1fr 1fr; gap:8px; margin-bottom:8px;">
                <div><label style="font-size:0.75rem; font-weight:700;">Data</label><input id="ed-dt-${cv.id}" type="date" class="form-control" value="${_escHtml(cv.data_conversa)}"></div>
                <div><label style="font-size:0.75rem; font-weight:700;">Grupo</label>
                  <select id="ed-grp-${cv.id}" class="form-control">
                    <option value="Levantadores" ${(cv.grupo_eqtl || f.grupo_eqtl) === "Levantadores" ? "selected" : ""}>Levantadores</option>
                    <option value="Projetistas" ${(cv.grupo_eqtl || f.grupo_eqtl) === "Projetistas" ? "selected" : ""}>Projetistas</option>
                  </select>
                </div>
                <div><label style="font-size:0.75rem; font-weight:700;">Aba</label>
                  <select id="ed-frt-${cv.id}" class="form-control">
                    <option value="PROD" ${(cv.frente_eqtl || f.frente_eqtl) === "PROD" ? "selected" : ""}>Produção</option>
                    <option value="FISC" ${(cv.frente_eqtl || f.frente_eqtl) === "FISC" ? "selected" : ""}>FISC</option>
                  </select>
                </div>
                <div><label style="font-size:0.75rem; font-weight:700;">Status / Cor</label>
                  <select id="ed-cor-${cv.id}" class="form-control">
                    <option value="" ${!(cv.status_cor || f.status_cor) ? "selected" : ""}>Sem cor</option>
                    <option value="VERDE" ${(cv.status_cor || f.status_cor) === "VERDE" ? "selected" : ""}>🟢 Verde</option>
                    <option value="AMARELO" ${(cv.status_cor || f.status_cor) === "AMARELO" ? "selected" : ""}>🟡 Amarelo</option>
                    <option value="VERMELHO" ${(cv.status_cor || f.status_cor) === "VERMELHO" ? "selected" : ""}>🔴 Vermelho</option>
                  </select>
                </div>
              </div>
              <div class="form-group"><label>Justificativa da Liderança</label><textarea id="ed-txt-${cv.id}" rows="3" class="form-control">${_escHtml(cv.anotacao || "")}</textarea></div>
              <div class="form-group"><label>Ação Individual (${_fmtDataCurtaBR(cv.data_conversa)})</label><textarea id="ed-acao-${cv.id}" rows="3" class="form-control" placeholder="Registre as ações numeradas para este dia...">${_escHtml(cv.acao || "")}</textarea></div>
              <div style="display:flex; gap:8px;">
                <button class="btn btn-primary btn-sm" onclick="salvarEdicaoConv(${cv.id})">💾 Salvar Alteração</button>
                <button class="btn btn-sm" onclick="state.editConvId=null; renderAll();">Cancelar</button>
              </div>
            </div>`;
        }
        const dtBr = _fmtDataBR(cv.data_conversa);
        const dtCurta = _fmtDataCurtaBR(cv.data_conversa);
        const tagGrp = cv.grupo_eqtl ? `<span class="eqtl-tag">${_escHtml(cv.grupo_eqtl)}</span>` : "";
        const tagFrt = `<span class="eqtl-tag">${_escHtml(cv.frente_eqtl || "PROD")}</span>`;
        const tagCor = _badgeStatusCorHTML(cv.status_cor);
        const justHtml = (cv.anotacao && cv.anotacao.trim())
          ? `<div class="just-box-text"><strong>${dtCurta}:</strong> ${_escHtml(cv.anotacao)}</div>`
          : "";
        const acaoHtml = (cv.acao && cv.acao.trim())
          ? `<div class="acao-box-card"><span class="acao-box-title">Ação ${dtCurta}:</span>${_escHtml(cv.acao)}</div>`
          : "";

        return `
          <div class="conv-card">
            <div class="conv-meta">
              <span style="display:flex; align-items:center; gap:5px; flex-wrap:wrap;">
                📅 <strong>${dtBr}</strong> ${tagGrp} ${tagFrt} ${tagCor}
                <span style="color:#64748B; font-weight:600;">• ${_escHtml(cv.registrado_em)} (${_escHtml(cv.registrado_por)})${cv.editado_em ? " • Editado" : ""}</span>
              </span>
              <span style="display:flex; gap:6px;">
                <button class="btn btn-sm" onclick="state.editConvId=${cv.id}; renderAll();">✏️ Editar</button>
                <button class="btn btn-danger btn-sm" onclick="excluirConv(${cv.id})">🗑️ Excluir</button>
              </span>
            </div>
            ${justHtml}
            ${acaoHtml}
          </div>`;
      }).join("")
    : `<div style="color:#64748B; font-style:italic; font-size:0.86rem; padding:8px 2px;">Nenhuma conversa registrada exclusivamente para <strong>${fNomeEsc}</strong> neste filtro.</div>`;

  const evolHTML = _buildEvolucao2SemHTML(cod, data.evolucao_2sem, data.projeto.uf);

  mc.innerHTML = subBar + `
    <div style="display:flex; gap:14px; align-items:end; justify-content:space-between; flex-wrap:wrap; margin-bottom:12px;">
      <div class="colab-picker-v7">
        <div style="min-width:340px;">
          <label style="font-size:0.82rem; font-weight:700; display:block; margin-bottom:4px;">Selecione o Colaborador (<span id="lbl-colab-cnt-${cod}">${colabsLista.length} de ${(data.colaboradores || []).length}</span>)</label>
          <select id="sel-colab-${cod}" class="form-control" onchange="state.indColab['${cod}']=this.value; state.editConvId=null; renderAll();">${optsCol}</select>
        </div>
        <div style="min-width:210px;">
          <label style="font-size:0.78rem; font-weight:700; display:block; margin-bottom:4px; color:#475569;">Filtrar lista (nome, função, e-mail)</label>
          <input type="text" class="form-control" placeholder="Buscar colaborador..." value="${_escHtml(termoBusca)}" oninput="filtrarColabDropdownV7('${cod}', this.value)">
        </div>
      </div>
      <div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center;">
        <a class="btn btn-green btn-sm" href="/api/projeto/${cod}/conversas/exportar_excel?escopo=projeto">📥 Baixar Excel Conversas &amp; Ações (${ufProj})</a>
        <a class="btn btn-navy btn-sm" href="/api/projeto/${cod}/conversas/exportar_excel?escopo=todos">📊 Baixar Excel Geral (PA + GO + AP)</a>
        <label class="btn btn-sm" style="cursor:pointer; margin:0;">
          📤 Importar Excel EQTL (.xlsx)
          <input type="file" accept=".xlsx,.xlsm" style="display:none;" onchange="importarExcelConversas(this)">
        </label>
        <label class="btn btn-sm" style="cursor:pointer; margin:0; background:#F8FAFC;">
          👥 Importar Base RH (.xlsx)
          <input type="file" accept=".xlsx,.xlsm" style="display:none;" onchange="importarBaseRH(this)">
        </label>
      </div>
    </div>

    <div class="ficha-card">
      <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px;">
        <div style="font-size:1.12rem; font-weight:800; color:#0E2841;">👤 ${fNomeEsc} ${f.status_cor ? _badgeStatusCorHTML(f.status_cor) : ""}</div>
        <button class="btn btn-sm" onclick="document.getElementById('box-edit-ficha').style.display = document.getElementById('box-edit-ficha').style.display==='none'?'block':'none'">✏️ Editar Ficha</button>
      </div>
      <div class="ficha-grid-v7">
        <div class="f-item"><strong>💼 Função:</strong> <span>${fFuncHtml}</span></div>
        <div class="f-item"><strong>📞 Telefone:</strong> <span>${fTelHtml}</span></div>
        <div class="f-item"><strong>✉️ E-mail:</strong> <span>${fEmailHtml}</span></div>
        <div class="f-item"><strong>📌 Projeto Específico:</strong> <span>${fProjEspHtml}</span></div>
        <div class="f-item"><strong>🏷️ Disciplina:</strong> <span class="pill pill-${_escHtml(f.disciplina)}">${_escHtml(f.disciplina)}</span></div>
        <div class="f-item"><strong>👥 Grupo EQTL:</strong> <span class="eqtl-tag">${_escHtml(f.grupo_eqtl)} (${_escHtml(f.frente_eqtl)})</span></div>
      </div>
      <div id="box-edit-ficha" style="display:none; margin-top:12px; padding-top:12px; border-top:1px solid #CBD5E1;">
        <div style="display:grid; grid-template-columns:1fr 1.3fr 1.3fr 1.3fr; gap:8px; margin-bottom:8px;">
          <div><label style="font-size:0.75rem;font-weight:700;">Telefone</label><input id="f-tel" class="form-control" value="${_escHtml(f.telefone || "")}"></div>
          <div><label style="font-size:0.75rem;font-weight:700;">E-mail</label><input id="f-email" type="email" class="form-control" placeholder="nome@dominio.com.br" value="${_escHtml(f.email || "")}"></div>
          <div><label style="font-size:0.75rem;font-weight:700;">Função</label><input id="f-func" class="form-control" value="${_escHtml(f.funcao || "")}"></div>
          <div><label style="font-size:0.75rem;font-weight:700;">Projeto Específico (Centro de Custo)</label><input id="f-proj-esp" class="form-control" placeholder="Ex.: 2041 - Equatorial - Lote 2 PA" value="${_escHtml(f.projeto_especifico || "")}"></div>
        </div>
        <div style="display:grid; grid-template-columns:1fr 1fr 0.9fr 1fr auto; gap:8px; align-items:end;">
          <div><label style="font-size:0.75rem;font-weight:700;">Disciplina</label>
            <select id="f-disc" class="form-control">${["Projetos","Fiscalização","Ambiental","SMC"].map(d => `<option ${d===f.disciplina?"selected":""}>${d}</option>`).join("")}</select>
          </div>
          <div><label style="font-size:0.75rem;font-weight:700;">Grupo EQTL</label>
            <select id="f-grupo-eqtl" class="form-control">
              <option value="Levantadores" ${f.grupo_eqtl==="Levantadores"?"selected":""}>Levantadores</option>
              <option value="Projetistas" ${f.grupo_eqtl==="Projetistas"?"selected":""}>Projetistas</option>
            </select>
          </div>
          <div><label style="font-size:0.75rem;font-weight:700;">Aba</label>
            <select id="f-frente-eqtl" class="form-control">
              <option value="PROD" ${f.frente_eqtl==="PROD"?"selected":""}>Produção</option>
              <option value="FISC" ${f.frente_eqtl==="FISC"?"selected":""}>FISC</option>
            </select>
          </div>
          <div><label style="font-size:0.75rem;font-weight:700;">Status / Cor</label>
            <select id="f-status-cor" class="form-control">
              <option value="" ${!f.status_cor?"selected":""}>Sem cor</option>
              <option value="VERDE" ${f.status_cor==="VERDE"?"selected":""}>🟢 Verde</option>
              <option value="AMARELO" ${f.status_cor==="AMARELO"?"selected":""}>🟡 Amarelo</option>
              <option value="VERMELHO" ${f.status_cor==="VERMELHO"?"selected":""}>🔴 Vermelho</option>
            </select>
          </div>
          <button class="btn btn-primary" data-cod="${cod}" data-colab="${fNomeEsc}" onclick="salvarFichaBtn(this)">💾 Salvar Ficha</button>
        </div>
      </div>
    </div>

    <div class="ind-bar">
      <span>${fNomeEsc}</span>
      <span>Dias c/ Produção: ${data.dias_prod} &nbsp;|&nbsp; Dias c/ Levantamento: ${data.dias_lev}</span>
    </div>
    ${buildTabelaPicos(data.picos, true)}

    ${evolHTML}

    <div class="radio-row" style="margin-top:12px;">
      <span>Filtro de Desempenho:</span>
      <label class="radio-opt"><input type="radio" name="if_${cod}" ${state.indFiltro[cod]==="7d"?"checked":""} onchange="state.indFiltro['${cod}']='7d'; renderAll();"> Últimos 7 dias</label>
      <label class="radio-opt"><input type="radio" name="if_${cod}" ${state.indFiltro[cod]==="14d"?"checked":""} onchange="state.indFiltro['${cod}']='14d'; renderAll();"> 2 Semanas (14d)</label>
      <label class="radio-opt"><input type="radio" name="if_${cod}" ${state.indFiltro[cod]==="semana"?"checked":""} onchange="state.indFiltro['${cod}']='semana'; renderAll();"> Selecionar Semana</label>
      <label class="radio-opt"><input type="radio" name="if_${cod}" ${state.indFiltro[cod]==="dia"?"checked":""} onchange="state.indFiltro['${cod}']='dia'; renderAll();"> Dia Específico</label>
      ${state.indFiltro[cod]==="semana" ? `<select class="form-control" style="width:230px;" onchange="state.indSem['${cod}']=this.value; renderAll();">${optsSem}</select>` : ""}
      ${state.indFiltro[cod]==="dia" ? `<input type="date" class="form-control" style="width:170px;" value="${_escHtml(state.indDia[cod] || hojeIso)}" onchange="state.indDia['${cod}']=this.value; renderAll();">` : ""}
      <span style="color:#1560BD; font-size:0.83rem;">📅 ${_escHtml(data.periodo_label)}</span>
    </div>

    <div class="table-wrap"><table class="afa-table">
      <thead><tr><th>Data</th><th>Origem</th><th class="left">Item / Etapa</th><th>Projetos</th><th>Postes</th><th>UCs</th><th>KM</th></tr></thead>
      <tbody>${rowsAtv}</tbody>
    </table></div>

    <div class="two-col">
      <div>
        <div class="sec-title">📝 Novo Registro Individual — ${fNomeEsc}</div>
        <div style="display:grid; grid-template-columns:1.1fr 1fr 0.85fr 1fr; gap:8px; margin-top:8px; margin-bottom:10px;">
          <div>
            <label style="font-size:0.78rem; font-weight:700; display:block; margin-bottom:3px;">Data da Conversa</label>
            <input id="new-conv-dt" type="date" class="form-control" value="${hojeIso}">
          </div>
          <div>
            <label style="font-size:0.78rem; font-weight:700; display:block; margin-bottom:3px;">Grupo EQTL</label>
            <select id="new-conv-grupo" class="form-control">
              <option value="Levantadores" ${f.grupo_eqtl==="Levantadores"?"selected":""}>Levantadores</option>
              <option value="Projetistas" ${f.grupo_eqtl==="Projetistas"?"selected":""}>Projetistas</option>
            </select>
          </div>
          <div>
            <label style="font-size:0.78rem; font-weight:700; display:block; margin-bottom:3px;">Aba</label>
            <select id="new-conv-frente" class="form-control">
              <option value="PROD" ${f.frente_eqtl==="PROD"?"selected":""}>Produção</option>
              <option value="FISC" ${f.frente_eqtl==="FISC"?"selected":""}>FISC</option>
            </select>
          </div>
          <div>
            <label style="font-size:0.78rem; font-weight:700; display:block; margin-bottom:3px;">Status / Cor</label>
            <select id="new-conv-cor" class="form-control">
              <option value="" ${!f.status_cor?"selected":""}>Sem cor</option>
              <option value="VERDE" ${f.status_cor==="VERDE"?"selected":""}>🟢 Verde</option>
              <option value="AMARELO" ${f.status_cor==="AMARELO"?"selected":""}>🟡 Amarelo</option>
              <option value="VERMELHO" ${f.status_cor==="VERMELHO"?"selected":""}>🔴 Vermelho</option>
            </select>
          </div>
        </div>

        <div class="form-group">
          <label>Justificativa / Alinhamento (Coluna C / G)</label>
          <textarea id="new-conv-txt" rows="3" class="form-control" placeholder="Registre feedbacks, justificativas e retornos exclusivos de ${fNomeEsc}..."></textarea>
        </div>

        <div class="form-group" style="background:#FFFBEB; border:1px solid #FCD34D; border-radius:6px; padding:9px 10px;">
          <label style="color:#92400E;">⚡ Ação Individual a Ser Tomada (Coluna D / H)</label>
          <textarea id="new-conv-acao" rows="3" class="form-control" style="border-color:#F59E0B;" placeholder="1. Descreva as ações individuais definidas para ${fNomeEsc} nesta data..."></textarea>
        </div>

        <button class="btn btn-primary btn-full" data-cod="${cod}" data-colab="${fNomeEsc}" onclick="criarConvBtn(this)">💾 Salvar Conversa e Ação no Banco SQLite</button>

        <div class="info-isolamento-v7">
          <span>ℹ️ Histórico isolado: apenas registros de <strong>${fNomeEsc}</strong> aparecem aqui. Ações coletivas da equipe ficam na sub-aba separada.</span>
          <button type="button" class="btn btn-sm" onclick="state.submenu['${cod}']='ACOES_GRUPO'; state.editAcaoGrpId=null; renderAll();">📌 Ir para Ações do Grupo (${fmtInt(data.acoes_grupo_total || 0)})</button>
        </div>
      </div>

      <div>
        <div class="conv-toolbar">
          <div class="sec-title" style="margin:0;">📜 Histórico Exclusivo — ${fNomeEsc} (${convFiltradas.length})</div>
          <div style="display:flex; gap:6px; align-items:center; flex-wrap:wrap;">
            <select class="form-control" style="width:170px; padding:4px 8px; font-size:0.79rem;" onchange="state.convFiltro['${cod}']=this.value; renderAll();">
              <option value="TODOS" ${filtroConv==="TODOS"?"selected":""}>Todos os registros</option>
              <option value="COM_ACAO" ${filtroConv==="COM_ACAO"?"selected":""}>Com Ação definida</option>
              <option value="SO_JUST" ${filtroConv==="SO_JUST"?"selected":""}>Apenas Justificativa</option>
            </select>
          </div>
        </div>
        <div>${convHTML}</div>
      </div>
    </div>`;
};
</script>
"""


def _index_unificado():
    patch_v8 = globals().get("_PATCH_V8_JS", "")
    html_out = HTML_FRONTEND.replace(
        "</body>",
        _UI_PATCH_HTML + "\n" + _UI_PATCH_V4_HTML + "\n" + _UI_PATCH_V6_HTML + "\n" + _UI_PATCH_V7_HTML + "\n" + patch_v8 + "\n</body>",
    )
    return Response(html_out, mimetype="text/html; charset=utf-8")


app.view_functions["index"] = _index_unificado



# ==============================================================================
# 10. EXTENSÃO V8 — MÓDULO FINANCEIRO, VALORES UNITÁRIOS E METAS
# ==============================================================================
import io as _io_v8
import re as _re_v8
import datetime as _dt_v8
VALORES_UNITARIOS_SEED_V8 = {
    "2041": [
        {
            "item_contrato": "Item 01",
            "descricao": "ELABORAÇÃO RELATORIO VISITA A CAMPO NÃO ATENDIMENTO",
            "unidade_medida": "NOTA",
            "valor_unitario": 217.78428
        },
        {
            "item_contrato": "Item 02",
            "descricao": "SERVIÇO DE LEVANTAMENTO E PRE-CADASTRO DE UC POR UC",
            "unidade_medida": "FICHA",
            "valor_unitario": 52.44834
        },
        {
            "item_contrato": "Item 03",
            "descricao": "SERVIÇO DE CADASTRO UC NO SISTEMA",
            "unidade_medida": "CC",
            "valor_unitario": 21.21399
        },
        {
            "item_contrato": "Item 04",
            "descricao": "SERVIÇO CONVERSÃO DO CAD PROJ POR PONTO",
            "unidade_medida": "POSTE",
            "valor_unitario": 13.55074
        },
        {
            "item_contrato": "Item 05",
            "descricao": "SERVIÇOS PROJ EXPANSÃO RD",
            "unidade_medida": "POSTE",
            "valor_unitario": 45.37701
        },
        {
            "item_contrato": "Item 06",
            "descricao": "SERVIÇOS PROJ PONTO ESPECIFICAÇÃO INSTALAÇÃO EQUIPAMENTO",
            "unidade_medida": "PROJETO",
            "valor_unitario": 290.52702
        },
        {
            "item_contrato": "Item 07",
            "descricao": "SERVIÇOS DE LEVANTAMENTO EM CAMPO P/RESPOSTA CLIENTE",
            "unidade_medida": "POSTE",
            "valor_unitario": 39.47895
        },
        {
            "item_contrato": "Item 08",
            "descricao": "SERVIÇO DE ANÁLISE PROJETOS DE TERCEIROS - SUBESTAÇÕES",
            "unidade_medida": "PROJETO",
            "valor_unitario": 53.63218
        },
        {
            "item_contrato": "Item 09",
            "descricao": "SERVIÇO DE ANÁLISE PROJETOS DE TERCEIROS - CENTRO DE MEDIÇÃO",
            "unidade_medida": "PROJETO",
            "valor_unitario": 61.87678
        },
        {
            "item_contrato": "Item 10",
            "descricao": "SERVIÇO ANÁLISE PROJETOS DE TERCEIROS - CONSTRUÇÃO DE REDE",
            "unidade_medida": "PROJETO",
            "valor_unitario": 70.7133
        },
        {
            "item_contrato": "Item 13",
            "descricao": "SERVIÇO LEVANTAMENTO E PROJETOS RD SUBTERRÂNEA MT/BT",
            "unidade_medida": "KM",
            "valor_unitario": 556.07713
        },
        {
            "item_contrato": "Item 14",
            "descricao": "SERVIÇO LEVANTAMENTO E PROJETOS RD SUBTER ÁREA TOMBADA",
            "unidade_medida": "KM",
            "valor_unitario": 9701.98103
        },
        {
            "item_contrato": "Item 15",
            "descricao": "SERVIÇO LEVANTAMENTO E PROJETOS RD TRAVESSIA DE RIO POSTE",
            "unidade_medida": "PROJETO / VERBA",
            "valor_unitario": 2910.59748
        },
        {
            "item_contrato": "Item 16",
            "descricao": "SERVIÇO LEVANTAMENTO E PROJETOS RD TRAVESSIA RIO TORRE",
            "unidade_medida": "PROJETO / VERBA",
            "valor_unitario": 67913.86721
        },
        {
            "item_contrato": "Item 17",
            "descricao": "SERVIÇO LEVANTAMENTO E PROJETOS SISTEMA ISOLAMENTO RIBEIRINHO",
            "unidade_medida": "CONSUMIDOR",
            "valor_unitario": 185.63034
        },
        {
            "item_contrato": "Item 18",
            "descricao": "SERVIÇO PROJETO EXPANSÃO RD SMC",
            "unidade_medida": "CONSUMIDOR",
            "valor_unitario": 56.62349
        },
        {
            "item_contrato": "Item 19",
            "descricao": "SERVIÇO ELABORAÇÃO ANTEPROJETO C/ORÇAMENTO",
            "unidade_medida": "POSTE",
            "valor_unitario": 23.5711
        },
        {
            "item_contrato": "Item 20",
            "descricao": "SERVIÇO DE LEVANTAMENTO DE CAMPO P/ ATUALIZAÇÃO DE CADASTRO",
            "unidade_medida": "POSTE",
            "valor_unitario": 32.99954
        },
        {
            "item_contrato": "Item 21",
            "descricao": "SERVIÇO DE LEVANTAMENTO E ESTUDOS AMBIENTAIS",
            "unidade_medida": "KM",
            "valor_unitario": 954.91494
        },
        {
            "item_contrato": "Item 22",
            "descricao": "SERVIÇO LEVANTAMENTO LEVANTAMENTO E DISPENSA  DE LICENÇA AMBIENTAL",
            "unidade_medida": "KM",
            "valor_unitario": 716.19149
        },
        {
            "item_contrato": "Item 23",
            "descricao": "SERV ADMIN DE COMISSIONAMENTO DE OBRAS",
            "unidade_medida": "COLABORADOR",
            "valor_unitario": 0.0
        },
        {
            "item_contrato": "Item 24",
            "descricao": "SERVIÇO FISCALIZAÇÃO DE DE OBRA NÃO EXECUTADA",
            "unidade_medida": "VISITA",
            "valor_unitario": 236.03867
        },
        {
            "item_contrato": "Item 25",
            "descricao": "SERVIÇO INSPEÇÃO DE COMPARTILHAMENTO DE INFRAESTRURA",
            "unidade_medida": "POSTE",
            "valor_unitario": 51.93041
        },
        {
            "item_contrato": "Item 26",
            "descricao": "SERVIÇO FISCALIZAÇÃO OBRAS URBANAS POSTE",
            "unidade_medida": "POSTE",
            "valor_unitario": 63.26145
        },
        {
            "item_contrato": "Item 27",
            "descricao": "SERVIÇO DE FISCALIZAÇÃO DE OBRAS RURAIS POSTE",
            "unidade_medida": "POSTE",
            "valor_unitario": 45.32416
        },
        {
            "item_contrato": "Item 28",
            "descricao": "SERV PROJ ESTRATIFICAÇÃO DO SOLO PARA EQUIPAMENTO",
            "unidade_medida": "PROJETO MALHA",
            "valor_unitario": 566.42516
        }
    ],
    "2042": [
        {
            "item_contrato": "Item 01",
            "descricao": "ELABORAÇÃO RELATORIO VISITA A CAMPO NÃO ATENDIMENTO",
            "unidade_medida": "NOTA",
            "valor_unitario": 220.433671
        },
        {
            "item_contrato": "Item 02",
            "descricao": "SERVIÇO DE LEVANTAMENTO E PRE-CADASTRO DE UC POR UC",
            "unidade_medida": "FICHA",
            "valor_unitario": 98.320436
        },
        {
            "item_contrato": "Item 03",
            "descricao": "SERVIÇO DE CADASTRO UC NO SISTEMA",
            "unidade_medida": "CC",
            "valor_unitario": 39.770064
        },
        {
            "item_contrato": "Item 04",
            "descricao": "SERVIÇO CONVERSÃO DO CAD PROJ POR PONTO",
            "unidade_medida": "POSTE",
            "valor_unitario": 25.408652
        },
        {
            "item_contrato": "Item 05",
            "descricao": "SERVIÇOS PROJ EXPANSÃO RD",
            "unidade_medida": "POSTE",
            "valor_unitario": 85.063748
        },
        {
            "item_contrato": "Item 06",
            "descricao": "SERVIÇOS PROJ PONTO ESPECIFICAÇÃO INSTALAÇÃO EQUIPAMENTO",
            "unidade_medida": "PROJETO",
            "valor_unitario": 544.628932
        },
        {
            "item_contrato": "Item 07",
            "descricao": "SERVIÇOS DE LEVANTAMENTO EM CAMPO P/RESPOSTA CLIENTE",
            "unidade_medida": "POSTE",
            "valor_unitario": 74.016508
        },
        {
            "item_contrato": "Item 08",
            "descricao": "SERVIÇO DE ANÁLISE PROJETOS DE TERCEIROS - SUBESTAÇÕES",
            "unidade_medida": "PROJETO",
            "valor_unitario": 100.529884
        },
        {
            "item_contrato": "Item 09",
            "descricao": "SERVIÇO DE ANÁLISE PROJETOS DE TERCEIROS - CENTRO DE MEDIÇÃO",
            "unidade_medida": "PROJETO",
            "valor_unitario": 115.99602
        },
        {
            "item_contrato": "Item 10",
            "descricao": "SERVIÇO ANÁLISE PROJETOS DE TERCEIROS - CONSTRUÇÃO DE REDE",
            "unidade_medida": "PROJETO",
            "valor_unitario": 132.56688
        },
        {
            "item_contrato": "Item 13",
            "descricao": "SERVIÇO LEVANTAMENTO E PROJETOS RD SUBTERRÂNEA MT/BT",
            "unidade_medida": "KM",
            "valor_unitario": 799.751147
        },
        {
            "item_contrato": "Item 14",
            "descricao": "SERVIÇO LEVANTAMENTO E PROJETOS RD SUBTER ÁREA TOMBADA",
            "unidade_medida": "KM",
            "valor_unitario": 9549.052957
        },
        {
            "item_contrato": "Item 15",
            "descricao": "SERVIÇO LEVANTAMENTO E PROJETOS RD TRAVESSIA DE RIO POSTE",
            "unidade_medida": "PROJETO / VERBA",
            "valor_unitario": 2864.715887
        },
        {
            "item_contrato": "Item 16",
            "descricao": "SERVIÇO LEVANTAMENTO E PROJETOS RD TRAVESSIA RIO TORRE",
            "unidade_medida": "PROJETO / VERBA",
            "valor_unitario": 66843.370696
        },
        {
            "item_contrato": "Item 17",
            "descricao": "SERVIÇO LEVANTAMENTO E PROJETOS SISTEMA ISOLAMENTO RIBEIRINHO",
            "unidade_medida": "CONSUMIDOR",
            "valor_unitario": 347.98806
        },
        {
            "item_contrato": "Item 18",
            "descricao": "SERVIÇO PROJETO EXPANSÃO RD SMC",
            "unidade_medida": "CONSUMIDOR",
            "valor_unitario": 88.173468
        },
        {
            "item_contrato": "Item 19",
            "descricao": "SERVIÇO ELABORAÇÃO ANTEPROJETO C/ORÇAMENTO",
            "unidade_medida": "POSTE",
            "valor_unitario": 44.18896
        },
        {
            "item_contrato": "Item 20",
            "descricao": "SERVIÇO DE LEVANTAMENTO DE CAMPO P/ ATUALIZAÇÃO DE CADASTRO",
            "unidade_medida": "POSTE",
            "valor_unitario": 61.864544
        },
        {
            "item_contrato": "Item 28",
            "descricao": "SERV PROJ ESTRATIFICAÇÃO DO SOLO PARA EQUIPAMENTO",
            "unidade_medida": "PROJETO MALHA",
            "valor_unitario": 814.640131
        },
        {
            "item_contrato": "Item 21",
            "descricao": "SERVIÇO DE LEVANTAMENTO E ESTUDOS AMBIENTAIS",
            "unidade_medida": "KM",
            "valor_unitario": 1507.962371
        },
        {
            "item_contrato": "Item 22",
            "descricao": "SERVIÇO LEVANTAMENTO LEVANTAMENTO E DISPENSA  DE LICENÇA AMBIENTAL",
            "unidade_medida": "KM",
            "valor_unitario": 1130.971778
        },
        {
            "item_contrato": "Item 23",
            "descricao": "SERV ADMIN DE COMISSIONAMENTO DE OBRAS",
            "unidade_medida": "COLABORADOR",
            "valor_unitario": 0.0
        },
        {
            "item_contrato": "Item 24",
            "descricao": "SERVIÇO FISCALIZAÇÃO DE DE OBRA NÃO EXECUTADA",
            "unidade_medida": "VISITA",
            "valor_unitario": 306.039171
        },
        {
            "item_contrato": "Item 25",
            "descricao": "SERVIÇO INSPEÇÃO DE COMPARTILHAMENTO DE INFRAESTRURA",
            "unidade_medida": "POSTE",
            "valor_unitario": 67.328618
        },
        {
            "item_contrato": "Item 26",
            "descricao": "SERVIÇO FISCALIZAÇÃO OBRAS URBANAS POSTE",
            "unidade_medida": "POSTE",
            "valor_unitario": 82.0232
        },
        {
            "item_contrato": "Item 27",
            "descricao": "SERVIÇO DE FISCALIZAÇÃO DE OBRAS RURAIS POSTE",
            "unidade_medida": "POSTE",
            "valor_unitario": 58.75863
        }
    ],
    "2043": [
        {
            "item_contrato": "Item 01",
            "descricao": "ELABORAÇÃO RELATORIO VISITA A CAMPO NÃO ATENDIMENTO",
            "unidade_medida": "NOTA",
            "valor_unitario": 183.936015
        },
        {
            "item_contrato": "Item 02",
            "descricao": "SERVIÇO DE LEVANTAMENTO E PRE-CADASTRO DE UC POR UC",
            "unidade_medida": "FICHA",
            "valor_unitario": 58.539172
        },
        {
            "item_contrato": "Item 03",
            "descricao": "SERVIÇO DE CADASTRO UC NO SISTEMA",
            "unidade_medida": "CC",
            "valor_unitario": 23.678766
        },
        {
            "item_contrato": "Item 04",
            "descricao": "SERVIÇO CONVERSÃO DO CAD PROJ POR PONTO",
            "unidade_medida": "POSTE",
            "valor_unitario": 15.128101
        },
        {
            "item_contrato": "Item 05",
            "descricao": "SERVIÇOS PROJ EXPANSÃO RD",
            "unidade_medida": "POSTE",
            "valor_unitario": 50.64625
        },
        {
            "item_contrato": "Item 06",
            "descricao": "SERVIÇOS PROJ PONTO ESPECIFICAÇÃO INSTALAÇÃO EQUIPAMENTO",
            "unidade_medida": "PROJETO",
            "valor_unitario": 324.267547
        },
        {
            "item_contrato": "Item 07",
            "descricao": "SERVIÇOS DE LEVANTAMENTO EM CAMPO P/RESPOSTA CLIENTE",
            "unidade_medida": "POSTE",
            "valor_unitario": 44.068815
        },
        {
            "item_contrato": "Item 08",
            "descricao": "SERVIÇO DE ANÁLISE PROJETOS DE TERCEIROS - SUBESTAÇÕES",
            "unidade_medida": "PROJETO",
            "valor_unitario": 59.854659
        },
        {
            "item_contrato": "Item 09",
            "descricao": "SERVIÇO DE ANÁLISE PROJETOS DE TERCEIROS - CENTRO DE MEDIÇÃO",
            "unidade_medida": "PROJETO",
            "valor_unitario": 69.063068
        },
        {
            "item_contrato": "Item 10",
            "descricao": "SERVIÇO ANÁLISE PROJETOS DE TERCEIROS - CONSTRUÇÃO DE REDE",
            "unidade_medida": "PROJETO",
            "valor_unitario": 78.92619
        },
        {
            "item_contrato": "Item 13",
            "descricao": "SERVIÇO LEVANTAMENTO E PROJETOS RD SUBTERRÂNEA MT/BT",
            "unidade_medida": "KM",
            "valor_unitario": 673.54803
        },
        {
            "item_contrato": "Item 14",
            "descricao": "SERVIÇO LEVANTAMENTO E PROJETOS RD SUBTER ÁREA TOMBADA",
            "unidade_medida": "KM",
            "valor_unitario": 7921.94677
        },
        {
            "item_contrato": "Item 15",
            "descricao": "SERVIÇO LEVANTAMENTO E PROJETOS RD TRAVESSIA DE RIO POSTE",
            "unidade_medida": "PROJETO / VERBA",
            "valor_unitario": 2376.584031
        },
        {
            "item_contrato": "Item 16",
            "descricao": "SERVIÇO LEVANTAMENTO E PROJETOS RD TRAVESSIA RIO TORRE",
            "unidade_medida": "PROJETO / VERBA",
            "valor_unitario": 55453.627391
        },
        {
            "item_contrato": "Item 17",
            "descricao": "SERVIÇO LEVANTAMENTO E PROJETOS SISTEMA ISOLAMENTO RIBEIRINHO",
            "unidade_medida": "CONSUMIDOR",
            "valor_unitario": 564.27561
        },
        {
            "item_contrato": "Item 18",
            "descricao": "SERVIÇO PROJETO EXPANSÃO RD SMC",
            "unidade_medida": "CONSUMIDOR",
            "valor_unitario": 51.502084
        },
        {
            "item_contrato": "Item 19",
            "descricao": "SERVIÇO ELABORAÇÃO ANTEPROJETO C/ORÇAMENTO",
            "unidade_medida": "POSTE",
            "valor_unitario": 26.30974
        },
        {
            "item_contrato": "Item 20",
            "descricao": "SERVIÇO DE LEVANTAMENTO DE CAMPO P/ ATUALIZAÇÃO DE CADASTRO",
            "unidade_medida": "POSTE",
            "valor_unitario": 36.833636
        },
        {
            "item_contrato": "Item 21",
            "descricao": "SERVIÇO DE LEVANTAMENTO E ESTUDOS AMBIENTAIS",
            "unidade_medida": "KM",
            "valor_unitario": 1096.106261
        },
        {
            "item_contrato": "Item 22",
            "descricao": "SERVIÇO LEVANTAMENTO LEVANTAMENTO E DISPENSA  DE LICENÇA AMBIENTAL",
            "unidade_medida": "KM",
            "valor_unitario": 821.633213
        },
        {
            "item_contrato": "Item 23",
            "descricao": "SERV ADMIN DE COMISSIONAMENTO DE OBRAS",
            "unidade_medida": "COLABORADOR",
            "valor_unitario": 0.0
        },
        {
            "item_contrato": "Item 24",
            "descricao": "SERVIÇO FISCALIZAÇÃO DE DE OBRA NÃO EXECUTADA",
            "unidade_medida": "VISITA",
            "valor_unitario": 196.020003
        },
        {
            "item_contrato": "Item 25",
            "descricao": "SERVIÇO INSPEÇÃO DE COMPARTILHAMENTO DE INFRAESTRURA",
            "unidade_medida": "POSTE",
            "valor_unitario": 43.124401
        },
        {
            "item_contrato": "Item 26",
            "descricao": "SERVIÇO FISCALIZAÇÃO OBRAS URBANAS POSTE",
            "unidade_medida": "POSTE",
            "valor_unitario": 52.533361
        },
        {
            "item_contrato": "Item 27",
            "descricao": "SERVIÇO DE FISCALIZAÇÃO DE OBRAS RURAIS POSTE",
            "unidade_medida": "POSTE",
            "valor_unitario": 37.635841
        },
        {
            "item_contrato": "Item 28",
            "descricao": "SERV PROJ ESTRATIFICAÇÃO DO SOLO PARA EQUIPAMENTO",
            "unidade_medida": "PROJETO MALHA",
            "valor_unitario": 251.915761
        }
    ]
}

def _normalizar_item_v8(val):
    if val is None: return None
    m = _re_v8.search(r"(\d+)", str(val).strip())
    if not m: return None
    n = int(m.group(1))
    return f"Item {n:02d}" if 1 <= n <= 99 else None

def _parse_float_v8(val):
    if val is None: return 0.0
    if isinstance(val, (int, float)): return 0.0 if pd.isna(val) else float(val)
    s = str(val).strip().replace("R$", "").replace(" ", "")
    if "," in s and "." in s: s = s.replace(".", "").replace(",", ".")
    elif "," in s: s = s.replace(",", ".")
    try: return float(s)
    except Exception: return 0.0

def _init_db_v8():
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("CREATE TABLE IF NOT EXISTS valores_unitarios (id INTEGER PRIMARY KEY AUTOINCREMENT, projeto TEXT NOT NULL, item_contrato TEXT NOT NULL, descricao TEXT NOT NULL DEFAULT '', unidade_medida TEXT NOT NULL DEFAULT 'UN', valor_unitario REAL NOT NULL DEFAULT 0, origem_arquivo TEXT NOT NULL DEFAULT '', atualizado_em TEXT NOT NULL, UNIQUE(projeto, item_contrato))")
    cur.execute("CREATE TABLE IF NOT EXISTS metas_financeiras_parametros (projeto TEXT PRIMARY KEY, meta_projetos_colab REAL NOT NULL, meta_postes_colab REAL NOT NULL, valor_ref_projeto REAL NOT NULL DEFAULT 0, valor_ref_poste REAL NOT NULL DEFAULT 0, meta_mensal_fixa REAL NOT NULL DEFAULT 0, atualizado_em TEXT NOT NULL)")
    cur.execute("CREATE TABLE IF NOT EXISTS custos_itens_contrato (id INTEGER PRIMARY KEY AUTOINCREMENT, projeto TEXT NOT NULL, mes_referencia TEXT NOT NULL, item_contrato TEXT NOT NULL, custo_total REAL NOT NULL DEFAULT 0, observacao TEXT NOT NULL DEFAULT '', atualizado_em TEXT NOT NULL, UNIQUE(projeto, mes_referencia, item_contrato))")
    agora = _dt_v8.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    for cod, cfg in PROJETOS_CONFIG.items():
        metas = cfg.get("metas", {})
        cur.execute("INSERT OR IGNORE INTO metas_financeiras_parametros (projeto, meta_projetos_colab, meta_postes_colab, valor_ref_projeto, valor_ref_poste, meta_mensal_fixa, atualizado_em) VALUES (?, ?, ?, ?, ?, ?, ?)", (cod, float(metas.get("Projetos", 4.5)), float(metas.get("Fiscalização", 30.0)), 0.0, 0.0, 0.0, agora))
        for it in VALORES_UNITARIOS_SEED_V8.get(cod, []):
            cur.execute("INSERT OR IGNORE INTO valores_unitarios (projeto, item_contrato, descricao, unidade_medida, valor_unitario, origem_arquivo, atualizado_em) VALUES (?, ?, ?, ?, ?, ?, ?)", (cod, it["item_contrato"], it["descricao"] or DESCRICOES_ITEM.get(it["item_contrato"], ""), it["unidade_medida"] or "UN", float(it["valor_unitario"]), "2026 - Controle Medições.xlsx (Seed)", agora))
    conn.commit()
    conn.close()

def _importar_valores_unitarios_excel_v8(caminho_xlsx: str, cod_alvo: str = None) -> dict:
    xls = pd.ExcelFile(caminho_xlsx)
    mapa_abas = {"2041": ["PARÁ", "PARÁ PREVISÃO"], "2042": ["AMAPÁ ", "AMAPÁ"], "2043": ["GO"]}
    projetos_processar = [cod_alvo] if cod_alvo in mapa_abas else list(mapa_abas.keys())
    conn = get_conn()
    cur = conn.cursor()
    agora = _dt_v8.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    nome_arq = os.path.basename(caminho_xlsx)
    resumo = {}
    for cod in projetos_processar:
        aba = next((a for a in mapa_abas[cod] if a in xls.sheet_names), None)
        if not aba: continue
        df_raw = pd.read_excel(caminho_xlsx, sheet_name=aba, header=None)
        hdr_idx = next((i for i in range(min(15, len(df_raw))) if any(str(x).strip().lower() == "item" for x in df_raw.iloc[i].tolist() if pd.notna(x))), None)
        if hdr_idx is None: continue
        headers = [str(x).strip() if pd.notna(x) else "" for x in df_raw.iloc[hdr_idx].tolist()]
        vu_cols = [idx for idx, h in enumerate(headers) if "valo" in h.lower() and "unit" in h.lower()]
        desc_idx = next((idx for idx, h in enumerate(headers) if "descri" in h.lower()), 1)
        unid_idx = next((idx for idx, h in enumerate(headers) if "unid" in h.lower()), None)
        qtd_itens = 0
        for i in range(hdr_idx + 1, len(df_raw)):
            row = df_raw.iloc[i].tolist()
            ic = _normalizar_item_v8(row[0] if len(row) > 0 else None)
            if not ic: continue
            desc = str(row[desc_idx]).strip() if desc_idx < len(row) and pd.notna(row[desc_idx]) else DESCRICOES_ITEM.get(ic, "")
            unid = str(row[unid_idx]).strip() if unid_idx is not None and unid_idx < len(row) and pd.notna(row[unid_idx]) else "UN"
            vu_base = _parse_float_v8(row[vu_cols[0]]) if len(vu_cols) >= 1 else 0.0
            vu_reaj = _parse_float_v8(row[vu_cols[1]]) if len(vu_cols) >= 2 else vu_base
            vu_final = vu_reaj if vu_reaj > 0 else vu_base
            cur.execute("INSERT INTO valores_unitarios (projeto, item_contrato, descricao, unidade_medida, valor_unitario, origem_arquivo, atualizado_em) VALUES (?, ?, ?, ?, ?, ?, ?) ON CONFLICT(projeto, item_contrato) DO UPDATE SET descricao = excluded.descricao, unidade_medida = excluded.unidade_medida, valor_unitario = excluded.valor_unitario, origem_arquivo = excluded.origem_arquivo, atualizado_em = excluded.atualizado_em", (cod, ic, desc, unid, vu_final, nome_arq, agora))
            qtd_itens += 1
        resumo[cod] = {"aba": aba, "itens_atualizados": qtd_itens}
    conn.commit()
    conn.close()
    return resumo

def _montar_dados_financeiro_v8(cod_projeto: str, mes_sel: str = None, disc_sel: str = "TODAS") -> dict:
    cfg = PROJETOS_CONFIG[cod_projeto]
    df_all = carregar_df_projeto(cod_projeto)
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("SELECT item_contrato, descricao, unidade_medida, valor_unitario, origem_arquivo, atualizado_em FROM valores_unitarios WHERE projeto = ?", (cod_projeto,))
    precos_map = {r["item_contrato"]: dict(r) for r in cur.fetchall()}
    cur.execute("SELECT * FROM metas_financeiras_parametros WHERE projeto = ?", (cod_projeto,))
    row_meta = cur.fetchone()
    meta_cfg = dict(row_meta) if row_meta else {"projeto": cod_projeto, "meta_projetos_colab": float(cfg["metas"].get("Projetos", 4.5)), "meta_postes_colab": float(cfg["metas"].get("Fiscalização", 30.0)), "valor_ref_projeto": 0.0, "valor_ref_poste": 0.0, "meta_mensal_fixa": 0.0}
    cur.execute("SELECT mes_referencia, item_contrato, custo_total, observacao FROM custos_itens_contrato WHERE projeto = ?", (cod_projeto,))
    custos_map = {(r["mes_referencia"], r["item_contrato"]): dict(r) for r in cur.fetchall()}
    conn.close()
    if df_all.empty:
        return {"loaded": False, "projeto": cfg, "meses": [], "mes_selecionado": "", "metas": meta_cfg, "kpis": {}, "serie_mensal": [], "itens": []}
    df_w = df_all.copy()
    df_w["mes"] = df_w["data_dt"].dt.strftime("%Y-%m")
    df_w["item_norm"] = df_w["item_contrato"].apply(lambda x: _normalizar_item_v8(x) or str(x))
    def _valor_linha(r):
        vu = float(precos_map.get(r["item_norm"], {}).get("valor_unitario", 0.0))
        disc = str(r["disciplina"])
        if disc == "Ambiental" and float(r["qtd_km_amb"]) > 0: qtd = float(r["qtd_km_amb"])
        elif disc == "SMC" and float(r["qtd_ucs"]) > 0: qtd = float(r["qtd_ucs"])
        elif float(r["qtd_postes"]) > 0: qtd = float(r["qtd_postes"])
        else: qtd = float(r["qtd_projetos"])
        return qtd * vu
    df_w["receita_calc"] = df_w.apply(_valor_linha, axis=1)
    meses = sorted(df_w["mes"].dropna().unique().tolist())
    if not mes_sel or mes_sel not in meses: mes_sel = meses[-1]
    idx_mes = meses.index(mes_sel)
    mes_ant = meses[idx_mes - 1] if idx_mes > 0 else None
    vu_proj_ref = float(meta_cfg.get("valor_ref_projeto") or 0.0) or float(precos_map.get("Item 05", {}).get("valor_unitario", 0.0) or 45.0)
    vu_post_ref = float(meta_cfg.get("valor_ref_poste") or 0.0) or float(precos_map.get("Item 26", {}).get("valor_unitario", 0.0) or 35.0)
    meta_proj_colab = float(meta_cfg.get("meta_projetos_colab", 4.5))
    meta_post_colab = float(meta_cfg.get("meta_postes_colab", 30.0))
    meta_fixa = float(meta_cfg.get("meta_mensal_fixa") or 0.0)
    serie_mensal = []
    for m in meses:
        sub_m = df_w[df_w["mes"] == m]
        rec_m = float(sub_m["receita_calc"].sum())
        colabs_m = int(sub_m["colaborador"].nunique())
        dias_m = int(sub_m["data"].nunique())
        meta_m = meta_fixa if meta_fixa > 0 else colabs_m * max(1, dias_m) * ((meta_proj_colab * vu_proj_ref) + (meta_post_colab * vu_post_ref)) * 0.25
        serie_mensal.append({"mes": m, "receita": round(rec_m, 2), "meta": round(meta_m, 2), "colabs": colabs_m, "dias": dias_m, "alcancado": rec_m >= meta_m if meta_m > 0 else True})
    df_mes = df_w[df_w["mes"] == mes_sel]
    df_mes_f = df_mes[df_mes["disciplina"] == disc_sel] if (disc_sel and disc_sel != "TODAS") else df_mes
    df_ant = df_w[df_w["mes"] == mes_ant] if mes_ant else pd.DataFrame()
    if disc_sel and disc_sel != "TODAS" and not df_ant.empty: df_ant = df_ant[df_ant["disciplina"] == disc_sel]
    grp_atual = df_mes_f.groupby(["item_norm", "disciplina"], as_index=False).agg(qtd_projetos=("qtd_projetos", "sum"), qtd_postes=("qtd_postes", "sum"), qtd_ucs=("qtd_ucs", "sum"), qtd_km_amb=("qtd_km_amb", "sum"), qtd_km_fisc=("qtd_km_fisc", "sum"), receita=("receita_calc", "sum"))
    grp_ant = {}
    if not df_ant.empty:
        ga = df_ant.groupby("item_norm", as_index=False).agg(qtd_projetos=("qtd_projetos", "sum"), qtd_postes=("qtd_postes", "sum"), receita=("receita_calc", "sum"))
        for _, r in ga.iterrows(): grp_ant[str(r["item_norm"])] = dict(r)
    itens_out, tot_rec, tot_custo = [], 0.0, 0.0
    for _, r in grp_atual.iterrows():
        ic, disc = str(r["item_norm"]), str(r["disciplina"])
        p_info = precos_map.get(ic, {})
        vu, unid = float(p_info.get("valor_unitario", 0.0)), str(p_info.get("unidade_medida", "UN"))
        desc = str(p_info.get("descricao") or DESCRICOES_ITEM.get(ic, "Atividade"))
        qp, qpo, quc, qka, qkf, rec = float(r["qtd_projetos"]), float(r["qtd_postes"]), float(r["qtd_ucs"]), float(r["qtd_km_amb"]), float(r["qtd_km_fisc"]), float(r["receita"])
        c_info = custos_map.get((mes_sel, ic), {})
        custo, obs = float(c_info.get("custo_total", 0.0)), str(c_info.get("observacao", ""))
        margem_rs = rec - custo
        margem_pct = (margem_rs / rec * 100.0) if rec > 0 else 0.0
        ant = grp_ant.get(ic)
        if ant is None: status_ev, var_rec_pct, var_prod_pct = "NOVO", None, None
        else:
            rec_ant = float(ant.get("receita", 0.0))
            prod_atual = qp + qpo + quc + qka + qkf
            prod_ant = float(ant.get("qtd_projetos", 0.0)) + float(ant.get("qtd_postes", 0.0))
            var_rec_pct = ((rec - rec_ant) / rec_ant * 100.0) if rec_ant > 0 else (100.0 if rec > 0 else 0.0)
            var_prod_pct = ((prod_atual - prod_ant) / prod_ant * 100.0) if prod_ant > 0 else (100.0 if prod_atual > 0 else 0.0)
            status_ev = "EVOLUCAO" if (var_prod_pct > 1.0 or var_rec_pct > 1.0) else ("QUEDA" if (var_prod_pct < -1.0 or var_rec_pct < -1.0) else "ESTAVEL")
        tot_rec += rec; tot_custo += custo
        itens_out.append({"item_contrato": ic, "descricao": desc, "disciplina": disc, "unidade_medida": unid, "valor_unitario": round(vu, 4), "qtd_projetos": int(qp), "qtd_postes": round(qpo, 2), "qtd_ucs": round(quc, 2), "qtd_km": round(qka + qkf, 2), "receita": round(rec, 2), "custo": round(custo, 2), "margem_rs": round(margem_rs, 2), "margem_pct": round(margem_pct, 1), "status_ev": status_ev, "var_rec_pct": round(var_rec_pct, 1) if var_rec_pct is not None else None, "var_prod_pct": round(var_prod_pct, 1) if var_prod_pct is not None else None, "observacao": obs})
    itens_out.sort(key=lambda x: x["receita"], reverse=True)
    colabs_ativos = int(df_mes["colaborador"].nunique()) if not df_mes.empty else 0
    dias_ativos = int(df_mes["data"].nunique()) if not df_mes.empty else 0
    meta_atual = next((s["meta"] for s in serie_mensal if s["mes"] == mes_sel), 0.0)
    saldo = tot_rec - meta_atual
    margem_global_rs = tot_rec - tot_custo
    margem_global_pct = (margem_global_rs / tot_rec * 100.0) if tot_rec > 0 else 0.0
    return {"loaded": True, "projeto": cfg, "meses": meses, "mes_selecionado": mes_sel, "mes_anterior": mes_ant, "disciplina": disc_sel, "metas": meta_cfg, "kpis": {"arrecadacao_atual": round(tot_rec, 2), "meta_estimada": round(meta_atual, 2), "saldo_rs": round(saldo, 2), "atingimento_pct": round((tot_rec / meta_atual * 100.0), 1) if meta_atual > 0 else 100.0, "alcancado": tot_rec >= meta_atual if meta_atual > 0 else True, "colaboradores_ativos": colabs_ativos, "dias_ativos": dias_ativos, "custo_total": round(tot_custo, 2), "margem_rs": round(margem_global_rs, 2), "margem_pct": round(margem_global_pct, 1)}, "serie_mensal": serie_mensal, "itens": itens_out}

@app.route("/api/projeto/<cod>/financeiro")
def api_financeiro_v8(cod):
    if cod not in PROJETOS_CONFIG: return jsonify({"ok": False}), 404
    mes = request.args.get("mes") or None
    disc = request.args.get("disciplina") or "TODAS"
    dados = _montar_dados_financeiro_v8(cod, mes_sel=mes, disc_sel=disc)
    dados["ok"] = True
    return jsonify(dados)

@app.route("/api/projeto/<cod>/financeiro/importar_valores", methods=["POST"])
def api_financeiro_importar_v8(cod):
    if cod not in PROJETOS_CONFIG: return jsonify({"ok": False, "error": "Projeto inválido"}), 404
    arq = request.files.get("arquivo")
    if not arq or not arq.filename: return jsonify({"ok": False, "error": "Envie o arquivo .xlsx"}), 400
    tmp_dir = os.path.join(WORKSPACE_DIR, "financeiro_tmp"); os.makedirs(tmp_dir, exist_ok=True)
    tmp_path = os.path.join(tmp_dir, f"{cod}_{arq.filename}"); arq.save(tmp_path)
    try: return jsonify({"ok": True, "resumo": _importar_valores_unitarios_excel_v8(tmp_path, cod_alvo=cod)})
    except Exception as exc: return jsonify({"ok": False, "error": str(exc)}), 500

@app.route("/api/projeto/<cod>/financeiro/metas", methods=["POST"])
def api_financeiro_metas_v8(cod):
    if cod not in PROJETOS_CONFIG: return jsonify({"ok": False}), 404
    body = request.get_json(force=True)
    agora = _dt_v8.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn = get_conn(); cur = conn.cursor()
    cur.execute("INSERT INTO metas_financeiras_parametros (projeto, meta_projetos_colab, meta_postes_colab, valor_ref_projeto, valor_ref_poste, meta_mensal_fixa, atualizado_em) VALUES (?, ?, ?, ?, ?, ?, ?) ON CONFLICT(projeto) DO UPDATE SET meta_projetos_colab = excluded.meta_projetos_colab, meta_postes_colab = excluded.meta_postes_colab, valor_ref_projeto = excluded.valor_ref_projeto, valor_ref_poste = excluded.valor_ref_poste, meta_mensal_fixa = excluded.meta_mensal_fixa, atualizado_em = excluded.atualizado_em", (cod, _parse_float_v8(body.get("meta_projetos_colab", 4.5)), _parse_float_v8(body.get("meta_postes_colab", 30.0)), _parse_float_v8(body.get("valor_ref_projeto", 0.0)), _parse_float_v8(body.get("valor_ref_poste", 0.0)), _parse_float_v8(body.get("meta_mensal_fixa", 0.0)), agora))
    conn.commit(); conn.close()
    return jsonify({"ok": True})

@app.route("/api/projeto/<cod>/financeiro/custo_item", methods=["POST"])
def api_financeiro_custo_v8(cod):
    if cod not in PROJETOS_CONFIG: return jsonify({"ok": False}), 404
    body = request.get_json(force=True)
    agora = _dt_v8.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn = get_conn(); cur = conn.cursor()
    cur.execute("INSERT INTO custos_itens_contrato (projeto, mes_referencia, item_contrato, custo_total, observacao, atualizado_em) VALUES (?, ?, ?, ?, ?, ?) ON CONFLICT(projeto, mes_referencia, item_contrato) DO UPDATE SET custo_total = excluded.custo_total, observacao = excluded.observacao, atualizado_em = excluded.atualizado_em", (cod, str(body.get("mes_referencia", "")).strip(), str(body.get("item_contrato", "")).strip(), _parse_float_v8(body.get("custo_total", 0.0)), str(body.get("observacao", "")).strip(), agora))
    conn.commit(); conn.close()
    return jsonify({"ok": True})

@app.route("/api/projeto/<cod>/financeiro/exportar_excel")
def api_financeiro_exportar_v8(cod):
    if cod not in PROJETOS_CONFIG: return "Projeto inválido", 404
    mes = request.args.get("mes") or None; disc = request.args.get("disciplina") or "TODAS"
    dados = _montar_dados_financeiro_v8(cod, mes_sel=mes, disc_sel=disc)
    df_itens = pd.DataFrame(dados.get("itens", []))
    buf = _io_v8.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        if df_itens.empty: pd.DataFrame([{"info": "Sem dados para o período"}]).to_excel(writer, sheet_name="Financeiro", index=False)
        else: df_itens.to_excel(writer, sheet_name="Financeiro_Itens", index=False)
        pd.DataFrame(dados.get("serie_mensal", [])).to_excel(writer, sheet_name="Serie_Mensal", index=False)
    buf.seek(0)
    nome_arq = f"FINANCEIRO_{cod}_{dados.get('mes_selecionado', 'GERAL')}.xlsx"
    return send_file(buf, as_attachment=True, download_name=nome_arq, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/favicon.ico")
def favicon_v8(): return ("", 204)

_PATCH_V8_JS = r"""<script>
(function(){
  function fmtBRL(v){ return Number(v||0).toLocaleString("pt-BR",{style:"currency",currency:"BRL"}); }
  function fmtNum(v,c=1){ return Number(v||0).toLocaleString("pt-BR",{minimumFractionDigits:c,maximumFractionDigits:c}); }

  function buildGraficoFinSVG(serie){
    if (!serie || !serie.length) return "<div style='color:#64748B;padding:10px;'>Sem histórico mensal.</div>";
    const maxV = Math.max(1, ...serie.map(s => Math.max(s.receita||0, s.meta||0)));
    const w=820, h=245, padL=64, step=(w-padL-24)/serie.length;
    const bars = serie.map((s,i)=>{
      const x=padL+i*step;
      const hRec=((s.receita||0)/maxV)*170;
      const hMeta=((s.meta||0)/maxV)*170;
      const cor = s.alcancado ? "#2E7D32" : "#C55A11";
      return `<rect x="${x+4}" y="${195-hMeta}" width="${Math.max(12,step*0.36)}" height="${hMeta}" rx="3" fill="#94A3B8" opacity="0.78"/>`
        + `<text x="${x+4+Math.max(6,step*0.18)}" y="${190-hMeta}" text-anchor="middle" font-size="8.5" fill="#475569">Meta</text>`
        + `<rect x="${x+10+step*0.36}" y="${195-hRec}" width="${Math.max(12,step*0.36)}" height="${hRec}" rx="3" fill="${cor}"/>`
        + `<text x="${x+10+step*0.36+Math.max(6,step*0.18)}" y="${190-hRec}" text-anchor="middle" font-size="8.5" font-weight="700" fill="${cor}">${s.alcancado?"OK":"!"}</text>`
        + `<text x="${x+step*0.50}" y="213" text-anchor="middle" font-size="10.5" font-weight="700" fill="#0E2841">${s.mes}</text>`
        + `<text x="${x+step*0.50}" y="228" text-anchor="middle" font-size="9" fill="#475569">${s.colabs} colab. • ${s.dias}d</text>`;
    }).join("");
    return `<div style="display:flex;gap:14px;font-size:0.78rem;font-weight:700;margin-bottom:6px;">
      <span><i style="display:inline-block;width:11px;height:11px;background:#94A3B8;border-radius:2px;"></i> Meta Estimada (Colab. × Dias × Proj./Postes)</span>
      <span style="color:#2E7D32;"><i style="display:inline-block;width:11px;height:11px;background:#2E7D32;border-radius:2px;"></i> Arrecadação (Meta Alcançada)</span>
      <span style="color:#C55A11;"><i style="display:inline-block;width:11px;height:11px;background:#C55A11;border-radius:2px;"></i> Arrecadação (Abaixo da Meta)</span>
    </div>
    <svg width="100%" height="245" viewBox="0 0 ${w} ${h}">
      <line x1="${padL}" y1="195" x2="${w-12}" y2="195" stroke="#94A3B8"/>
      <line x1="${padL}" y1="22" x2="${padL}" y2="195" stroke="#CBD5E1"/>
      ${bars}
    </svg>`;
  }

  async function renderFinanceiroV8(mc, cod){
    window.state = window.state || {};
    state.finMes = state.finMes || {};
    state.finDisc = state.finDisc || {};
    const qs = new URLSearchParams({mes: state.finMes[cod]||"", disciplina: state.finDisc[cod]||"TODAS"});
    const d = await fetch(`/api/projeto/${cod}/financeiro?${qs.toString()}`).then(r=>r.json());
    if (!d.loaded){
      mc.innerHTML += `<div class="upload-gate"><h4>Sem dados registrados no SQLite para ${cod}</h4><p>Faça o upload e salve no banco para calcular o financeiro.</p></div>`;
      return;
    }
    state.finMes[cod] = d.mes_selecionado;
    const k = d.kpis || {};
    const mCfg = d.metas || {};
    const optsMes = (d.meses||[]).map(m=>`<option value="${m}" ${m===d.mes_selecionado?"selected":""}>${m}</option>`).join("");
    const optsDisc = ["TODAS","Projetos","Fiscalização","Ambiental","SMC"].map(x=>`<option value="${x}" ${x===d.disciplina?"selected":""}>${x}</option>`).join("");

    const rows = (d.itens||[]).map(it=>{
      const vRec = it.var_rec_pct;
      const vProd = it.var_prod_pct;
      let badge = `<span class="pill">Novo/Est.</span>`;
      if (it.status_ev === "EVOLUCAO") {
        badge = `<span class="pill" style="background:#DCFCE7;color:#166534;">▲ ${vRec!==null?`+${fmtNum(vRec,1)}%`:""}</span>`;
      } else if (it.status_ev === "QUEDA") {
        badge = `<span class="pill" style="background:#FEE2E2;color:#991B1B;">▼ ${vRec!==null?`${fmtNum(vRec,1)}%`:""}</span>`;
      }
      const prodMom = vProd === null ? "-" : `${vProd>=0?"+":""}${fmtNum(vProd,1)}%`;
      const corMargem = (it.margem_rs||0) >= 0 ? "#166534" : "#991B1B";
      return `<tr>
        <td class="left"><strong>${it.item_contrato}</strong><div style="font-size:0.74rem;color:#64748B;">${it.descricao}</div></td>
        <td>${it.disciplina}</td>
        <td>${it.unidade_medida}</td>
        <td>${it.qtd_projetos}</td>
        <td>${fmtNum(it.qtd_postes,0)}</td>
        <td>${fmtNum(it.qtd_ucs,0)}</td>
        <td>${fmtNum(it.qtd_km,2)}</td>
        <td>${fmtBRL(it.valor_unitario)}</td>
        <td><strong>${fmtBRL(it.receita)}</strong></td>
        <td>${fmtBRL(it.custo)}</td>
        <td style="color:${corMargem};font-weight:700;">${fmtBRL(it.margem_rs)} (${fmtNum(it.margem_pct,1)}%)</td>
        <td>${badge}<div style="font-size:0.71rem;color:#475569;">Prod.: ${prodMom}</div></td>
        <td><button class="btn btn-sm" onclick="abrirModalCustoV8('${cod}','${d.mes_selecionado}','${it.item_contrato}',${it.custo},'${(it.observacao||"").replace(/'/g,"")}')">✏️ Custo</button></td>
      </tr>`;
    }).join("");

    mc.innerHTML += `
      <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px;margin-bottom:12px;">
        <div>
          <div class="sec-title">💰 Módulo Financeiro — ${d.projeto.nome} (Mês: ${d.mes_selecionado} • ${k.colaboradores_ativos||0} colab. ativos)</div>
          <div class="sec-sub" style="margin-bottom:0;">Comparativo com mês anterior (${d.mes_anterior||"início"}), metas por colaborador (projetos/postes) e detalhamento de custos.</div>
        </div>
        <div style="display:flex;gap:8px;flex-wrap:wrap;">
          <select class="form-control" style="width:130px;" onchange="state.finMes['${cod}']=this.value;renderFinV8View('${cod}');">${optsMes}</select>
          <select class="form-control" style="width:145px;" onchange="state.finDisc['${cod}']=this.value;renderFinV8View('${cod}');">${optsDisc}</select>
          <a class="btn btn-navy btn-sm" href="/api/projeto/${cod}/financeiro/exportar_excel?mes=${d.mes_selecionado}&disciplina=${d.disciplina}">⬇️ Exportar .xlsx</a>
        </div>
      </div>

      <div class="kpi-grid">
        <div class="kpi-card"><div class="k-lbl">Arrecadação Atual</div><div class="k-val">${fmtBRL(k.arrecadacao_atual)}</div><div class="k-sub">${k.dias_ativos||0} dias ativos no mês</div></div>
        <div class="kpi-card"><div class="k-lbl">Meta Estimada (Mês)</div><div class="k-val">${fmtBRL(k.meta_estimada)}</div><div class="k-sub">Atingimento: ${fmtNum(k.atingimento_pct,1)}%</div></div>
        <div class="kpi-card"><div class="k-lbl">Saldo vs Meta</div><div class="k-val" style="color:${k.alcancado?"#2E7D32":"#C55A11"};">${fmtBRL(k.saldo_rs)}</div><div class="k-sub">${k.alcancado?"✅ Meta Alcançada":"⚠️ Abaixo da Meta"}</div></div>
        <div class="kpi-card"><div class="k-lbl">Margem (Receita - Custo)</div><div class="k-val" style="color:${(k.margem_rs||0)>=0?"#2E7D32":"#991B1B"};">${fmtBRL(k.margem_rs)}</div><div class="k-sub">Custo: ${fmtBRL(k.custo_total)} (${fmtNum(k.margem_pct,1)}%)</div></div>
      </div>

      <div class="chart-card" style="margin-bottom:14px;">
        <div class="chart-title">📈 Arrecadação Mensal vs Meta Estimada (por Colaborador, Projetos e Postes)</div>
        ${buildGraficoFinSVG(d.serie_mensal)}
      </div>

      <div class="upload-grid" style="margin-bottom:14px;">
        <div class="upload-box">
          <label>📥 Importar Planilha de Valores Unitários (2026 - Controle Medições.xlsx)</label>
          <div style="display:flex;gap:8px;flex-wrap:wrap;">
            <input id="fin-xlsx-${cod}" type="file" accept=".xlsx,.xlsm" class="form-control" style="max-width:320px;">
            <button class="btn btn-primary btn-sm" onclick="importarValoresV8('${cod}')">Atualizar Valores</button>
          </div>
        </div>
        <div class="upload-box">
          <label>🎯 Parâmetros de Meta Mínima por Colaborador</label>
          <div style="display:grid;grid-template-columns:repeat(4,1fr);gap:6px;align-items:end;">
            <div><span style="font-size:0.71rem;">Proj./dia</span><input id="m-proj-${cod}" type="number" step="0.5" class="form-control" value="${mCfg.meta_projetos_colab||4.5}"></div>
            <div><span style="font-size:0.71rem;">Postes/dia</span><input id="m-post-${cod}" type="number" step="1" class="form-control" value="${mCfg.meta_postes_colab||30}"></div>
            <div><span style="font-size:0.71rem;">Vlr Ref Proj.</span><input id="m-vproj-${cod}" type="number" step="1" class="form-control" value="${mCfg.valor_ref_projeto||0}"></div>
            <div><span style="font-size:0.71rem;">Vlr Ref Poste</span><input id="m-vpost-${cod}" type="number" step="1" class="form-control" value="${mCfg.valor_ref_poste||0}"></div>
          </div>
          <button class="btn btn-sm" style="margin-top:6px;" onclick="salvarMetasV8('${cod}')">💾 Salvar Metas</button>
        </div>
      </div>

      <div class="sec-title">📋 Detalhamento por Item de Contrato — Produtividade, Receita, Custos e Evolução MoM</div>
      <div class="table-wrap"><table class="afa-table">
        <thead><tr>
          <th class="left">Item / Descrição</th><th>Disc.</th><th>Unid.</th><th>Proj.</th><th>Postes</th><th>UCs</th><th>KM</th><th>Vlr. Unit.</th><th>Receita</th><th>Custo</th><th>Margem</th><th>Evolução</th><th>Custo</th>
        </tr></thead>
        <tbody>${rows || `<tr><td colspan="13" style="padding:14px;color:#64748B;">Sem itens para o filtro selecionado.</td></tr>`}</tbody>
      </table></div>
    `;
  }

  window.importarValoresV8 = async function(cod){
    const el = document.getElementById(`fin-xlsx-${cod}`);
    if(!el||!el.files||!el.files[0]){ alert("Selecione o arquivo .xlsx primeiro."); return; }
    const fd = new FormData(); fd.append("arquivo", el.files[0]);
    const res = await fetch(`/api/projeto/${cod}/financeiro/importar_valores`,{method:"POST",body:fd}).then(r=>r.json());
    if(res.ok){ alert("Valores unitários importados com sucesso!"); renderFinV8View(cod); }
    else alert("Erro: " + (res.error||"falha"));
  };

  window.salvarMetasV8 = async function(cod){
    const payload = {
      meta_projetos_colab: document.getElementById(`m-proj-${cod}`).value,
      meta_postes_colab: document.getElementById(`m-post-${cod}`).value,
      valor_ref_projeto: document.getElementById(`m-vproj-${cod}`).value,
      valor_ref_poste: document.getElementById(`m-vpost-${cod}`).value,
      meta_mensal_fixa: 0
    };
    const res = await fetch(`/api/projeto/${cod}/financeiro/metas`,{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify(payload)}).then(r=>r.json());
    if(res.ok){ alert("Metas financeiras salvas!"); renderFinV8View(cod); }
  };

  window.abrirModalCustoV8 = async function(cod, mes, item, atual, obsAtual){
    const val = prompt(`Custo total (R$) para ${item} em ${mes}:`, atual||0);
    if(val===null) return;
    const obs = prompt("Observação de custo:", obsAtual||"")||"";
    const res = await fetch(`/api/projeto/${cod}/financeiro/custo_item`,{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({mes_referencia:mes,item_contrato:item,custo_total:val,observacao:obs})}).then(r=>r.json());
    if(res.ok) renderFinV8View(cod);
  };

  window.renderFinV8View = async function(cod){
    const mc = document.getElementById("main-content");
    if(!mc) return;
    const bar = mc.querySelector(".submenu-bar");
    mc.innerHTML = bar ? bar.outerHTML : "";
    await renderFinanceiroV8(mc, cod);
    injetarSubAbasV8();
  };

  function injetarAbasV8(){
    const bar = document.getElementById("main-tabs-bar");
    if (bar && !document.getElementById("tab-fin-global")){
      const b = document.createElement("button");
      b.id="tab-fin-global";
      b.className="main-tab";
      b.textContent="💰 Financeiro Consolidado";
      b.onclick = async () => {
        window.state=window.state||{};
        state.activeTab="FIN_GLOBAL";
        bar.querySelectorAll(".main-tab").forEach(x=>x.classList.remove("active"));
        b.classList.add("active");
        const mc=document.getElementById("main-content");
        const cod=state.finGlobalCod||"2041";
        mc.innerHTML=`<div class="radio-row"><span>Projeto:</span>${["2041","2042","2043"].map(c=>`<button class="submenu-btn ${cod===c?"active":""}" onclick="state.finGlobalCod='${c}';document.getElementById('tab-fin-global').click();">${c}</button>`).join("")}</div><div id="fin-g"></div>`;
        await renderFinanceiroV8(document.getElementById("fin-g"), cod);
      };
      bar.appendChild(b);
    }
  }

  function injetarSubAbasV8(){
    const mc = document.getElementById("main-content");
    if(!mc) return;
    const bar = mc.querySelector(".submenu-bar");
    if(!bar) return;
    const activeMain = document.querySelector("#main-tabs-bar .main-tab.active");
    const txt = activeMain ? activeMain.textContent : "";
    const cod = txt.includes("2041")?"2041":(txt.includes("2042")?"2042":(txt.includes("2043")?"2043":null));
    if(!cod) return;
    if(!bar.querySelector("[data-fin-v8]")){
      const b = document.createElement("button");
      b.setAttribute("data-fin-v8","1");
      b.className="submenu-btn";
      b.textContent="💰 FINANCEIRO";
      b.onclick = () => {
        bar.querySelectorAll(".submenu-btn").forEach(x=>x.classList.remove("active"));
        b.classList.add("active");
        renderFinV8View(cod);
      };
      bar.appendChild(b);
    }
  }

  function rodarTudoV8(){ injetarAbasV8(); injetarSubAbasV8(); }
  rodarTudoV8();
  setInterval(rodarTudoV8, 300);
  document.addEventListener("DOMContentLoaded", rodarTudoV8);
  window.addEventListener("load", rodarTudoV8);
  if (typeof MutationObserver !== "undefined"){
    const obs = new MutationObserver(()=>rodarTudoV8());
    const startObs = ()=>{ if(document.body) obs.observe(document.body,{childList:true,subtree:true}); };
    if(document.body) startObs(); else document.addEventListener("DOMContentLoaded", startObs);
  }
})();
</script>"""

if "_index_unificado" in globals():
    try: app.view_functions["index"] = _index_unificado
    except Exception: pass


def _garantir_rota_index_v8():
    orig_fn = app.view_functions.get("index")
    def _index_v8():
        resp = orig_fn() if callable(orig_fn) else Response(HTML_FRONTEND, mimetype="text/html; charset=utf-8")
        if hasattr(resp, "get_data"):
            try:
                html = resp.get_data(as_text=True)
                if "_PATCH_V8_JS" in globals() and "injetarAbasV8" not in html:
                    if "</body>" in html:
                        html = html.replace("</body>", _PATCH_V8_JS + "\n</body>")
                    else:
                        html = html + "\n" + _PATCH_V8_JS
                    resp.set_data(html)
            except Exception:
                pass
        return resp
    app.view_functions["index"] = _index_v8

_garantir_rota_index_v8()

if __name__ == "__main__":
    init_db()
    _init_db_v8()
    porta = 5000
    url = f"http://127.0.0.1:{porta}"
    print("=" * 72)
    print(" SISTEMA DE GESTÃO DE KPI — AFAPLAN V8 (COM MÓDULO FINANCEIRO)")
    print(f" Ficheiro ativo: {os.path.abspath(__file__)}")
    print(f" Banco de dados: {DB_PATH}")
    print(f" Acesse em: {url}")
    print(" Login padrão: caio.santos | Senha: 204120422043")
    print("=" * 72)
    threading.Timer(1.2, lambda: webbrowser.open(url)).start()
    app.run(host="127.0.0.1", port=porta, debug=False, threaded=True)
