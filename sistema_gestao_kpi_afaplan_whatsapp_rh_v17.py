from urllib.parse import quote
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

_SQLITE_WAL_DONE = False

def get_conn():
    global _SQLITE_WAL_DONE
    conn = sqlite3.connect(DB_PATH, check_same_thread=False, timeout=30.0)
    conn.row_factory = sqlite3.Row
    if not _SQLITE_WAL_DONE:
        try:
            conn.execute("PRAGMA journal_mode=WAL;")
            conn.execute("PRAGMA synchronous=NORMAL;")
            conn.execute("PRAGMA temp_store=MEMORY;")
            conn.execute("PRAGMA cache_size=-16000;")
            _SQLITE_WAL_DONE = True
        except Exception:
            pass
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
    cur.execute("CREATE INDEX IF NOT EXISTS idx_ativ_upsert_key ON atividades (projeto, data, item_contrato, etapa, origem_tipo, arquivo_origem)")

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


def salvar_lote_atividades(cod_projeto: str, registros: list, limpar_projeto: bool = False) -> dict:
    """Insere ou atualiza (UPSERT) atividades sem apagar os demais registros do projeto."""
    if not registros:
        return {"total": 0, "inseridos": 0, "atualizados": 0}
    conn = get_conn()
    cur = conn.cursor()
    agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    if limpar_projeto:
        cur.execute("DELETE FROM atividades WHERE projeto = ?", (cod_projeto,))

    colabs_vistos = set()
    inseridos = 0
    atualizados = 0

    for r in registros:
        disc = r.get("disciplina") or obter_categoria_item(cod_projeto, str(r["item_contrato"]), str(r["tipo_servico"]))
        nm_colab = str(r.get("colaborador") or "").strip()
        dt_iso = str(r.get("data") or "").strip()
        item_c = str(r.get("item_contrato") or "Item 05").strip()
        etapa = str(r.get("etapa") or "Produção").strip()
        orig_t = str(r.get("origem_tipo") or "PRODUCAO").strip()
        tipo_s = str(r.get("tipo_servico") or "PROJETO").strip()
        arq_o = str(r.get("arquivo_origem") or "").strip()
        qp = int(r.get("qtd_projetos", 0))
        qpo = float(r.get("qtd_postes", 0.0))
        quc = float(r.get("qtd_ucs", 0.0))
        qka = float(r.get("qtd_km_amb", 0.0))
        qkf = float(r.get("qtd_km_fisc", 0.0))

        colabs_vistos.add((nm_colab, disc))

        # Chave lógica de UPSERT: projeto + data + colaborador + item_contrato + etapa + origem_tipo + arquivo_origem
        cur.execute(
            """
            SELECT id FROM atividades
            WHERE projeto = ? AND data = ? AND LOWER(TRIM(colaborador)) = LOWER(TRIM(?))
              AND item_contrato = ? AND etapa = ? AND origem_tipo = ? AND arquivo_origem = ?
            LIMIT 1
            """,
            (cod_projeto, dt_iso, nm_colab, item_c, etapa, orig_t, arq_o),
        )
        row_ex = cur.fetchone()
        if row_ex:
            cur.execute(
                """
                UPDATE atividades
                SET colaborador = ?, tipo_servico = ?, disciplina = ?,
                    qtd_projetos = ?, qtd_postes = ?, qtd_ucs = ?, qtd_km_amb = ?, qtd_km_fisc = ?,
                    atualizado_em = ?
                WHERE id = ?
                """,
                (nm_colab, tipo_s, disc, qp, qpo, quc, qka, qkf, agora, row_ex[0]),
            )
            atualizados += 1
        else:
            cur.execute(
                """
                INSERT INTO atividades (
                    projeto, data, colaborador, tipo_servico, item_contrato, disciplina, etapa,
                    origem_tipo, qtd_projetos, qtd_postes, qtd_ucs, qtd_km_amb, qtd_km_fisc,
                    arquivo_origem, atualizado_em
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (cod_projeto, dt_iso, nm_colab, tipo_s, item_c, disc, etapa, orig_t, qp, qpo, quc, qka, qkf, arq_o, agora),
            )
            inseridos += 1

    for nm, disc in colabs_vistos:
        if nm:
            cur.execute(
                "INSERT OR IGNORE INTO colaboradores (projeto, nome, telefone, funcao, disciplina) VALUES (?, ?, ?, ?, ?)",
                (cod_projeto, nm, "Não informado", "Não informada", disc),
            )

    conn.commit()
    conn.close()
    invalidar_cache_projeto(cod_projeto)
    return {"total": inseridos + atualizados, "inseridos": inseridos, "atualizados": atualizados}


_DF_CACHE = {}
_DF_CACHE_LOCK = threading.Lock()
_DF_CACHE_TTL_S = 15.0

def invalidar_cache_projeto(cod_projeto: str = None):
    with _DF_CACHE_LOCK:
        if cod_projeto:
            _DF_CACHE.pop(cod_projeto, None)
        else:
            _DF_CACHE.clear()

def carregar_df_projeto(cod_projeto: str) -> pd.DataFrame:
    now_ts = datetime.now().timestamp()
    with _DF_CACHE_LOCK:
        cached = _DF_CACHE.get(cod_projeto)
        if cached and (now_ts - cached[0]) < _DF_CACHE_TTL_S:
            return cached[1]
    conn = get_conn()
    df = pd.read_sql_query("SELECT * FROM atividades WHERE projeto = ?", conn, params=(cod_projeto,))
    conn.close()
    if not df.empty:
        df["data_dt"] = pd.to_datetime(df["data"], errors="coerce")
    with _DF_CACHE_LOCK:
        _DF_CACHE[cod_projeto] = (now_ts, df)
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

def _chave_ordem_natural(texto: str):
    """Chave de ordenação alfabética e numérica crescente (ignora acentos e caixa)."""
    s = unicodedata.normalize("NFKD", str(texto or ""))
    s = "".join(ch for ch in s if not unicodedata.combining(ch)).lower().strip()
    return [int(tok) if tok.isdigit() else tok for tok in re.split(r"(\d+)", s)]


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

    saida.sort(key=lambda x: (_chave_ordem_natural(x["origem"]), _chave_ordem_natural(x["badge"]), _chave_ordem_natural(x["desc"])))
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
        ("Projetos", "qtd_projetos", "projetos"),
        ("Fiscalização", "qtd_postes", "postes"),
        ("SMC", "qtd_ucs", "Unidades Consumidoras"),
        ("Ambiental", "qtd_km_amb", "quilômetros"),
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
    semanal_atual = montar_gestao_semanal(cod_projeto, qui_atual.strftime("%Y-%m-%d"), modo="CONSOLIDADO", df_all_pre=df_all)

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


def montar_gestao_semanal(cod_projeto: str, semana_qui_iso: str = None, modo: str = "CONSOLIDADO", df_all_pre: pd.DataFrame = None):
    cfg = PROJETOS_CONFIG[cod_projeto]
    df_all = df_all_pre if df_all_pre is not None else carregar_df_projeto(cod_projeto)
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

    qui_iso = qui_ini.strftime("%Y-%m-%d")
    qua_iso = qua_fim.strftime("%Y-%m-%d")
    df_sem_all = df_all[(df_all["data"] >= qui_iso) & (df_all["data"] <= qua_iso)]

    if modo == "PRODUCAO":
        df_sem_graf = df_sem_all[df_sem_all["origem_tipo"] == "PRODUCAO"]
        por_disc = False
    elif modo == "LEVANTAMENTO":
        df_sem_graf = df_sem_all[df_sem_all["origem_tipo"] == "LEVANTAMENTO"]
        por_disc = True
    else:
        df_sem_graf = df_sem_all
        por_disc = False

    bloco = _calcular_bloco_graficos(df_sem_graf if not df_sem_graf.empty else df_sem_all, cod_projeto, por_disciplina=por_disc)

    dias_lbl = ["Qui", "Sex", "Sáb", "Dom", "Seg", "Ter", "Qua"]
    datas_sem = [qui_ini + timedelta(days=i) for i in range(7)]
    datas_iso_sem = [d.strftime("%Y-%m-%d") for d in datas_sem]
    feriados_map = {d_iso: nome_feriado(d, cfg["uf"]) for d, d_iso in zip(datas_sem, datas_iso_sem)}

    base_atuantes = max(1, int(df_sem_all["colaborador"].nunique()))
    colabs_por_dia = df_sem_all.groupby("data")["colaborador"].nunique().to_dict() if not df_sem_all.empty else {}
    serie_diaria = []
    feriados_sem = []

    for i, (d, d_iso) in enumerate(zip(datas_sem, datas_iso_sem)):
        fer = feriados_map[d_iso]
        if fer:
            feriados_sem.append({"data": d.strftime("%d/%m"), "nome": fer})
        qtd_c = int(colabs_por_dia.get(d_iso, 0))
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
    todos_colabs = sorted(set(colabs_db + colabs_df), key=_chave_ordem_natural)

    # Agregação única vetorizada para toda a semana (elimina O(N_colabs * 7) filtros pandas)
    mapa_celulas = {}
    if not df_sem_all.empty:
        grp_sem = df_sem_all.groupby(
            ["colaborador", "data", "origem_tipo", "item_contrato", "disciplina"], as_index=False
        ).agg(
            qtd_projetos=("qtd_projetos", "sum"),
            qtd_postes=("qtd_postes", "sum"),
            qtd_ucs=("qtd_ucs", "sum"),
            qtd_km_amb=("qtd_km_amb", "sum"),
            qtd_km_fisc=("qtd_km_fisc", "sum"),
        )
        for row in grp_sem.itertuples(index=False):
            mapa_celulas.setdefault((row.colaborador, row.data), []).append(row)

    # Carrega nomes do RH UMA ÚNICA VEZ fora do loop (elimina N+1 queries SQLite)
    rh_nomes_proj = carregar_rh_nomes_projeto(cod_projeto)
    rh_norm_set = {normalizar_nome_rh(x) for x in rh_nomes_proj if x}

    matriz = []
    for nm in todos_colabs:
        celulas = []
        dias_atv = 0
        fez_prod = False
        fez_lev = False
        s_proj = 0
        s_post = 0
        s_ucs = 0
        s_km = 0.0

        for d, d_iso in zip(datas_sem, datas_iso_sem):
            fer = feriados_map[d_iso]
            if fer:
                celulas.append({"tipo": "FERIADO", "feriado": fer, "tarefas": []})
                continue
            rows_d = mapa_celulas.get((nm, d_iso))
            if not rows_d:
                celulas.append({"tipo": "SEM_ACAO" if d.weekday() < 5 else "FDS", "tarefas": []})
                continue

            dias_atv += 1
            tarefas = []
            for r in rows_d:
                orig_t = r.origem_tipo
                item_c = r.item_contrato
                disc_c = r.disciplina
                qp = int(r.qtd_projetos)
                qpo = int(round(float(r.qtd_postes)))
                quc = int(round(float(r.qtd_ucs)))
                qka = round(float(r.qtd_km_amb), 2)
                qkf = round(float(r.qtd_km_fisc), 2)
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

        # Caminho rápido O(1) para match exato + fallback para fuzzy apenas quando necessário
        nm_norm = normalizar_nome_rh(nm)
        if nm_norm in rh_norm_set:
            em_rh_flag = True
        else:
            em_rh_flag = bool(avaliar_match_rh(nm, rh_nomes_proj)["em_rh"])

        matriz.append({
            "colaborador": nm,
            "em_rh": em_rh_flag,
            "fora_rh": not em_rh_flag,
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
        "rh_nomes": rh_nomes_proj,
        "rh_blindagem": {"tolerancia": "acentos_espacos_prefixos_iniciais_tokens", "evita_homonimo_isolado": True},
        "matriz": matriz,
    }



def normalizar_telefone_br(telefone: str) -> str:
    digits = "".join(ch for ch in str(telefone or "") if ch.isdigit())
    if not digits:
        return ""
    if digits.startswith("55") and len(digits) in (12, 13):
        return digits
    if len(digits) in (10, 11):
        return "55" + digits
    return digits



PREFIXOS_RH_IGNORAR = {
    "frv", "ps", "eng", "eng.", "tec", "tec.", "téc", "téc.", "sr", "sr.", "sra", "sra.",
    "dr", "dr.", "dra", "dra.", "coord", "coord.", "sup", "sup.", "anal", "anal.", "aux", "aux.",
}
PARTICULAS_RH_IGNORAR = {"da", "das", "de", "do", "dos", "e", "del", "la", "las"}


def normalizar_nome_rh(nome: str) -> str:
    txt = unicodedata.normalize("NFKD", str(nome or ""))
    txt = "".join(ch for ch in txt if not unicodedata.combining(ch))
    txt = re.sub(r"\([^)]*\)", " ", txt)
    txt = re.sub(r"[^a-zA-Z0-9\s]", " ", txt)
    tokens = [t.lower() for t in txt.split() if t.strip()]
    while tokens and tokens[0] in PREFIXOS_RH_IGNORAR:
        tokens.pop(0)
    return " ".join(tokens)


def tokens_nome_rh(nome: str) -> list:
    norm = normalizar_nome_rh(nome)
    return [t for t in norm.split() if t and t not in PARTICULAS_RH_IGNORAR]


def avaliar_match_rh(nome_colab: str, rh_nomes: list) -> dict:
    norm_c = normalizar_nome_rh(nome_colab)
    toks_c = tokens_nome_rh(nome_colab)
    if not norm_c or not toks_c:
        return {"em_rh": False, "metodo": "sem_nome", "score": 0.0, "candidato": None}

    rh_entries = []
    for raw in (rh_nomes or []):
        n_rh = normalizar_nome_rh(raw)
        t_rh = tokens_nome_rh(raw)
        if n_rh and t_rh:
            rh_entries.append((raw, n_rh, t_rh))

    # 1. Match exato normalizado
    for raw, n_rh, _ in rh_entries:
        if norm_c == n_rh:
            return {"em_rh": True, "metodo": "exato_norm", "score": 1.0, "candidato": raw}

    # 2. Match por iniciais/sobrenome (ex.: "F. Silva" / "Fabio Silva")
    set_c = set(toks_c)
    for raw, n_rh, t_rh in rh_entries:
        set_rh = set(t_rh)
        if len(toks_c) >= 2 and len(t_rh) >= 2:
            if toks_c[-1] == t_rh[-1] and (
                toks_c[0] == t_rh[0]
                or (len(toks_c[0]) == 1 and t_rh[0].startswith(toks_c[0]))
                or (len(t_rh[0]) == 1 and toks_c[0].startswith(t_rh[0]))
            ):
                if len(set_c & set_rh) >= 2:
                    return {"em_rh": True, "metodo": "nome_sobrenome_inicial", "score": 0.92, "candidato": raw}

    # 3. Subconjunto forte de tokens (>= 2 tokens significativos e >= 70% de cobertura)
    melhor = None
    for raw, n_rh, t_rh in rh_entries:
        set_rh = set(t_rh)
        inter = set_c & set_rh
        if not inter:
            continue
        # Evita falso positivo em homônimos de sobrenome isolado (ex.: "Silva", "Souza", "Santos")
        if len(toks_c) == 1 or len(t_rh) == 1:
            token_unico = toks_c[0] if len(toks_c) == 1 else t_rh[0]
            if token_unico in PARTICULAS_RH_IGNORAR or len(token_unico) < 4:
                continue
            # Só aceita nome/sobrenome único se houver correspondência exata no conjunto de tokens únicos do RH
            contagem_tok = sum(1 for _, _, tr in rh_entries if token_unico in set(tr))
            if contagem_tok == 1 and token_unico in set_c and token_unico in set_rh:
                if not melhor or 0.78 > melhor[0]:
                    melhor = (0.78, "token_unico_exclusivo", raw)
            continue

        min_len = min(len(set_c), len(set_rh))
        cobertura = len(inter) / max(1, min_len)
        primeiro_ok = (toks_c[0] == t_rh[0]) or (toks_c[0][:1] == t_rh[0][:1] and toks_c[-1] == t_rh[-1])
        if len(inter) >= 2 and cobertura >= 0.70 and (primeiro_ok or len(inter) >= 3):
            score = round(cobertura, 3)
            if not melhor or score > melhor[0]:
                melhor = (score, "tokens_parciais", raw)

    if melhor:
        return {"em_rh": True, "metodo": melhor[1], "score": melhor[0], "candidato": melhor[2]}

    return {"em_rh": False, "metodo": "nao_encontrado", "score": 0.0, "candidato": None}


def carregar_rh_nomes_projeto(cod_projeto: str) -> list:
    cfg = PROJETOS_CONFIG.get(cod_projeto, {})
    nomes = [c[0] for c in cfg.get("colabs_seed", []) if c and c[0]]
    conn = get_conn()
    cur = conn.cursor()
    cur.execute(
        "SELECT name FROM sqlite_master WHERE type='table' AND name='rh_funcionarios'"
    )
    if cur.fetchone():
        cur.execute("SELECT nome FROM rh_funcionarios WHERE projeto = ?", (cod_projeto,))
        extra = [r[0] for r in cur.fetchall() if r and r[0]]
        if extra:
            nomes = extra
    conn.close()
    vistos = {}
    for nm in nomes:
        k = normalizar_nome_rh(nm)
        if k and k not in vistos:
            vistos[k] = str(nm).strip()
    return sorted(vistos.values(), key=lambda s: normalizar_nome_rh(s))

def montar_whatsapp_url(
    nome: str,
    telefone: str,
    projeto_nome: str = "",
    dias_prod: int = 0,
    dias_lev: int = 0,
) -> str:
    numero = normalizar_telefone_br(telefone)
    if not numero:
        return ""
    msg = (
        f"Olá {nome}, tudo bem? Aqui é da gestão Afaplan"
        f"{f' ({projeto_nome})' if projeto_nome else ''}. "
        f"Gostaria de alinhar sua produtividade recente "
        f"(Produção: {dias_prod} dia(s) | Levantamento: {dias_lev} dia(s))."
    )
    return f"https://wa.me/{numero}?text={quote(msg)}"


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
        "whatsapp_url": montar_whatsapp_url(
            ficha.get("nome", ""),
            ficha.get("telefone", ""),
            cfg.get("nome", ""),
            dias_prod,
            dias_lev,
        ),
        "rh_nomes": carregar_rh_nomes_projeto(cod_projeto),
        "rh_match": avaliar_match_rh(ficha.get("nome", ""), carregar_rh_nomes_projeto(cod_projeto)),
        "em_rh": bool(avaliar_match_rh(ficha.get("nome", ""), carregar_rh_nomes_projeto(cod_projeto))["em_rh"]),
        "no_quadro_rh": bool(avaliar_match_rh(ficha.get("nome", ""), carregar_rh_nomes_projeto(cod_projeto))["em_rh"]),
        "status_quadro_rh": (
            "Pertence ao quadro de funcionários"
            if bool(avaliar_match_rh(ficha.get("nome", ""), carregar_rh_nomes_projeto(cod_projeto))["em_rh"])
            else "Não pertence ao quadro de funcionários"
        ),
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
app.config["MAX_CONTENT_LENGTH"] = 256 * 1024 * 1024

@app.errorhandler(413)
def _err_413_json(e):
    return jsonify({"ok": False, "error": "Arquivo(s) excedem o limite máximo permitido (256 MB)."}), 413

@app.errorhandler(500)
def _err_500_json(e):
    if request.path.startswith("/api/"):
        return jsonify({"ok": False, "error": f"Erro interno no servidor: {e}"}), 500
    return Response(f"Erro interno no servidor: {e}", status=500, mimetype="text/plain; charset=utf-8")

HTML_FRONTEND = r"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Sistema de Gestão de KPI — Afaplan</title>
<style>
  :root {
    --navy: #0E2841;
    --blue: #1560BD;
    --blue-hover: #0F4C9A;
    --bg: #F1F5F9;
    --card: #FFFFFF;
    --border: #CBD5E1;
    --text: #0E2841;
    --muted: #475569;
    --green: #2E7D32;
    --orange: #C55A11;
    --purple: #5B3A70;
    --cyan: #0284C7;
  }
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body { font-family: "Segoe UI", system-ui, Arial, sans-serif; background: var(--bg); color: var(--text); line-height: 1.4; }

  #login-screen { min-height: 100vh; display: flex; align-items: center; justify-content: center; padding: 20px; }
  .login-card { background: var(--card); border: 1px solid var(--border); border-radius: 10px; box-shadow: 0 8px 24px rgba(14,40,65,0.10); width: 100%; max-width: 440px; overflow: hidden; }
  .login-head { background: var(--navy); color: #fff; padding: 22px 24px; text-align: center; }
  .login-head h2 { font-size: 1.15rem; font-weight: 800; margin-top: 8px; }
  .login-head p { font-size: 0.82rem; opacity: 0.85; margin-top: 4px; }
  .login-body { padding: 24px; }
  .form-group { margin-bottom: 13px; }
  .form-group label { display: block; font-size: 0.83rem; font-weight: 700; margin-bottom: 4px; color: var(--text); }
  .form-control { width: 100%; padding: 8px 11px; border: 1px solid #94A3B8; border-radius: 6px; font-size: 0.90rem; color: var(--text); background: #fff; font-family: inherit; }
  .form-control:focus { outline: none; border-color: var(--blue); box-shadow: 0 0 0 2px rgba(21,96,189,0.15); }
  .btn { display: inline-flex; align-items: center; justify-content: center; gap: 6px; padding: 8px 15px; border-radius: 6px; font-size: 0.86rem; font-weight: 700; cursor: pointer; border: 1px solid #94A3B8; background: #fff; color: var(--text); text-decoration: none; transition: all 0.15s; }
  .btn:hover { background: #E2E8F0; border-color: var(--blue); }
  .btn-primary { background: var(--blue); color: #fff; border-color: var(--blue); }
  .btn-primary:hover { background: var(--blue-hover); color: #fff; }
  .btn-navy { background: var(--navy); color: #fff; border-color: var(--navy); }
  .btn-navy:hover { background: #1E3A5F; color: #fff; }
  .btn-green { background: var(--green); color: #fff; border-color: var(--green); }
  .btn-green:hover { background: #1B5E20; color: #fff; border-color: #1B5E20; }
  .btn-danger { background: #FEE2E2; color: #991B1B; border-color: #FCA5A5; }
  .btn-danger:hover { background: #FECACA; }
  .btn-full { width: 100%; }
  .btn-sm { padding: 5px 10px; font-size: 0.78rem; }
  .alert-err { background: #FEE2E2; color: #991B1B; border: 1px solid #FCA5A5; padding: 8px 12px; border-radius: 6px; font-size: 0.84rem; margin-bottom: 12px; display: none; }

  #app-shell { display: none; max-width: 1320px; margin: 0 auto; padding: 14px 18px 40px 18px; }
  .top-banner { display: flex; align-items: center; justify-content: space-between; background: var(--card); border: 1px solid var(--border); border-radius: 8px 8px 0 0; padding: 12px 22px; flex-wrap: wrap; gap: 12px; }
  .brand-area { display: flex; align-items: center; gap: 18px; }
  .banner-title { font-size: 1.16rem; font-weight: 800; color: var(--navy); }
  .user-area { display: flex; align-items: center; gap: 12px; }
  .user-pill { display: flex; align-items: center; gap: 8px; background: #F8FAFC; border: 1px solid var(--border); padding: 5px 12px; border-radius: 20px; font-size: 0.82rem; }
  .user-avatar { width: 26px; height: 26px; border-radius: 50%; background: var(--navy); color: #fff; display: flex; align-items: center; justify-content: center; font-weight: 800; font-size: 0.74rem; }

  .main-tabs { display: flex; gap: 4px; background: #E2E8F0; padding: 8px 12px 0 12px; border-left: 1px solid var(--border); border-right: 1px solid var(--border); border-bottom: 3px solid var(--navy); flex-wrap: wrap; }
  .main-tab { padding: 10px 22px; border-radius: 8px 8px 0 0; font-size: 0.90rem; font-weight: 700; cursor: pointer; border: 1px solid #94A3B8; border-bottom: none; background: #F8FAFC; color: var(--navy); display: flex; align-items: center; gap: 7px; }
  .main-tab:hover { background: #E6F0FA; }
  .main-tab.active { background: var(--navy); color: #fff; border-color: var(--navy); }
  .tab-dot { width: 8px; height: 8px; border-radius: 50%; display: inline-block; }
  .dot-ok { background: #22C55E; }
  .dot-lock { background: #F59E0B; }

  .main-content { background: var(--card); border: 1px solid var(--border); border-top: none; border-radius: 0 0 8px 8px; padding: 20px 24px; box-shadow: 0 2px 8px rgba(14,40,65,0.06); }

  .submenu-bar { display: flex; gap: 8px; flex-wrap: wrap; padding-bottom: 14px; margin-bottom: 18px; border-bottom: 1px solid #E2E8F0; }
  .submenu-btn { padding: 8px 16px; border-radius: 6px; font-size: 0.83rem; font-weight: 700; cursor: pointer; border: 1px solid #CBD5E1; background: #F8FAFC; color: var(--navy); }
  .submenu-btn:hover { background: #E6F0FA; border-color: var(--blue); }
  .submenu-btn.active { background: var(--blue); color: #fff; border-color: var(--blue); }

  .radio-row { display: flex; align-items: center; gap: 16px; flex-wrap: wrap; margin-bottom: 14px; font-size: 0.86rem; font-weight: 600; }
  .radio-opt { display: inline-flex; align-items: center; gap: 6px; cursor: pointer; }
  .radio-opt input { accent-color: var(--blue); width: 15px; height: 15px; }

  .sec-title { font-size: 1.04rem; font-weight: 800; color: var(--navy); margin-bottom: 4px; }
  .sec-sub { font-size: 0.81rem; color: var(--muted); margin-bottom: 12px; }

  .kpi-grid { display: grid; grid-template-columns: repeat(4, 1fr); gap: 12px; margin-bottom: 14px; }
  .kpi-grid-6 { display: grid; grid-template-columns: repeat(6, 1fr); gap: 10px; margin-bottom: 16px; }
  .kpi-card { background: #fff; border: 1px solid var(--border); border-radius: 8px; padding: 12px 14px; box-shadow: 0 1px 3px rgba(14,40,65,0.05); }
  .kpi-card .k-lbl { font-size: 0.70rem; font-weight: 800; color: var(--muted); text-transform: uppercase; letter-spacing: 0.3px; }
  .kpi-card .k-val { font-size: 1.38rem; font-weight: 800; color: var(--navy); margin: 3px 0; line-height: 1.15; }
  .kpi-card .k-sub { font-size: 0.77rem; color: var(--muted); }

  .charts-2col { display: grid; grid-template-columns: 1.15fr 1fr; gap: 16px; margin-bottom: 18px; }
  .chart-card { background: #fff; border: 1px solid var(--border); border-radius: 8px; padding: 15px 17px; }
  .chart-title { font-size: 0.90rem; font-weight: 800; color: var(--navy); margin-bottom: 10px; }
  .dist-row { display: flex; align-items: center; justify-content: space-between; gap: 10px; margin-bottom: 9px; font-size: 0.80rem; }
  .dist-bar-bg { flex: 1; height: 11px; background: #E2E8F0; border-radius: 6px; overflow: hidden; }
  .dist-bar-fill { height: 100%; border-radius: 6px; }
  .badge-aprov { padding: 2px 8px; border-radius: 10px; font-size: 0.72rem; font-weight: 800; color: #fff; white-space: nowrap; }

  .table-wrap { width: 100%; overflow-x: auto; border: 1px solid var(--border); border-radius: 8px; margin-bottom: 16px; }
  table.afa-table { width: 100%; border-collapse: collapse; font-size: 0.82rem; background: #fff; }
  table.afa-table thead th { background: var(--navy); color: #fff; font-weight: 700; padding: 9px 7px; border: 1px solid #1E3A5F; text-align: center; white-space: nowrap; }
  table.afa-table thead th.left { text-align: left; padding-left: 12px; }
  table.afa-table tbody td { padding: 7px; border: 1px solid var(--border); text-align: center; vertical-align: middle; color: var(--navy); }
  table.afa-table tbody tr:nth-child(even) td { background: #F8FAFC; }
  table.afa-table tbody td.left { text-align: left; padding-left: 12px; }
  table.afa-table tbody td.colab-cell { background: #E6F0FA !important; text-align: left; font-weight: 400; color: #000000 !important; padding-left: 12px; min-width: 210px; }
  table.afa-table tbody td.sem-acao { background: #FDE8DC !important; color: #9C1C1C; font-weight: 700; }
  table.afa-table tbody td.feriado { background: #FEF3C7 !important; color: #92400E; font-weight: 800; font-size: 0.75rem; }
  table.afa-table tbody td.acao-ok { background: #DCFCE7 !important; color: #166534; font-weight: 800; min-width: 135px; }
  table.afa-table tbody td.acao-zero { background: #FEE2E2 !important; color: #991B1B; font-weight: 800; }

  .task-stack { display: flex; flex-direction: column; gap: 4px; align-items: center; }
  .task-item { display: flex; flex-direction: column; align-items: center; width: 100%; }
  .pill { display: inline-block; padding: 2px 8px; border-radius: 12px; font-size: 0.72rem; font-weight: 800; border: 1px solid #94A3B8; white-space: nowrap; margin-bottom: 1px; }
  .pill-Projetos { background: #DBEAFE; color: #0E2841; border-color: var(--blue); }
  .pill-Fiscalização { background: #FFEDD5; color: #9A3412; border-color: var(--orange); }
  .pill-Ambiental { background: #DCFCE7; color: #166534; border-color: var(--green); }
  .pill-SMC { background: #F3E8FF; color: #581C87; border-color: var(--purple); }
  .pill-lev { background: #E0F2FE; color: #075985; border-color: var(--cyan); }
  .task-met { font-size: 0.74rem; font-weight: 600; color: #1E293B; }

  .ficha-card { background: #F8FAFC; border: 1px solid var(--border); border-left: 5px solid var(--blue); border-radius: 8px; padding: 14px 18px; margin-bottom: 14px; }
  .ficha-info { display: flex; gap: 22px; flex-wrap: wrap; font-size: 0.87rem; margin-top: 6px; }
  .ind-bar { background: var(--navy); color: #fff; padding: 9px 15px; border-radius: 8px 8px 0 0; display: flex; justify-content: space-between; font-weight: 700; font-size: 0.92rem; }
  .two-col { display: grid; grid-template-columns: 1fr 1.25fr; gap: 18px; margin-top: 14px; }
  .conv-card { background: #F8FAFC; border: 1px solid var(--border); border-left: 4px solid var(--blue); border-radius: 6px; padding: 10px 14px; margin-bottom: 8px; }
  .conv-meta { font-size: 0.76rem; color: var(--blue); font-weight: 700; margin-bottom: 4px; display: flex; justify-content: space-between; align-items: center; gap: 8px; flex-wrap: wrap; }

  .upload-gate { background: #FFFBEB; border: 2px dashed #D97706; border-radius: 8px; padding: 16px 20px; margin-bottom: 14px; }
  .upload-grid { display: grid; grid-template-columns: repeat(2, 1fr); gap: 12px; margin-bottom: 14px; }
  .upload-box { background: #F8FAFC; border: 1px solid var(--border); border-radius: 8px; padding: 12px 14px; }
  .upload-box label { font-size: 0.82rem; font-weight: 800; color: var(--navy); display: block; margin-bottom: 6px; }
  .save-box { background: #EFF6FF; border: 2px solid var(--blue); border-radius: 8px; padding: 16px 20px; margin-top: 16px; }
  .dl-grid { display: flex; gap: 8px; flex-wrap: wrap; margin-top: 10px; }

  @media (max-width: 1000px) {
    .kpi-grid, .kpi-grid-6 { grid-template-columns: repeat(2, 1fr); }
    .charts-2col, .two-col, .upload-grid { grid-template-columns: 1fr; }
  }
</style>
</head>
<body>

<div id="login-screen">
  <div class="login-card">
    <div class="login-head">
      <svg width="150" height="38" viewBox="0 0 170 44" xmlns="http://www.w3.org/2000/svg">
        <path d="M8 36 C8 16, 22 8, 40 8 L40 36 Z" fill="none" stroke="#60A5FA" stroke-width="6"/>
        <text x="50" y="30" font-family="Segoe UI, Arial, sans-serif" font-size="26" font-weight="700" fill="#FFFFFF">afaplan</text>
      </svg>
      <h2>SISTEMA DE GESTÃO DE KPI</h2>
      <p>Python + SQLite • Projetos 2041 (PA) • 2042 (AP) • 2043 (GO)</p>
    </div>
    <div class="login-body">
      <div id="login-err" class="alert-err">Login ou senha inválidos.</div>
      <div class="form-group">
        <label>Login de Acesso</label>
        <input id="inp-user" type="text" class="form-control" value="caio.santos">
      </div>
      <div class="form-group">
        <label>Senha</label>
        <input id="inp-pass" type="password" class="form-control" value="204120422043">
      </div>
      <button class="btn btn-primary btn-full" onclick="fazerLogin()">Acessar Painel</button>
    </div>
  </div>
</div>

<div id="app-shell">
  <div class="top-banner">
    <div class="brand-area">
      <svg width="145" height="36" viewBox="0 0 170 44" xmlns="http://www.w3.org/2000/svg">
        <path d="M8 36 C8 16, 22 8, 40 8 L40 36 Z" fill="none" stroke="#1560BD" stroke-width="6"/>
        <text x="50" y="30" font-family="Segoe UI, Arial, sans-serif" font-size="26" font-weight="700" fill="#0E2841">afaplan</text>
      </svg>
      <div class="banner-title">SISTEMA DE GESTÃO DE KPI — AFAPLAN</div>
    </div>
    <div class="user-area">
      <div class="user-pill">
        <div class="user-avatar" id="u-avatar">CS</div>
        <div>
          <strong id="u-name">Caio Santos</strong>
          <div style="font-size:0.72rem; color:#64748B;" id="u-login">caio.santos</div>
        </div>
      </div>
      <button class="btn btn-sm" onclick="fazerLogout()">Sair</button>
    </div>
  </div>

  <div class="main-tabs" id="main-tabs-bar"></div>
  <div class="main-content" id="main-content">Carregando...</div>
</div>

<script>
const CORES_DISC = { "Projetos": "#1560BD", "Fiscalização": "#C55A11", "Ambiental": "#2E7D32", "SMC": "#5B3A70" };

let state = {
  user: null,
  activeTab: "HOME",
  homeProj: "2041",
  homeModo: "CONSOLIDADO",
  submenu: { "2041": "SEMANAL", "2042": "SEMANAL", "2043": "SEMANAL" },
  semModo: { "2041": "CONSOLIDADO", "2042": "CONSOLIDADO", "2043": "CONSOLIDADO" },
  semSel: { "2041": "", "2042": "", "2043": "" },
  indColab: { "2041": "", "2042": "", "2043": "" },
  indFiltro: { "2041": "7d", "2042": "7d", "2043": "7d" },
  indSem: { "2041": "", "2042": "", "2043": "" },
  indDia: { "2041": "", "2042": "", "2043": "" },
  editConvId: null,
  statusProjetos: { "2041": false, "2042": false, "2043": false },
  extracaoInfo: { "2041": null, "2042": null, "2043": null }
};


const _PREFIXOS_RH = new Set(["frv","ps","eng","tec","téc","sr","sra","dr","dra","coord","sup","anal","aux"]);
const _PARTICULAS_RH = new Set(["da","das","de","do","dos","e","del","la","las"]);
function _normNomeRH(n) {
  let s = String(n || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/\([^)]*\)/g, " ").replace(/[^a-zA-Z0-9\s]/g, " ");
  let toks = s.trim().toLowerCase().split(/\s+/).filter(Boolean);
  while (toks.length && _PREFIXOS_RH.has(toks[0])) toks.shift();
  return toks.join(" ");
}
function _tokensRH(n) {
  return _normNomeRH(n).split(" ").filter(t => t && !_PARTICULAS_RH.has(t));
}
function _matchNomeRHLista(nome, rhLista) {
  const normC = _normNomeRH(nome);
  const toksC = _tokensRH(nome);
  if (!normC || !toksC.length || !Array.isArray(rhLista) || !rhLista.length) return false;
  const entries = rhLista.map(raw => ({ raw, norm: _normNomeRH(raw), toks: _tokensRH(raw) })).filter(e => e.norm && e.toks.length);
  if (entries.some(e => e.norm === normC)) return true;
  const setC = new Set(toksC);
  for (const e of entries) {
    const setR = new Set(e.toks);
    if (toksC.length >= 2 && e.toks.length >= 2 && toksC[toksC.length - 1] === e.toks[e.toks.length - 1]) {
      if (toksC[0] === e.toks[0] || (toksC[0].length === 1 && e.toks[0].startsWith(toksC[0])) || (e.toks[0].length === 1 && toksC[0].startsWith(e.toks[0]))) {
        let inter = 0;
        setC.forEach(t => { if (setR.has(t)) inter++; });
        if (inter >= 2) return true;
      }
    }
    if (toksC.length === 1 || e.toks.length === 1) {
      const unico = toksC.length === 1 ? toksC[0] : e.toks[0];
      if (!_PARTICULAS_RH.has(unico) && unico.length >= 4) {
        const cnt = entries.filter(x => x.toks.includes(unico)).length;
        if (cnt === 1 && setC.has(unico) && setR.has(unico)) return true;
      }
      continue;
    }
    let inter = 0;
    setC.forEach(t => { if (setR.has(t)) inter++; });
    const cob = inter / Math.max(1, Math.min(setC.size, setR.size));
    const primeiroOk = (toksC[0] === e.toks[0]) || (toksC[0].slice(0,1) === e.toks[0].slice(0,1) && toksC[toksC.length-1] === e.toks[e.toks.length-1]);
    if (inter >= 2 && cob >= 0.70 && (primeiroOk || inter >= 3)) return true;
  }
  return false;
}
function _isForaRH(fOrObj, dataObj) {
  if (fOrObj && typeof fOrObj === "object") {
    if (fOrObj.em_rh === true) return false;
    if (fOrObj.fora_rh === true || fOrObj.nao_no_rh === true) return true;
  }
  const nome = (fOrObj && typeof fOrObj === "object") ? (fOrObj.nome || fOrObj.colaborador) : fOrObj;
  const rhLista = (dataObj && Array.isArray(dataObj.rh_nomes)) ? dataObj.rh_nomes : null;
  if (rhLista && rhLista.length > 0) return !_matchNomeRHLista(nome, rhLista);
  if (fOrObj && typeof fOrObj === "object" && fOrObj.em_rh === false) return true;
  return false;
}
function formatColaboradorRH(nome, isForaRH, incluirTagInline = true) {
  const safe = String(nome || "");
  return '<span style="color:#000000; font-weight:400;">' + safe + '</span>';
}
function buildWhatsappHref(nome, telefone, projetoNome = "", diasProd = 0, diasLev = 0) { const digits = String(telefone || "").replace(/\D/g, ""); if (!digits) return ""; const numero = (digits.startsWith("55") && (digits.length === 12 || digits.length === 13)) ? digits : (digits.length === 10 || digits.length === 11 ? "55" + digits : digits); const msg = "Olá " + nome + ", tudo bem? Aqui é da gestão Afaplan" + (projetoNome ? " (" + projetoNome + ")" : "") + ". Gostaria de alinhar sua produtividade recente (Produção: " + diasProd + " dia(s) | Levantamento: " + diasLev + " dia(s))."; return "https://wa.me/" + numero + "?text=" + encodeURIComponent(msg); }
function fmtInt(n) { return Math.round(n || 0).toLocaleString("pt-BR"); }
function fmtDec(n, c=1) { return Number(n || 0).toLocaleString("pt-BR", { minimumFractionDigits: c, maximumFractionDigits: c }); }

async function api(url, opts={}) {
  const r = await fetch(url, opts);
  return await r.json();
}

async function fazerLogin() {
  const username = document.getElementById("inp-user").value;
  const senha = document.getElementById("inp-pass").value;
  const res = await api("/api/login", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ username, senha }) });
  if (res.ok) {
    state.user = res.user;
    document.getElementById("u-name").textContent = res.user.nome_completo;
    document.getElementById("u-login").textContent = res.user.username;
    document.getElementById("u-avatar").textContent = res.user.iniciais;
    document.getElementById("login-screen").style.display = "none";
    document.getElementById("app-shell").style.display = "block";
    await atualizarStatus();
    renderAll();
  } else {
    document.getElementById("login-err").style.display = "block";
  }
}

function fazerLogout() {
  state.user = null;
  document.getElementById("app-shell").style.display = "none";
  document.getElementById("login-screen").style.display = "flex";
}

async function atualizarStatus() {
  const st = await api("/api/status");
  state.statusProjetos = st.loaded;
}

function renderTabs() {
  const tabs = [
    { id: "HOME", lbl: "🏠 Tela Inicial", dot: null },
    { id: "2041", lbl: "📁 2041 - PARÁ", dot: state.statusProjetos["2041"] ? "dot-ok" : "dot-lock" },
    { id: "2042", lbl: "📁 2042 - AMAPÁ", dot: state.statusProjetos["2042"] ? "dot-ok" : "dot-lock" },
    { id: "2043", lbl: "📁 2043 - GOIÁS", dot: state.statusProjetos["2043"] ? "dot-ok" : "dot-lock" }
  ];
  document.getElementById("main-tabs-bar").innerHTML = tabs.map(t => `
    <button class="main-tab ${state.activeTab === t.id ? "active" : ""}" onclick="state.activeTab='${t.id}'; renderAll();">
      ${t.lbl} ${t.dot ? `<span class="tab-dot ${t.dot}"></span>` : ""}
    </button>
  `).join("");
}

async function renderAll() {
  renderTabs();
  const mc = document.getElementById("main-content");
  mc.innerHTML = `<div style="padding:20px; color:#475569;">Carregando dados do banco SQLite...</div>`;

  if (state.activeTab === "HOME") {
    await renderTelaInicial(mc);
  } else {
    await renderTelaProjeto(mc, state.activeTab);
  }
}

function buildDonutSVG(dist) {
  if (!dist || !dist.length) return `<div style="color:#64748B;">Sem dados</div>`;
  let offset = 25;
  const segs = dist.map(d => {
    const cor = CORES_DISC[d.disciplina] || "#64748B";
    const s = `<circle cx="21" cy="21" r="15.915" fill="transparent" stroke="${cor}" stroke-width="6.5" stroke-dasharray="${d.pct} ${100 - d.pct}" stroke-dashoffset="${offset}"></circle>`;
    offset -= d.pct;
    return s;
  }).join("");
  return `<svg width="165" height="165" viewBox="0 0 42 42">${segs}<text x="21" y="22.5" text-anchor="middle" font-size="4.4" font-weight="800" fill="#0E2841">100%</text></svg>`;
}

function buildDistribuicaoCard(dist) {
  const rows = (dist || []).map(d => {
    const cor = CORES_DISC[d.disciplina] || "#64748B";
    const bgAprov = d.aprov >= 100 ? "#2E7D32" : "#64748B";
    return `
      <div style="margin-bottom:10px;">
        <div style="display:flex; justify-content:space-between; font-size:0.80rem; font-weight:700; margin-bottom:3px;">
          <span>${d.nome}</span>
          <span>${fmtInt(d.proj)} proj. ${d.postes > 0 ? "• " + fmtInt(d.postes) + " post." : ""} ${d.km > 0 ? "• " + fmtDec(d.km, 2) + " km" : ""}</span>
        </div>
        <div class="dist-row">
          <div class="dist-bar-bg"><div class="dist-bar-fill" style="width:${Math.min(100, d.pct)}%; background:${cor};"></div></div>
          <span style="min-width:42px; font-weight:800;">${fmtDec(d.pct, 1)}%</span>
          <span class="badge-aprov" style="background:${bgAprov};">Aprov.: ${d.aprov}%</span>
        </div>
      </div>`;
  }).join("");
  return `
    <div class="chart-card">
      <div class="chart-title">Distribuição e Aproveitamento (% do Volume)</div>
      <div style="display:flex; gap:18px; align-items:center; flex-wrap:wrap;">
        <div style="flex-shrink:0;">${buildDonutSVG(dist)}</div>
        <div style="flex:1; min-width:240px;">${rows}</div>
      </div>
    </div>`;
}

function buildMetasBarSVG(frentes) {
  if (!frentes || !frentes.length) return "";
  const w = 520, h = 250, step = Math.floor(430 / frentes.length);
  const bars = frentes.map((f, i) => {
    const x0 = 66 + i * step;
    const cor = CORES_DISC[f.disciplina] || "#1560BD";
    const hReal = Math.min(148, (f.aprov / 100.0) * 96);
    const yReal = 186 - hReal;
    return `
      <rect x="${x0}" y="90" width="30" height="96" rx="4" fill="#475569"/>
      <text x="${x0+15}" y="82" text-anchor="middle" font-size="11.5" font-weight="700" fill="#475569">${fmtDec(f.meta, 1)}</text>
      <rect x="${x0+36}" y="${yReal}" width="30" height="${hReal}" rx="4" fill="${cor}"/>
      <text x="${x0+51}" y="${yReal-7}" text-anchor="middle" font-size="11.5" font-weight="800" fill="${cor}">${fmtDec(f.real, 1)}</text>
      <text x="${x0+33}" y="208" text-anchor="middle" font-size="13" font-weight="800" fill="#0E2841">${f.disciplina}</text>
      <text x="${x0+33}" y="225" text-anchor="middle" font-size="11" font-weight="700" fill="#475569">(${fmtDec(f.aprov, 0)}%)</text>`;
  }).join("");
  const legendaItens = [
    ["#475569", "Meta Diária do Contrato"],
    ...frentes.map(f => [CORES_DISC[f.disciplina] || "#1560BD", `${f.disciplina} (Realizado)`])
  ].map(([cor, lbl]) => `
    <span style="display:inline-flex; align-items:center; gap:6px; font-size:0.82rem; font-weight:700; color:#0E2841;">
      <span style="width:12px; height:12px; border-radius:3px; background:${cor}; display:inline-block;"></span>${lbl}
    </span>
  `).join("");
  return `
    <div style="display:flex; flex-wrap:wrap; gap:12px 16px; margin-bottom:10px; padding:6px 10px; background:#F8FAFC; border:1px solid #E2E8F0; border-radius:6px;">
      ${legendaItens}
    </div>
    <svg width="100%" height="260" viewBox="0 0 ${w} ${h}">
      <line x1="48" y1="38" x2="504" y2="38" stroke="#E2E8F0"/>
      <line x1="48" y1="90" x2="504" y2="90" stroke="#CBD5E1" stroke-dasharray="4 3"/>
      <line x1="48" y1="138" x2="504" y2="138" stroke="#E2E8F0"/>
      <line x1="48" y1="186" x2="504" y2="186" stroke="#94A3B8" stroke-width="1.5"/>
      <text x="40" y="94" text-anchor="end" font-size="11.5" font-weight="700" fill="#475569">100%</text>
      <text x="40" y="190" text-anchor="end" font-size="11.5" font-weight="700" fill="#475569">0%</text>
      ${bars}
    </svg>`;
}

function buildLineDiariaSVG(serie, feriados) {
  if (!serie || !serie.length) return "";
  const pts = serie.map((s, i) => {
    const x = 44 + i * 58;
    const y = 138 - (s.pct / 100.0) * 105;
    return { ...s, x, y };
  });
  const poly = pts.map(p => `${p.x},${p.y}`).join(" ");
  const dots = pts.map(p => `
    <circle cx="${p.x}" cy="${p.y}" r="4.5" fill="${p.feriado ? "#DC2626" : "#0E2841"}"/>
    <text x="${p.x}" y="${p.y - 8}" text-anchor="middle" font-size="9.5" font-weight="700" fill="#0E2841">${p.pct}%</text>
    <text x="${p.x}" y="154" text-anchor="middle" font-size="9.5" font-weight="700" fill="${p.feriado ? "#DC2626" : "#0E2841"}">${p.dia}</text>
    <text x="${p.x}" y="166" text-anchor="middle" font-size="8.5" fill="${p.feriado ? "#DC2626" : "#475569"}">(${p.data_curta})${p.feriado ? " FER" : ""}</text>
  `).join("");
  const ferNota = feriados && feriados.length
    ? `<div style="font-size:0.77rem; color:#B91C1C; font-weight:700; margin-top:4px;">🔴 Feriado(s) na semana: ${feriados.map(f => f.data + " - " + f.nome).join(" | ")}</div>`
    : `<div style="font-size:0.77rem; color:#475569; margin-top:4px;">Semana regular (Quinta a Quarta).</div>`;
  return `
    <svg width="100%" height="175" viewBox="0 0 430 175">
      <line x1="30" y1="33" x2="415" y2="33" stroke="#E2E8F0"/>
      <line x1="30" y1="85" x2="415" y2="85" stroke="#E2E8F0"/>
      <line x1="30" y1="138" x2="415" y2="138" stroke="#94A3B8"/>
      <polyline fill="none" stroke="#1560BD" stroke-width="2.5" points="${poly}"/>
      ${dots}
    </svg>${ferNota}`;
}

function buildTabelaPicos(picos, mostrarOrigem=false) {
  if (!picos || !picos.length) return `<div style="color:#64748B; padding:10px;">Sem registros históricos.</div>`;
  const rows = picos.map(p => `
    <tr>
      ${mostrarOrigem ? `<td style="font-weight:700; color:${p.origem === 'Levantamento' ? '#0284C7' : '#1560BD'};">${p.origem}</td>` : ""}
      <td class="left"><span class="pill ${p.origem === 'Levantamento' ? 'pill-lev' : 'pill-' + p.disciplina}">${p.badge}</span> <strong>${p.desc}</strong></td>
      <td><strong>${p.dias_reg}</strong></td>
      <td>${p.proj_txt}</td>
      <td>${p.sec_txt}</td>
      <td>${p.data_pico}</td>
      <td><strong>${p.total_txt}</strong></td>
    </tr>`).join("");
  return `
    <div class="table-wrap"><table class="afa-table">
      <thead><tr>
        ${mostrarOrigem ? "<th>Origem</th>" : ""}
        <th class="left">Item / Disciplina</th><th>Dias Reg.</th><th>Projetos / Dia (Mín | Méd | Máx)</th><th>Métrica Secundária / Dia</th><th>Data Pico Máx.</th><th>Total do histórico acumulado</th>
      </tr></thead>
      <tbody>${rows}</tbody>
    </table></div>`;
}

function buildMatrizSemanal(semData) {
  const thDias = semData.serie_diaria.map(d => `<th>${d.dia} (${d.data_curta})${d.feriado ? "<br>[FER]" : ""}</th>`).join("");
  const trs = semData.matriz.map(m => {
    const tds = m.celulas.map(c => {
      if (c.tipo === "FERIADO") return `<td class="feriado" title="${c.feriado}">FERIADO</td>`;
      if (c.tipo === "SEM_ACAO") return `<td class="sem-acao">Sem Ação</td>`;
      if (c.tipo === "FDS") return `<td>-</td>`;
      const itens = c.tarefas.map(t => `
        <div class="task-item">
          <span class="pill ${t.eh_lev ? 'pill-lev' : 'pill-' + t.disciplina}">${t.badge}</span>
          <span class="task-met">${t.metrica}</span>
        </div>`).join("");
      return `<td><div class="task-stack">${itens}</div></td>`;
    }).join("");
    const colAcao = m.dias_ativos > 0
      ? `<td class="acao-ok"><div>${m.dias_ativos} dia(s)</div><div style="font-size:0.72rem; color:#0E2841;">${m.origens}</div><div style="font-size:0.74rem; color:#166534;">${m.resumo_metrica}</div></td>`
      : `<td class="acao-zero">Sem Ação</td>`;
    return `<tr><td class="colab-cell">${formatColaboradorRH(m.colaborador, _isForaRH(m, semData), true)}</td>${tds}${colAcao}</tr>`;
  }).join("");
  return `
    <div class="table-wrap"><table class="afa-table">
      <thead><tr><th class="left">Colaborador (${semData.projeto.uf})</th>${thDias}<th>Ação &amp; Soma Semana<br>(Proj. + Lev.)</th></tr></thead>
      <tbody>${trs}</tbody>
    </table></div>`;
}

async function renderTelaInicial(mc) {
  const cod = state.homeProj;
  const radios = ["2041", "2042", "2043"].map(k => `
    <label class="radio-opt"><input type="radio" name="hp" ${k === cod ? "checked" : ""} onchange="state.homeProj='${k}'; renderAll();"> ${k === "2041" ? "2041 - PARÁ" : k === "2042" ? "2042 - AMAPÁ" : "2043 - GOIÁS"}</label>
  `).join("");

  const data = await api(`/api/projeto/${cod}/panorama?modo=${state.homeModo}`);
  if (!data.loaded) {
    mc.innerHTML = `
      <div class="radio-row"><span>Selecione o Projeto:</span> ${radios}</div>
      <div class="upload-gate">
        <h4>📂 Sem dados registrados no banco SQLite para ${data.projeto.nome}</h4>
        <p>Acesse a aba <strong>📁 ${data.projeto.nome}</strong> para enviar os arquivos raiz/base e gravar os dados no banco interno.</p>
        <button class="btn btn-primary btn-sm" style="margin-top:10px;" onclick="state.activeTab='${cod}'; renderAll();">Ir para ${data.projeto.nome}</button>
      </div>`;
    return;
  }
  mc.innerHTML = `<div class="radio-row"><span>Selecione o Projeto:</span> ${radios}</div>` + buildPanoramaHTML(data, true);
}

function buildPanoramaHTML(data, isHome) {
  const k = data.bloco.kpis;
  const e = data.estatisticas_calendario;
  const p = data.projeto;
  const modos = [
    ["CONSOLIDADO", "Consolidado (Proj. + Lev.)"],
    ["PRODUCAO", "Produção (Por Item)"],
    ["LEVANTAMENTO", "Levantamento (Por Disciplina)"]
  ].map(([val, lbl]) => `
    <label class="radio-opt"><input type="radio" name="pm_${isHome}" ${state.homeModo === val ? "checked" : ""} onchange="state.homeModo='${val}'; renderAll();"> ${lbl}</label>
  `).join("");

  return `
    <div class="sec-title">Panorama Geral Completo do Projeto — ${p.nome}</div>
    <div class="sec-sub">Período Histórico Integral: <strong>${data.periodo}</strong> &nbsp;|&nbsp; ${modos}</div>

    <div class="kpi-grid">
      <div class="kpi-card"><div class="k-lbl">Total de Atividades / Registros</div><div class="k-val">${fmtInt(k.tot_entregas)} Entregas</div><div class="k-sub">${fmtInt(k.tot_registros)} registros • ${k.atuantes} atuantes (${fmtDec(k.pct_atuantes,1)}%)</div></div>
      <div class="kpi-card"><div class="k-lbl">Aproveitamento Geral Histórico</div><div class="k-val">${fmtDec(k.aprov_geral,1)}%</div><div class="k-sub">Média Geral vs Meta Diária</div></div>
      <div class="kpi-card"><div class="k-lbl">Item / Disciplina Líder</div><div class="k-val" style="font-size:1.12rem;">${k.lider_nome}</div><div class="k-sub">${fmtDec(k.lider_pct,1)}% do volume acumulado</div></div>
      <div class="kpi-card"><div class="k-lbl">Volume Total Acumulado</div><div class="k-val" style="font-size:1.16rem; line-height:1.25;"><div>${fmtInt(k.tot_entregas)} Projetos</div><div>${fmtInt(k.tot_postes)} Postes</div></div><div class="k-sub">UCs: ${fmtInt(k.tot_ucs)} • KM: ${fmtDec(k.tot_km,2)}</div></div>
    </div>

    <div class="kpi-grid-6">
      <div class="kpi-card"><div class="k-lbl">Dias Trabalhados</div><div class="k-val" style="font-size:1.2rem;">${e.dias_trabalhados}</div><div class="k-sub">de ${e.dias_corridos} corridos</div></div>
      <div class="kpi-card"><div class="k-lbl">Feriados e FDS</div><div class="k-val" style="font-size:1.2rem;">${e.fds_e_feriados}</div><div class="k-sub">no período</div></div>
      <div class="kpi-card"><div class="k-lbl">Dias Sem Atividade</div><div class="k-val" style="font-size:1.2rem; color:#B91C1C;">${e.dias_sem_atividade}</div><div class="k-sub">dias úteis parados</div></div>
      <div class="kpi-card"><div class="k-lbl">Maior Fluxo Diário</div><div class="k-val" style="font-size:1.2rem; color:#2E7D32;">${fmtInt(e.maior_fluxo.qtd)}</div><div class="k-sub">em ${e.maior_fluxo.data}</div></div>
      <div class="kpi-card"><div class="k-lbl">Menor Fluxo Diário</div><div class="k-val" style="font-size:1.2rem; color:#C55A11;">${fmtInt(e.menor_fluxo.qtd)}</div><div class="k-sub">em ${e.menor_fluxo.data}</div></div>
      <div class="kpi-card"><div class="k-lbl">Média Diária Geral</div><div class="k-val" style="font-size:1.2rem;">${fmtDec(e.media_dia_geral,1)}</div><div class="k-sub">entregas / dia ativo</div></div>
    </div>

    <div class="charts-2col">
      ${buildDistribuicaoCard(data.bloco.distribuicao)}
      <div class="chart-card">
        <div class="chart-title">Aproveitamento Geral vs Meta Diária do Contrato</div>
        ${buildMetasBarSVG(data.bloco.metas_vs_real)}
      </div>
    </div>

    <div class="sec-title">📊 Controle de Desenvolvimento Histórico (Picos Diários e Médias por Item — Projeto Inteiro)</div>
    ${buildTabelaPicos(data.picos, false)}

    ${data.semana_atual && data.semana_atual.loaded ? `
      <div class="sec-title">📋 Quadro de Atividades da Semana Atual — Quinta a Quarta (${data.semana_atual.semana_selecionada.label})</div>
      ${buildMatrizSemanal(data.semana_atual)}
    ` : ""}
  `;
}

async function renderTelaProjeto(mc, cod) {
  if (!state.statusProjetos[cod]) {
    mc.innerHTML = buildUploadHTML(cod, true);
    return;
  }

  const sub = state.submenu[cod] || "SEMANAL";
  const subBar = `
    <div class="submenu-bar">
      <button class="submenu-btn ${sub === "SEMANAL" ? "active" : ""}" onclick="state.submenu['${cod}']='SEMANAL'; renderAll();">📋 GESTÃO SEMANAL (PROJ. + LEV.)</button>
      <button class="submenu-btn ${sub === "INDIVIDUAL" ? "active" : ""}" onclick="state.submenu['${cod}']='INDIVIDUAL'; renderAll();">👤 APROVEITAMENTO INDIVIDUAL</button>
      <button class="submenu-btn ${sub === "ACOES_GRUPO" ? "active" : ""}" onclick="state.submenu['${cod}']='ACOES_GRUPO'; renderAll();">📌 AÇÕES DO GRUPO</button>
      <button class="submenu-btn ${sub === "PANORAMA" ? "active" : ""}" onclick="state.submenu['${cod}']='PANORAMA'; renderAll();">📊 PANORAMA GERAL DO PROJETO</button>
      <button class="submenu-btn ${sub === "UPLOAD" ? "active" : ""}" onclick="state.submenu['${cod}']='UPLOAD'; renderAll();">⚙️ UPLOAD, EXTRAÇÃO E BANCO DE DADOS</button>
    </div>`;

  if (sub === "UPLOAD") {
    mc.innerHTML = subBar + buildUploadHTML(cod, false);
    return;
  }
  if (sub === "PANORAMA") {
    const data = await api(`/api/projeto/${cod}/panorama?modo=${state.homeModo}`);
    mc.innerHTML = subBar + buildPanoramaHTML(data, false);
    return;
  }
  if (sub === "SEMANAL") {
    const q = state.semSel[cod] ? `&semana=${state.semSel[cod]}` : "";
    const data = await api(`/api/projeto/${cod}/semanal?modo=${state.semModo[cod]}${q}`);
    const k = data.bloco.kpis;
    const optsSem = data.semanas_disponiveis.map(s => `<option value="${s.qui}" ${s.qui === data.semana_selecionada.qui ? "selected" : ""}>${s.label}</option>`).join("");
    const radiosM = [["CONSOLIDADO","Consolidado"],["PRODUCAO","Produção (Itens)"],["LEVANTAMENTO","Levantamento (Disciplinas)"]].map(([v,l]) => `
      <label class="radio-opt"><input type="radio" name="sm_${cod}" ${state.semModo[cod] === v ? "checked" : ""} onchange="state.semModo['${cod}']='${v}'; renderAll();"> ${l}</label>
    `).join("");

    mc.innerHTML = subBar + `
      <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:12px; margin-bottom:14px;">
        <div>
          <div class="sec-title">Gestão Semanal (Projetos + Levantamento) — ${data.projeto.nome}</div>
          <div class="radio-row" style="margin:4px 0 0 0;">${radiosM}</div>
        </div>
        <div style="min-width:240px;">
          <label style="font-size:0.78rem; font-weight:700; display:block; margin-bottom:3px;">Semana (Quinta a Quarta):</label>
          <select class="form-control" onchange="state.semSel['${cod}']=this.value; renderAll();">${optsSem}</select>
        </div>
      </div>

      <div class="kpi-grid">
        <div class="kpi-card"><div class="k-lbl">Total de Atividades da Semana</div><div class="k-val">${fmtInt(k.tot_entregas)} Entregas
