# ==========================================
# C XML BR Engine
# COMPLETO + REV + HISTÓRICO + BANCO + REGISTROS
# ==========================================

import streamlit as st
import pdfplumber
import fitz
import re
import pandas as pd
from pathlib import Path
import zipfile
import tempfile
from ftfy import fix_text
import sqlite3
from datetime import datetime
from io import BytesIO
from zoneinfo import ZoneInfo
from openpyxl import load_workbook

# ==========================================
# ETIQUETA CANVAS BRIDGE COMPONENT
# Canal bidirecional canvas→Streamlit via declare_component (protocolo oficial).
# O componente escuta postMessages do canvas e chama setComponentValue,
# que devolve o valor diretamente ao Python sem manipulação de DOM.
# ==========================================
import os as _os_bridge
import streamlit.components.v1 as _stc_v1_bridge

_ETIQ_BRIDGE_DIR = "/tmp/st_etiq_bridge_v2"
_os_bridge.makedirs(_ETIQ_BRIDGE_DIR, exist_ok=True)
_etiq_bridge_html = (
    "<!DOCTYPE html><html>"
    "<head><meta charset='utf-8'>"
    "<style>html,body{margin:0;padding:0;height:0;overflow:hidden}</style>"
    "</head><body><script>"
    "(function(){"
    "var _init=false,_idx=null;"
    "function _s(t,d){var m=Object.assign({isStreamlitMessage:true,type:t},d||{});window.parent.postMessage(m,'*');}"
    "function _ready(){_s('streamlit:componentReady',{apiVersion:1});}"
    "function _val(v){_s('streamlit:setComponentValue',{value:v,dataType:'json'});}"
    "function _h(h){_s('streamlit:setFrameHeight',{height:h});}"
    "window.addEventListener('message',function(e){"
    "if(!e.data||!e.data.isStreamlitMessage)return;"
    "if(e.data.type==='streamlit:render'){"
    "_idx=(e.data.args||{}).idx;"
    "if(!_init){_init=true;"
    "try{window.parent.addEventListener('message',function(ev){"
    "if(!ev.data||ev.data.type!=='etiq_pos')return;"
    "if(ev.data.idx!==_idx)return;"
    "try{_val(JSON.parse(ev.data.json||'{}'));}catch(pe){}"
    "});}"
    "catch(err){console.error('[etiq_bridge]',err);}"
    "}"
    "_h(0);"
    "}"
    "});"
    "_h(0);_ready();"
    "})();"
    "</script></body></html>"
)
_etiq_bridge_path = _ETIQ_BRIDGE_DIR + "/index.html"
try:
    _cur_bridge = open(_etiq_bridge_path).read() if _os_bridge.path.exists(_etiq_bridge_path) else ""
except Exception:
    _cur_bridge = ""
if _cur_bridge != _etiq_bridge_html:
    with open(_etiq_bridge_path, "w") as _f:
        _f.write(_etiq_bridge_html)
_etiq_bridge_comp = _stc_v1_bridge.declare_component("etiq_bridge_v2", path=_ETIQ_BRIDGE_DIR)

# ==========================================
# CONFIG
# ==========================================

st.set_page_config(
    page_title="C XML BR Engine",
    page_icon="🏷️",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown("""<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');

/* ===== RESET GERAL ===== */
html, body, [class*="css"] { font-family: 'Inter', sans-serif !important; }

/* ===== Esconde o botão "Deploy" do Streamlit (apresentação limpa) ===== */
[data-testid="stAppDeployButton"], [data-testid="stDeployButton"], .stDeployButton { display: none !important; }

/* ===== Cards da tela Início ===== */
.home-card-t { font-size: 16px; font-weight: 700; color: #0F172A; margin-bottom: 4px; }
.home-card-d { font-size: 12.5px; color: #64748B; line-height: 1.5; margin-bottom: 8px; }
ul.home-card-ul { margin: 0 0 6px 0; padding-left: 18px; }
ul.home-card-ul li { font-size: 12.5px; color: #475569; line-height: 1.55; margin-bottom: 2px; }

/* ===== Upload na barra lateral escura: botão e texto legíveis ===== */
[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] {
    background: rgba(255,255,255,0.06) !important;
    border: 1px dashed rgba(255,255,255,0.28) !important;
}
[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button,
[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button * {
    background: #FFFFFF !important;
    color: #1E293B !important;
}

/* ===== SIDEBAR ESCURA ===== */
[data-testid="stSidebar"] {
    background: #16213E !important;
    border-right: 1px solid rgba(255,255,255,0.05) !important;
    padding-top: 0 !important;
}
[data-testid="stSidebar"] > div:first-child {
    padding-top: 1rem !important;
}
[data-testid="stSidebar"] * { color: rgba(255,255,255,0.75) !important; }
[data-testid="stSidebar"] h1,
[data-testid="stSidebar"] h2,
[data-testid="stSidebar"] h3 {
    color: rgba(255,255,255,0.35) !important;
    font-size: 10px !important;
    font-weight: 700 !important;
    letter-spacing: 0.1em !important;
    text-transform: uppercase !important;
    margin-bottom: 4px !important;
    margin-top: 16px !important;
}
[data-testid="stSidebar"] p,
[data-testid="stSidebar"] span,
[data-testid="stSidebar"] label {
    font-size: 13px !important;
    color: rgba(255,255,255,0.6) !important;
}

/* Botão principal sidebar */
[data-testid="stSidebar"] .stButton > button {
    background: transparent !important;
    border: none !important;
    color: rgba(255,255,255,0.6) !important;
    border-radius: 8px !important;
    font-weight: 400 !important;
    font-size: 13px !important;
    width: 100% !important;
    text-align: left !important;
    padding: 8px 12px !important;
    transition: all 0.15s !important;
    letter-spacing: 0 !important;
}
[data-testid="stSidebar"] .stButton > button:hover {
    background: rgba(255,255,255,0.07) !important;
    color: rgba(255,255,255,0.9) !important;
}
[data-testid="stSidebar"] .stButton > button:contains("▶") {
    background: rgba(233,69,96,0.15) !important;
    color: #E94560 !important;
    font-weight: 600 !important;
}
[data-testid="stSidebar"] .stDownloadButton > button {
    background: rgba(16,185,129,0.1) !important;
    border: 1px solid rgba(16,185,129,0.25) !important;
    color: #10B981 !important;
    border-radius: 8px !important;
    width: 100% !important;
    font-size: 12px !important;
}
[data-testid="stSidebar"] hr {
    border-color: rgba(255,255,255,0.07) !important;
    margin: 12px 0 !important;
}
[data-testid="stSidebar"] .stFileUploader {
    background: rgba(255,255,255,0.03) !important;
    border: 1px dashed rgba(255,255,255,0.12) !important;
    border-radius: 8px !important;
}
[data-testid="stSidebar"] .stFileUploader label {
    color: rgba(255,255,255,0.5) !important;
    font-size: 11px !important;
}

/* ===== FILE UPLOADER — lista de arquivos compacta (evita captura de scroll) ===== */
[data-testid="stFileUploaderFileList"] {
    max-height: 96px !important;
    overflow-y: auto !important;
}

/* ===== CONTEÚDO PRINCIPAL ===== */
.main { background: #F8FAFC !important; }
.main .block-container {
    padding-top: 1.75rem !important;
    padding-left: 2.5rem !important;
    padding-right: 2.5rem !important;
    max-width: 1440px !important;
    background: #F8FAFC !important;
}

/* ===== TÍTULOS ===== */
h1 { font-size: 26px !important; font-weight: 700 !important; color: #0F172A !important; letter-spacing: -0.3px !important; }
h2 { font-size: 18px !important; font-weight: 600 !important; color: #1E293B !important; }
h3 { font-size: 15px !important; font-weight: 600 !important; color: #334155 !important; }

/* ===== TABS ===== */
[data-testid="stTabs"] [data-baseweb="tab-list"] {
    background: transparent !important;
    border-bottom: 1px solid #E2E8F0 !important;
    gap: 2px !important;
    padding-bottom: 0 !important;
}
[data-testid="stTabs"] [data-baseweb="tab"] {
    background: transparent !important;
    border-radius: 6px 6px 0 0 !important;
    font-size: 13px !important;
    font-weight: 500 !important;
    color: #94A3B8 !important;
    padding: 10px 14px !important;
    border-bottom: 2px solid transparent !important;
    transition: all 0.15s !important;
}
[data-testid="stTabs"] [data-baseweb="tab"]:hover {
    color: #475569 !important;
    background: rgba(233,69,96,0.04) !important;
}
[data-testid="stTabs"] [aria-selected="true"] {
    color: #E94560 !important;
    border-bottom: 2px solid #E94560 !important;
    background: rgba(233,69,96,0.05) !important;
    font-weight: 600 !important;
}

/* ===== BOTÕES ===== */
.stButton > button {
    border-radius: 8px !important;
    font-weight: 500 !important;
    font-size: 13px !important;
    transition: all 0.15s !important;
    border: 1px solid #E2E8F0 !important;
}
.stButton > button[kind="primary"] {
    background: #E94560 !important;
    border: none !important;
    color: #fff !important;
    box-shadow: 0 2px 8px rgba(233,69,96,0.3) !important;
}
.stButton > button[kind="primary"]:hover {
    background: #C73652 !important;
    box-shadow: 0 4px 14px rgba(233,69,96,0.4) !important;
    transform: translateY(-1px) !important;
}
.stButton > button:hover {
    border-color: #CBD5E1 !important;
    background: #F1F5F9 !important;
}
.stDownloadButton > button {
    border-radius: 8px !important;
    font-weight: 500 !important;
    font-size: 13px !important;
}

/* ===== MÉTRICAS ===== */
[data-testid="metric-container"] {
    background: #FFFFFF !important;
    border: 1px solid #E2E8F0 !important;
    border-radius: 12px !important;
    padding: 18px 22px !important;
    box-shadow: 0 1px 4px rgba(0,0,0,0.04) !important;
    transition: box-shadow 0.15s !important;
}
[data-testid="metric-container"]:hover {
    box-shadow: 0 4px 12px rgba(0,0,0,0.08) !important;
}
[data-testid="metric-container"] label {
    font-size: 12px !important;
    font-weight: 500 !important;
    color: #94A3B8 !important;
    text-transform: uppercase !important;
    letter-spacing: 0.05em !important;
}
[data-testid="metric-container"] [data-testid="stMetricValue"] {
    font-size: 30px !important;
    font-weight: 700 !important;
    color: #0F172A !important;
    letter-spacing: -0.5px !important;
}
[data-testid="metric-container"] [data-testid="stMetricDelta"] {
    font-size: 12px !important;
}

/* ===== EXPANDERS ===== */
[data-testid="stExpander"] {
    background: #FFFFFF !important;
    border: 1px solid #E2E8F0 !important;
    border-radius: 10px !important;
    overflow: hidden !important;
    margin-bottom: 8px !important;
    box-shadow: 0 1px 3px rgba(0,0,0,0.03) !important;
}
[data-testid="stExpander"] summary {
    font-weight: 500 !important;
    font-size: 13px !important;
    padding: 12px 16px !important;
    background: #FAFAFA !important;
    color: #334155 !important;
    border-bottom: 1px solid #F1F5F9 !important;
}
[data-testid="stExpander"] summary:hover {
    background: #F1F5F9 !important;
}

/* ===== DATAFRAMES ===== */
[data-testid="stDataFrame"] {
    border: 1px solid #E2E8F0 !important;
    border-radius: 10px !important;
    overflow: hidden !important;
    box-shadow: 0 1px 3px rgba(0,0,0,0.03) !important;
}

/* ===== INPUTS ===== */
[data-testid="stTextInput"] input,
[data-testid="stTextArea"] textarea,
[data-testid="stSelectbox"] > div > div {
    border-radius: 8px !important;
    border: 1px solid #E2E8F0 !important;
    font-size: 13px !important;
    background: #FFFFFF !important;
    transition: all 0.15s !important;
}
[data-testid="stTextInput"] input:focus,
[data-testid="stTextArea"] textarea:focus {
    border-color: #E94560 !important;
    box-shadow: 0 0 0 3px rgba(233,69,96,0.1) !important;
    outline: none !important;
}

/* ===== ALERTAS ===== */
[data-testid="stAlert"] {
    border-radius: 10px !important;
    border-left-width: 4px !important;
    font-size: 13px !important;
}

/* ===== FILE UPLOADER ===== */
[data-testid="stFileUploader"] {
    border: 2px dashed #E2E8F0 !important;
    border-radius: 10px !important;
    background: #FAFAFA !important;
    transition: all 0.15s !important;
}
[data-testid="stFileUploader"]:hover {
    border-color: #E94560 !important;
    background: rgba(233,69,96,0.02) !important;
}

/* ===== SELECTBOX ===== */
[data-testid="stSelectbox"] label {
    font-size: 13px !important;
    font-weight: 500 !important;
    color: #475569 !important;
}

/* ===== CHECKBOX / TOGGLE ===== */
[data-testid="stCheckbox"] label {
    font-size: 13px !important;
    color: #475569 !important;
}
[data-testid="stToggle"] span[data-checked="true"] {
    background: #E94560 !important;
}

/* ===== PROGRESS ===== */
[data-testid="stProgressBar"] > div > div {
    background: linear-gradient(90deg, #E94560, #C73652) !important;
    border-radius: 4px !important;
}

/* ===== DIVIDER ===== */
hr {
    border: none !important;
    border-top: 1px solid #E2E8F0 !important;
    margin: 1.5rem 0 !important;
}

/* ===== SUCCESS / WARNING / ERROR ===== */
.stSuccess { border-left-color: #10B981 !important; }
.stWarning { border-left-color: #F59E0B !important; }
.stError   { border-left-color: #E94560 !important; }
.stInfo    { border-left-color: #3B82F6 !important; }

/* ===== CÓDIGO ===== */
code, pre {
    border-radius: 6px !important;
    font-size: 12px !important;
}

/* ===== CAPTION ===== */
.stCaptionContainer p {
    font-size: 12px !important;
    color: #94A3B8 !important;
}

/* ===== RADIO ===== */
[data-testid="stRadio"] label {
    font-size: 13px !important;
    color: #475569 !important;
}
</style>""", unsafe_allow_html=True)



DB_PATH = "certificados.db"

# ==========================================
# CONEXÃO
# ==========================================

if "db_version" not in st.session_state:
    st.session_state["db_version"] = 0

def _abrir_conexao(db_path):
    c = sqlite3.connect(db_path, check_same_thread=False, timeout=30)
    c.execute("PRAGMA journal_mode=WAL")
    c.execute("PRAGMA synchronous=NORMAL")
    c.execute("PRAGMA cache_size=-65536")       # 64MB de cache (era 32MB)
    c.execute("PRAGMA temp_store=MEMORY")
    c.execute("PRAGMA mmap_size=268435456")     # 256MB memory-mapped I/O
    c.execute("PRAGMA busy_timeout=10000")
    c.commit()
    return c


def commit_seguro(tentativas=5, espera=0.5):
    """Faz commit com retry em caso de lock do SQLite."""
    import time
    for i in range(tentativas):
        try:
            conn.commit()
            return
        except sqlite3.OperationalError as e:
            if "locked" in str(e).lower() and i < tentativas - 1:
                time.sleep(espera)
            else:
                raise

def _conexao_valida(c):
    try:
        c.execute("SELECT 1")
        return True
    except Exception:
        return False

@st.cache_resource(show_spinner=False)
def get_connection(db_path, _version):
    return _abrir_conexao(db_path)

conn = get_connection(DB_PATH, st.session_state["db_version"])

# Fallback: se a conexão cacheada estiver fechada, abre diretamente
if not _conexao_valida(conn):
    st.cache_resource.clear()
    conn = _abrir_conexao(DB_PATH)

cursor = conn.cursor()

# ==========================================
# TABELAS
# ==========================================


@st.cache_resource(show_spinner=False)
def _preparar_schema(_db_version):
    """Cria tabelas e roda migrações UMA VEZ por sessão (via cache_resource),
    em vez de a cada re-execução do script — isso elimina lentidão por clique."""
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS certificados (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        ip_bri TEXT UNIQUE,
        produto TEXT,
        ce_bri TEXT,
        familia TEXT,
        rev INTEGER,
        data_emissao TEXT,
        arquivo_pdf TEXT,
        data_cadastro TEXT,
        data_atualizacao TEXT
    )
    """)

    cursor.execute("""
    CREATE TABLE IF NOT EXISTS itens (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        certificado_id INTEGER,
        ordem INTEGER,
        marca TEXT,
        modelo TEXT,
        nome TEXT,
        codigo TEXT,
        modelo_ref_key TEXT
    )
    """)

    cursor.execute("""
    CREATE TABLE IF NOT EXISTS historico_alteracoes (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        ip_bri TEXT,
        rev_antiga INTEGER,
        rev_nova INTEGER,
        modelo TEXT,
        codigo TEXT,
        tipo_alteracao TEXT,
        campo_alterado TEXT,
        valor_antigo TEXT,
        valor_novo TEXT,
        arquivo_pdf TEXT,
        data_hora TEXT
    )
    """)

    cursor.execute("""
    CREATE TABLE IF NOT EXISTS registros (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        cliente_base TEXT,
        fabrica TEXT,
        ce_bri TEXT,
        familia TEXT,
        registro TEXT,
        endereco_fabrica TEXT,
        arquivo_excel TEXT,
        data_cadastro TEXT
    )
    """)


    cursor.execute("""
    CREATE TABLE IF NOT EXISTS sistema5_clientes (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        categoria TEXT,
        cliente_base TEXT,
        data_cadastro TEXT,
        UNIQUE(categoria, cliente_base)
    )
    """)

    cursor.execute("""
    CREATE TABLE IF NOT EXISTS sistema5_fabricas (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        cliente_id INTEGER,
        fabrica TEXT,
        ce_bri TEXT,
        endereco_fabrica TEXT,
        data_cadastro TEXT,
        UNIQUE(cliente_id, fabrica)
    )
    """)

    cursor.execute("""
    CREATE TABLE IF NOT EXISTS sistema5_arquivos (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        cliente_id INTEGER,
        fabrica_id INTEGER,
        tipo_processo TEXT,
        ip_processo TEXT,
        data_processo TEXT,
        arquivo_nome TEXT,
        data_upload TEXT
    )
    """)

    cursor.execute("""
    CREATE TABLE IF NOT EXISTS sistema5_itens (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        arquivo_id INTEGER,
        cliente_base TEXT,
        categoria TEXT,
        fabrica TEXT,
        ce_bri TEXT,
        endereco_fabrica TEXT,
        tipo_processo TEXT,
        ip_processo TEXT,
        data_processo TEXT,
        familia TEXT,
        item TEXT,
        marca TEXT,
        modelo TEXT,
        nome TEXT,
        codigo TEXT,
        modelo_ref_key TEXT,
        arquivo_nome TEXT,
        data_upload TEXT
    )
    """)


    cursor.execute("""
    CREATE TABLE IF NOT EXISTS ip_bri_familias (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        ce_bri TEXT,
        familia TEXT,
        ip_bri TEXT,
        observacao TEXT,
        data_cadastro TEXT,
        data_atualizacao TEXT,
        UNIQUE(ce_bri, familia)
    )
    """)

    # ---- Biblioteca de selos "Segurança/REGISTRO" por Cliente+Fábrica+Família ----
    # Base pro futuro módulo de Geração de Etiquetas.
    # Cada combinação Cliente+Fábrica+Família pode ter até 4 variantes visuais do
    # selo (amarelo, P&B, compacto colorido, compacto P&B), todas com o MESMO
    # número de registro (lido por OCR ao subir a primeira imagem).
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS selos_registro (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        cliente_base TEXT,
        fabrica TEXT,
        familia TEXT,
        registro TEXT,
        selo_amarelo BLOB,
        selo_pb BLOB,
        selo_compacto_cor BLOB,
        selo_compacto_pb BLOB,
        data_cadastro TEXT,
        data_atualizacao TEXT,
        UNIQUE(cliente_base, fabrica, familia)
    )
    """)

    # Migração: se a tabela selos_registro veio de uma versão antiga (coluna 'imagem'
    # única em vez das 4 variantes), adiciona as colunas novas sem perder o que existe.
    def _garantir_coluna_selos(coluna, tipo):
        try:
            info = cursor.execute("PRAGMA table_info(selos_registro)").fetchall()
            existe = any(row[1] == coluna for row in info)
            if not existe:
                cursor.execute(f"ALTER TABLE selos_registro ADD COLUMN {coluna} {tipo}")
        except Exception:
            pass

    for _col, _tipo in [
        ("registro", "TEXT"),
        ("selo_amarelo", "BLOB"),
        ("selo_pb", "BLOB"),
        ("selo_compacto_cor", "BLOB"),
        ("selo_compacto_pb", "BLOB"),
    ]:
        _garantir_coluna_selos(_col, _tipo)

    # ---- Imagens genéricas reaproveitáveis em qualquer etiqueta (chorão, pilha/bateria) ----
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS assets_etiqueta_genericos (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        tipo TEXT UNIQUE,
        imagem BLOB,
        nome_arquivo TEXT,
        largura INTEGER,
        altura INTEGER,
        data_cadastro TEXT,
        data_atualizacao TEXT
    )
    """)

    # ---- Textos padrão que entram nas etiquetas (advertências, pilha, restritivos etc) ----
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS textos_etiqueta (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        categoria TEXT,
        titulo TEXT,
        conteudo TEXT,
        data_cadastro TEXT,
        data_atualizacao TEXT
    )
    """)

    # 4 modelos-Word fixos de selo (amarelo, pb, compacto_cor, compacto_pb).
    # O número de registro dentro deles é texto editável -> na geração, o sistema
    # substitui pelo registro correto vindo da tabela Registros. Não usa mais OCR.
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS modelos_selo (
        variante TEXT PRIMARY KEY,
        arquivo_docx BLOB,
        nome_arquivo TEXT,
        registro_exemplo TEXT,
        data_atualizacao TEXT
    )
    """)

    # Cache dos selos já convertidos (Word -> PNG): evita chamar o LibreOffice
    # de novo para o mesmo registro. A chave inclui o hash do modelo, então
    # trocar o modelo de selo invalida o cache sozinho.
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS cache_selo_png (
        variante TEXT,
        registro TEXT,
        hash_modelo TEXT,
        png BLOB,
        PRIMARY KEY (variante, registro, hash_modelo)
    )
    """)

    # Cadastro de clientes (importadores) pra geração de etiquetas.
    # Preenchido manualmente pra bater com o cartão CNPJ. Editável.
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS clientes_etiqueta (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        apelido TEXT UNIQUE,
        razao_social TEXT,
        cnpj TEXT,
        endereco TEXT,
        sac TEXT,
        origem TEXT,
        data_cadastro TEXT,
        data_atualizacao TEXT
    )
    """)

    cursor.execute("""
    CREATE TABLE IF NOT EXISTS sac_imagem_cliente (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        cliente_apelido TEXT NOT NULL UNIQUE,
        imagem BLOB,
        nome_arquivo TEXT,
        largura_cm REAL DEFAULT 3.2,
        recuo_cm REAL DEFAULT 0.55,
        afast_cm REAL DEFAULT 0.0,
        data_atualizada TEXT
    )
    """)
    for _col_sql in ("ALTER TABLE sac_imagem_cliente ADD COLUMN recuo_cm REAL DEFAULT 0.55",
                     "ALTER TABLE sac_imagem_cliente ADD COLUMN afast_cm REAL DEFAULT 0.0"):
        try:  # bancos criados antes dessas colunas
            cursor.execute(_col_sql)
        except Exception:
            pass

    cursor.execute("""
    CREATE TABLE IF NOT EXISTS logos_cliente (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        cliente_apelido TEXT NOT NULL UNIQUE,
        logo_bytes BLOB,
        nome_arquivo TEXT,
        pos_h_cm REAL DEFAULT 0.5,
        pos_v_cm REAL DEFAULT 1.0,
        data_atualizada TEXT
    )
    """)

    commit_seguro()

_preparar_schema(st.session_state["db_version"])



def coluna_existe(tabela, coluna):
    """Verifica se uma coluna já existe na tabela antes de tentar ALTER TABLE."""
    try:
        info = cursor.execute(f"PRAGMA table_info({tabela})").fetchall()
        return any(row[1] == coluna for row in info)
    except Exception:
        return True  # assume que existe para não tentar adicionar

# Garante colunas novas antes de criar índices em bancos antigos
if not coluna_existe("sistema5_itens", "modelo_ref_key"):
    try:
        cursor.execute("ALTER TABLE sistema5_itens ADD COLUMN modelo_ref_key TEXT")
        commit_seguro()
    except Exception:
        pass

if not coluna_existe("itens", "modelo_ref_key"):
    try:
        cursor.execute("ALTER TABLE itens ADD COLUMN modelo_ref_key TEXT")
        commit_seguro()
    except Exception:
        pass

# Índices para performance em buscas por campo mais usados
cursor.execute("CREATE INDEX IF NOT EXISTS idx_itens_codigo ON itens(codigo)")
cursor.execute("CREATE INDEX IF NOT EXISTS idx_itens_modelo ON itens(modelo)")
cursor.execute("CREATE INDEX IF NOT EXISTS idx_certificados_ce_bri ON certificados(ce_bri)")
cursor.execute("CREATE INDEX IF NOT EXISTS idx_certificados_ip_bri ON certificados(ip_bri)")
cursor.execute("CREATE INDEX IF NOT EXISTS idx_s5_itens_modelo ON sistema5_itens(modelo)")
cursor.execute("CREATE INDEX IF NOT EXISTS idx_s5_itens_arquivo_id ON sistema5_itens(arquivo_id)")
cursor.execute("CREATE INDEX IF NOT EXISTS idx_s5_itens_modelo_ref_key ON sistema5_itens(modelo_ref_key)")
cursor.execute("CREATE INDEX IF NOT EXISTS idx_itens_modelo_ref_key ON itens(modelo_ref_key)")
cursor.execute("CREATE INDEX IF NOT EXISTS idx_ip_bri_familias_ce_fam ON ip_bri_familias(ce_bri, familia)")
cursor.execute("CREATE INDEX IF NOT EXISTS idx_s5_itens_cliente_base ON sistema5_itens(cliente_base)")
cursor.execute("CREATE INDEX IF NOT EXISTS idx_s5_itens_fabrica ON sistema5_itens(fabrica)")
cursor.execute("CREATE INDEX IF NOT EXISTS idx_s5_itens_ip_processo ON sistema5_itens(ip_processo)")
cursor.execute("CREATE INDEX IF NOT EXISTS idx_s5_itens_codigo ON sistema5_itens(codigo)")
cursor.execute("CREATE INDEX IF NOT EXISTS idx_s5_arquivos_ip_processo ON sistema5_arquivos(ip_processo)")
cursor.execute("CREATE INDEX IF NOT EXISTS idx_s5_arquivos_cliente_id ON sistema5_arquivos(cliente_id)")
cursor.execute("CREATE INDEX IF NOT EXISTS idx_registros_ce_bri ON registros(ce_bri)")
cursor.execute("CREATE INDEX IF NOT EXISTS idx_registros_cliente_base ON registros(cliente_base)")
cursor.execute("CREATE INDEX IF NOT EXISTS idx_registros_fabrica ON registros(fabrica)")
commit_seguro()

# ==========================================
# FUNÇÕES GERAIS
# ==========================================


def clean(x):
    if x is None:
        return ""
    s = str(x)
    # Normaliza caracteres tipográficos que estão fora do ISO-8859-1 (evita '?' no XML)
    s = (s
         .replace('–', '-')   # en dash  –
         .replace('—', '-')   # em dash  —
         .replace('―', '-')   # horizontal bar
         .replace('‘', "'")   # ' (aspas simples esquerda)
         .replace('’', "'")   # ' (aspas simples direita)
         .replace('“', '"')   # " (aspas duplas esquerda)
         .replace('”', '"')   # " (aspas duplas direita)
         .replace('…', '...')  # … (reticências)
         .replace(' ', ' ')   # non-breaking space
         )
    return re.sub(r"\s+", " ", s.replace("\n", " ")).strip()




def normalizar_hifens_ref(valor):
    """
    Padroniza hífens unicode, remove espaços invisíveis e normaliza espaços.
    NÃO remove hífens comuns. SK-126 continua diferente de SK126.
    """
    texto = clean(valor).upper()

    for h in ["‐", "‑", "‒", "–", "—", "−", "﹣", "－"]:
        texto = texto.replace(h, "-")

    texto = texto.replace("\u200b", "")
    texto = texto.replace("\u200c", "")
    texto = texto.replace("\u200d", "")
    texto = texto.replace("\ufeff", "")
    texto = texto.replace("\xa0", " ")

    texto = re.sub(r"\s+", " ", texto).strip()

    return texto


def _referencia_do_modelo(modelo):
    """Parte do MODELO antes de ' - ' (a referência de fato). Ex.: 'LU4542-3 - BRINQUEDO X' -> 'LU4542-3'."""
    return re.split(r"\s+-\s+", normalizar_hifens_ref(modelo), maxsplit=1)[0].strip()


def modelo_corresponde_referencia_exata(modelo_banco, ref_busca, filtro_rigoroso=False):
    """
    Verifica se um modelo do banco corresponde à referência buscada.
    
    filtro_rigoroso=False (padrão): aceita qualquer modelo que comece com a referência
    filtro_rigoroso=True: rejeita variantes numéricas (ex: ref=0122 não aceita 0122-18)
    """
    modelo = normalizar_hifens_ref(modelo_banco)
    ref    = normalizar_hifens_ref(ref_busca)

    if not modelo or not ref:
        return False
    if modelo == ref:
        return True
    # No banco o modelo vem como "REFERÊNCIA - DESCRIÇÃO" (ex.: "LU4542 - BRINQUEDO ...").
    # Se a parte antes do " - " é exatamente a referência buscada, é o item certo
    # (antes, o filtro rigoroso recusava até esse caso por causa do espaço antes do hífen).
    if _referencia_do_modelo(modelo) == ref:
        return True
    if not modelo.startswith(ref):
        return False

    resto = modelo[len(ref):]
    if not resto:
        return True

    if not filtro_rigoroso:
        # Rejeita se o sufixo começa com dígito — seria outra referência (DT-1039 ≠ DT-103)
        return not re.match(r'^\d', resto)

    # Modo rigoroso: só aceita hífen seguido de letra (descrição), nunca número
    if re.match(r"^-[A-Za-zÀ-ÿ].*", resto):
        return True

    return False


def filtrar_resultado_por_referencia_exata(df, ref_busca):
    if df is None or df.empty:
        return pd.DataFrame()

    col_modelo = None

    if "MODELO" in df.columns:
        col_modelo = "MODELO"
    elif "modelo" in df.columns:
        col_modelo = "modelo"

    if not col_modelo:
        return pd.DataFrame()

    filtrado = df[
        df[col_modelo].apply(
            lambda modelo: modelo_corresponde_referencia_exata(
                modelo, ref_busca,
                filtro_rigoroso=st.session_state.get("filtro_referencia_rigoroso", False)
            )
        )
    ].copy()

    # Referência exata vem primeiro: "LU4542" ganha de "LU4542-3", mesmo que o -3 seja
    # mais recente. Dentro de cada grupo a ordem original (data do processo) é mantida.
    if len(filtrado) > 1:
        ref_n = normalizar_hifens_ref(ref_busca)
        exato = filtrado[col_modelo].apply(lambda m: _referencia_do_modelo(m) == ref_n)
        if exato.any() and not exato.all():
            filtrado = pd.concat([filtrado[exato], filtrado[~exato]], ignore_index=True)

    return filtrado



def codigo_barras_para_texto(valor, number_format=None):
    """
    Converte código de barras para texto preservando zeros à esquerda quando possível.

    Problema:
    Excel pode armazenar 0789123456789 como número 789123456789.
    Se a célula tiver formato 0000000000000, reconstruímos o zero perdido com zfill.
    """

    if valor is None:
        return None

    texto = str(valor).strip()

    if texto.lower() in ["", "nan", "none", "null"]:
        return None

    # Remove .0 quando veio de número inteiro lido como float.
    if re.fullmatch(r"\d+\.0", texto):
        texto = texto[:-2]

    # Primeiro trecho quando vier "codigo/codigo"
    texto = re.split(r"[\/\n]", texto)[0]

    digitos = re.sub(r"\D", "", texto)

    if not digitos:
        return None

    # Se a célula Excel tem formatação do tipo 0000000000000,
    # usa a quantidade de zeros do formato para restaurar zeros à esquerda.
    if number_format:
        fmt = str(number_format)

        # Pega o maior bloco contínuo de zeros do formato.
        blocos_zeros = re.findall(r"0{8,14}", fmt)

        if blocos_zeros:
            tamanho = max(len(b) for b in blocos_zeros)

            if len(digitos) < tamanho:
                digitos = digitos.zfill(tamanho)

    if len(digitos) < 8 or len(digitos) > 14:
        return None

    return digitos



def ler_valor_celula_preservando_zeros(cell):
    """
    Lê o valor de uma célula preservando zeros à esquerda.
    Se a célula tem valor texto, usa diretamente.
    Se tem valor numérico, converte para inteiro (remove .0) sem alterar dígitos.
    Não tenta "adivinhar" zeros perdidos — deixa a busca ser flexível.
    """
    valor = cell.value
    if valor is None:
        return ""

    # Se já é string, usa direto (preserva "0156" como está)
    if isinstance(valor, str):
        texto = valor.strip()
        if texto.lower() in ["nan", "none", "null", ""]:
            return ""
        return texto

    # Se é número, converte sem .0
    texto = str(valor).strip()
    if re.fullmatch(r"\d+\.0", texto):
        texto = texto[:-2]

    if not texto or texto.lower() in ["nan", "none", "null"]:
        return ""

    return texto


def referencia_chave_exata(valor):
    texto = normalizar_hifens_ref(valor) if "normalizar_hifens_ref" in globals() else clean(valor).upper()
    return texto.strip()


def referencia_inicial_chave_modelo(modelo):
    texto = referencia_chave_exata(modelo)
    partes = re.split(r"\s+-\s+", texto, maxsplit=1)
    if partes:
        return partes[0].strip()
    return texto.strip()


def atualizar_chaves_referencia_banco():
    try:
        pendentes_s5 = cursor.execute("""
        SELECT id, modelo
        FROM sistema5_itens
        WHERE modelo IS NOT NULL
        AND modelo != ''
        AND (modelo_ref_key IS NULL OR modelo_ref_key = '')
        LIMIT 10000
        """).fetchall()

        for item_id, modelo in pendentes_s5:
            cursor.execute(
                "UPDATE sistema5_itens SET modelo_ref_key = ? WHERE id = ?",
                (referencia_inicial_chave_modelo(modelo), item_id)
            )

        pendentes_cert = cursor.execute("""
        SELECT id, modelo
        FROM itens
        WHERE modelo IS NOT NULL
        AND modelo != ''
        AND (modelo_ref_key IS NULL OR modelo_ref_key = '')
        LIMIT 10000
        """).fetchall()

        for item_id, modelo in pendentes_cert:
            cursor.execute(
                "UPDATE itens SET modelo_ref_key = ? WHERE id = ?",
                (referencia_inicial_chave_modelo(modelo), item_id)
            )

        commit_seguro()
    except Exception:
        pass


def corrigir_texto(texto):
    if texto is None:
        return ""

    return fix_text(str(texto))



def extrair_codigo_unico(codigo_raw):
    return codigo_barras_para_texto(codigo_raw)


def limitar_nome(nome):
    nome = clean(nome)
    if len(nome) <= 200:
        return nome

    # Aplicadas em ordem, parando assim que ≤200 — mesmo padrão do XML Rápido.
    # O início da descrição é sempre preservado: o corte final remove do final.
    # Tuplas: (padrão, abreviação, é_regex)
    _abrevs = [
        ("MECANISMO SIMPLES",                  "MEC.SIMPL.", False),
        ("BASICAMENTE",                         "BASIC.",     False),
        ("DENOMINADO",                          "DENOM.",     False),
        ("UMEDECENDO",                          "UMED.",      False),
        ("INVISIVEIS",                          "INVIS.",     False),
        ("INVISIVEL",                           "INVIS.",     False),
        ("VARIADOS",                            "VAR.",       False),
        ("VISIVEL",                             "VIS.",       False),
        ("PRODUZIDO",                           "PROD.",      False),
        ("INDICATIVO",                          "IND.",       False),
        ("RESTRITIVO",                          "REST.",      False),
        ("RESTRIÇÃO",                           "REST.",      False),
        (r'(?<![A-Za-z])ANOS\b',               "A",          True),
        (r'(?<![A-Za-z])MESES\b',              "MES.",       True),
        (r'\bINJE[ÇC]ÃO\b|\bINJECAO\b',        "INJ.",       True),
        (r'\bM[ÁA]XIMA\b',                     "MAX.",       True),
        (r'\bPL[ÁA]STICO\b',                   "PLAST.",     True),
        ("CONTROLE",                            "CONT.",      False),
        ("REMOTO",                              "REM.",       False),
        ("VELOCIDADE",                          "VEL.",       False),
        (r'\bMEDIDAS?\b',                       "MED.",       True),
        # --- abreviações secundárias (aplicadas só se ainda >200) ---
        ("ILUSTRAÇÕES",                         "ILUSTR.",    False),
        ("INFANTIL",                            "INF.",       False),
        (r'\bCONJUNTOS?\b',                     "CONJ.",      True),
        (r'\bDESENHOS?\b',                      "DES.",       True),
        ("CANETA",                              "CAN.",       False),
        ("SORTIDO",                             "SORT.",      False),
        (r'\bLIVROS?\b',                        "LIV.",       True),
        ("D'AGUA",                              "D'AG.",      False),
    ]
    for _old, _new, _regex in _abrevs:
        if len(nome) <= 200:
            break
        if _regex:
            nome = re.sub(_old, _new, nome, flags=re.IGNORECASE)
        else:
            nome = nome.replace(_old, _new)

    return nome[:200]



def escape_xml(texto):
    return str(texto)\
        .replace("&", "&amp;")\
        .replace("<", "&lt;")\
        .replace(">", "&gt;")



def verificar_codigos_duplicados(df):
    duplicados = df[
        df.duplicated(
            subset=["CODIGO"],
            keep=False
        )
    ].copy()

    if not duplicados.empty:
        duplicados = duplicados.sort_values(by="CODIGO")

    return duplicados


# ==========================================
# REV
# ==========================================


def extrair_rev(texto):
    texto = corrigir_texto(texto)

    padroes = [
        r"\bREV\.?\s*:?\s*(\d+)",
        r"\bREVISÃO\s*:?\s*(\d+)",
        r"\bREVISAO\s*:?\s*(\d+)"
    ]

    for padrao in padroes:
        match = re.search(
            padrao,
            texto,
            flags=re.IGNORECASE
        )

        if match:
            return int(match.group(1))

    linhas = [clean(l) for l in texto.split("\n") if clean(l)]

    for i, linha in enumerate(linhas):
        if linha.upper() in ["REV", "REV.", "REVISÃO", "REVISAO"] and i + 1 < len(linhas):
            numero = re.sub(r"\D", "", linhas[i + 1])
            if numero:
                return int(numero)

    return 0


# ==========================================
# EXTRAÇÃO CERTIFICADO
# ==========================================


def extrair_familia_ip_bri(ip_bri):
    if not ip_bri:
        return None

    match = re.search(r"-([0-9]+)$", ip_bri)

    if not match:
        return None

    return str(int(match.group(1)))



def extrair_dados_certificado(pdf_path):
    doc = fitz.open(str(pdf_path))

    texto = ""

    for page in doc:
        texto += page.get_text() + "\n"

    texto = corrigir_texto(texto)

    ip_bri = None
    produto = None
    ce_bri = None
    data_emissao = None

    ip_match = re.search(
        r"IP-BRI-\d+\/\d+-\d+",
        texto
    )

    if ip_match:
        ip_bri = ip_match.group(0)

    ce_match = re.search(
        r"CE-BRI-[A-Z0-9\-]+",
        texto,
        flags=re.IGNORECASE
    )

    if ce_match:
        ce_bri = ce_match.group(0).upper()

    produto_match = re.search(
        r"Produto:\s*(.+)",
        texto
    )

    if produto_match:
        produto = clean(produto_match.group(1))

    emissao_match = re.search(
        r"Data de Emissão:\s*(\d{2}\/\d{2}\/\d{4})",
        texto,
        flags=re.IGNORECASE
    )

    if emissao_match:
        data_emissao = emissao_match.group(1)

    rev = extrair_rev(texto)
    familia = extrair_familia_ip_bri(ip_bri)

    return {
        "ip_bri": ip_bri,
        "produto": produto,
        "ce_bri": ce_bri,
        "rev": rev,
        "familia": familia,
        "data_emissao": data_emissao
    }


# ==========================================
# PARSE PDF
# ==========================================


def parse_pdf(pdf_path):
    rows = []

    with pdfplumber.open(str(pdf_path)) as pdf:
        for page in pdf.pages:
            for table in page.extract_tables() or []:
                for row in table:
                    if not row or len(row) < 6:
                        continue

                    ordem = clean(row[1])

                    if not re.fullmatch(r"\d{3,4}", ordem):
                        continue

                    ordem = int(ordem)

                    marca = clean(corrigir_texto(row[2]))
                    modelo = clean(corrigir_texto(row[3]))
                    nome = clean(corrigir_texto(row[4]))

                    codigo_raw = clean(corrigir_texto(row[5]))
                    codigo = extrair_codigo_unico(codigo_raw)

                    if not codigo:
                        continue

                    rows.append([
                        ordem,
                        marca,
                        modelo,
                        nome,
                        codigo
                    ])

    rows.sort(key=lambda x: x[0])

    return rows


# ==========================================
# PARSE PDF INNAC (sem salvar no banco)
# ==========================================

def _parse_pdf_innac_fitz(pdf_path):
    """Extração via fitz (PyMuPDF). Funciona bem quando o PDF repete cabeçalhos em todas as páginas."""
    _rows = []
    _doc = fitz.open(str(pdf_path))
    for _page in _doc:
        _tabs = _page.find_tables()
        for _tab in _tabs.tables:
            for _row in _tab.extract():
                if not _row or len(_row) < 6:
                    continue
                _ordem_raw = str(_row[1] or '').strip()
                if re.fullmatch(r'\d{1,4}', _ordem_raw):
                    _ordem = int(_ordem_raw)
                    _marca       = clean(corrigir_texto(str(_row[2] or '')))
                    _modelo_full = clean(corrigir_texto(str(_row[3] or ''))).strip('"').strip("'")
                    _desc        = clean(corrigir_texto(str(_row[4] or '').replace('\n', ' ')))
                    _codigo_raw  = str(_row[5] or '').strip()
                    _tokens = [t for t in re.split(r'[\s\-]', _modelo_full.strip()) if t]
                    _ref = _tokens[0] if _tokens else ''
                    _codigo = re.sub(r'[^0-9]', '', _codigo_raw)
                    if len(_codigo) < 8 or not _ref:
                        continue
                    _rows.append([_ordem, _marca, _modelo_full, _desc, _codigo])
                else:
                    _c2 = str(_row[2] or '').strip()
                    _c3 = str(_row[3] or '').strip()
                    if not _c2 and not _c3 and _rows:
                        _cont = clean(corrigir_texto(str(_row[4] or '').replace('\n', ' ')))
                        if _cont:
                            _rows[-1][3] = (_rows[-1][3].rstrip(' ') + ' ' + _cont).strip()
    _seen = set()
    _unique = []
    for _r in sorted(_rows, key=lambda x: x[0]):
        if _r[4] not in _seen:
            _seen.add(_r[4])
            _unique.append(_r)
    return _unique, len(_doc)


def _parse_pdf_innac_pdfplumber(pdf_path):
    """
    Fallback via pdfplumber. Usado quando fitz falha em certificados cujo cabeçalho
    aparece apenas na primeira página da tabela (sem repetição nas demais páginas).
    pdfplumber usa análise posicional de palavras e linhas, não depende de cabeçalhos.
    """
    import pdfplumber
    _rows = []
    with pdfplumber.open(str(pdf_path)) as _pdf:
        for _page in _pdf.pages:
            _table = _page.extract_table()
            if not _table:
                continue
            for _row in _table:
                if not _row or len(_row) < 6:
                    continue
                _ordem_raw = str(_row[1] or '').strip()
                if not re.fullmatch(r'\d{1,4}', _ordem_raw):
                    continue
                _ordem = int(_ordem_raw)
                _marca       = clean(corrigir_texto(str(_row[2] or '')))
                _modelo_full = clean(corrigir_texto(str(_row[3] or ''))).strip('"').strip("'")
                _desc        = clean(corrigir_texto(str(_row[4] or '').replace('\n', ' ')))
                _codigo_raw  = str(_row[5] or '').strip()
                _tokens = [t for t in re.split(r'[\s\-]', _modelo_full.strip()) if t]
                _ref = _tokens[0] if _tokens else ''
                _codigo = re.sub(r'[^0-9]', '', _codigo_raw)
                if len(_codigo) < 8 or not _ref:
                    continue
                _rows.append([_ordem, _marca, _modelo_full, _desc, _codigo])
    _seen = set()
    _unique = []
    for _r in sorted(_rows, key=lambda x: x[0]):
        if _r[4] not in _seen:
            _seen.add(_r[4])
            _unique.append(_r)
    return _unique


def _parse_pdf_innac(pdf_path):
    """
    Parser para certificados INNAC (Instituto Nacional de Avaliação da Conformidade).
    Tabela com 7 colunas: [* | Ordem | Marca | Modelo | Descrição | Código de Barras | Pai]

    Tenta fitz primeiro. Se o rendimento for suspeitamente baixo para o tamanho do PDF
    (certificado com cabeçalho ausente na maioria das páginas), aciona fallback pdfplumber.
    """
    _result, _n_pages = _parse_pdf_innac_fitz(pdf_path)

    # Heurística: PDFs grandes (>10 páginas) devem render pelo menos 1 item a cada 4 páginas.
    # Se ficou abaixo disso, o fitz provavelmente perdeu o alinhamento de colunas.
    _limiar = max(3, _n_pages // 4)
    if _n_pages > 10 and len(_result) < _limiar:
        try:
            _result_pb = _parse_pdf_innac_pdfplumber(pdf_path)
            if len(_result_pb) > len(_result):
                return _result_pb
        except Exception:
            pass  # pdfplumber falhou — devolve o que fitz conseguiu

    return _result


def _limitar_nome_innac(nome):
    """
    Aplica abreviações padrão PT-BR para descrições do certificado INNAC.
    As abreviações são diferentes do padrão interno pois o INNAC usa terminologia
    própria (REVESTIMENTO EXTERNO, FAIXA ETARIA, COSTURA INVISÍVEL, etc.).
    Garante máximo de 200 caracteres.
    """
    nome = clean(nome)
    if len(nome) <= 200:
        return nome
    _abrevs_innac = [
        # Expressões compostas — aplicar ANTES das palavras individuais
        ('REVESTIMENTO EXTERNO',       'REV.EXT.'),
        ('DETALHES EM TECIDO BORDADO', 'DET.BORD.'),
        ('FAIXA ETARIA INDICATIVA',    'F.IND.'),
        ('FAIXA ETARIA RESTRITIVA',    'F.REST.'),
        ('COSTURA INDUSTRIAL',         'CST.IND.'),
        ('COSTURA INVISÍVEL',          'CST.INV.'),
        ('COSTURA INVISIVEL',          'CST.INV.'),
        ('FIXAÇÃO DE COMPONENTES',     'FIX.COMP.'),
        ('FIXACAO DE COMPONENTES',     'FIX.COMP.'),
        ('PONTO ESCADA',               'PT.ESC.'),
        ('TECIDO E METAL',             'TEC.MET.'),
        # Palavras individuais — apenas se ainda ultrapassar 200
        ('ENCHIMENTO',                 'ENCH.'),
        ('REVESTIMENTO',               'REVEST.'),
        ('FAIXA ETARIA',               'F.ET.'),
        ('INDICATIVA',                 'INDIC.'),
        ('RESTRITIVA',                 'RESTR.'),
        ('INDUSTRIAL',                 'IND.'),
        ('INVISÍVEL',                  'INVIS.'),
        ('INVISIVEL',                  'INVIS.'),
        ('COMPONENTES',                'COMP.'),
        ('EXTERNO',                    'EXT.'),
        ('BORDADO',                    'BORD.'),
        ('COSTURA',                    'COST.'),
        ('FIXAÇÃO',                    'FIX.'),
        ('FIXACAO',                    'FIX.'),
        ('TECIDO',                     'TEC.'),
    ]
    _d = nome
    for _old, _new in _abrevs_innac:
        if len(_d) <= 200:
            break
        _d = _d.replace(_old, _new)
    return _d[:200].rstrip(',; ') if len(_d) > 200 else _d


def _gerar_xml_innac(df, sufixo):
    """Gera XML INNAC usando _limitar_nome_innac (abreviações específicas do certificado INNAC)."""
    linhas = [
        '<?xml version="1.0" encoding="ISO-8859-1"?>',
        '<ArrayOfItemSolicitacao>'
    ]
    for _, r in df.iterrows():
        modelo = r["MODELO"].rstrip(".,") + sufixo
        linhas.append(f"""
<ItemSolicitacao>
<Marca>{escape_xml(r['MARCA'])}</Marca>
<Modelo>{escape_xml(modelo)}</Modelo>
<Nome>{escape_xml(_limitar_nome_innac(r['NOME']))}</Nome>
<CodigosBarras>
<Codigo>{str(r['CODIGO'])}</Codigo>
</CodigosBarras>
</ItemSolicitacao>
""")
    linhas.append("</ArrayOfItemSolicitacao>")
    return "\n".join(linhas)


def _extrair_header_innac(pdf_path):
    """Extrai cabeçalho do certificado INNAC: IP-BRI, CE-BRI, data de emissão, REV."""
    _doc = fitz.open(str(pdf_path))
    _texto = _doc[0].get_text()  # cabeçalho está na página 1
    _linhas = _texto.split('\n')

    # IP-BRI  ex: IP-BRI-2281/2025-05
    _ip = re.search(r'IP-BRI-\d+\/\d+-\d+', _texto)
    _ip_bri = _ip.group(0) if _ip else None

    # CE-BRI  ex: CE-BRI/INNAC-02724-01A
    _ce = re.search(r'CE-BRI[\/\-][A-Z0-9\/\-]+', _texto)
    _ce_bri = _ce.group(0).rstrip('-').strip() if _ce else None

    # Data de Emissão  ex: 29/12/2025
    _em = re.search(r'Data de Emiss[aã]o:\s*(\d{2}\/\d{2}\/\d{4})', _texto, re.IGNORECASE)
    _data_emissao = _em.group(1) if _em else None

    # REV: número isolado na linha imediatamente antes do label 'Revisão'
    _rev = None
    for _i, _l in enumerate(_linhas):
        if _l.strip() == 'Revisão':
            for _j in range(max(0, _i - 7), _i):
                _m = re.fullmatch(r'\d+', _linhas[_j].strip())
                if _m:
                    _rev = int(_m.group(0))
                    break
            break

    # Quantidade de produtos declarada no certificado
    _qtd = re.search(r'Quantidade de produtos:\s*(\d+)', _texto)
    _qtd_prod = int(_qtd.group(1)) if _qtd else None

    return {
        'ip_bri':       _ip_bri,
        'ce_bri':       _ce_bri,
        'data_emissao': _data_emissao,
        'rev':          _rev,
        'qtd_produtos': _qtd_prod,
    }


# ==========================================
# XML
# ==========================================


def gerar_xml(df, sufixo):
    linhas = [
        '<?xml version="1.0" encoding="ISO-8859-1"?>',
        '<ArrayOfItemSolicitacao>'
    ]

    for _, r in df.iterrows():
        modelo = r["MODELO"].rstrip(".,") + sufixo

        linhas.append(f"""
<ItemSolicitacao>
<Marca>{escape_xml(r['MARCA'])}</Marca>
<Modelo>{escape_xml(modelo)}</Modelo>
<Nome>{escape_xml(limitar_nome(r['NOME']))}</Nome>
<CodigosBarras>
<Codigo>{str(r['CODIGO'])}</Codigo>
</CodigosBarras>
</ItemSolicitacao>
""")

    linhas.append("</ArrayOfItemSolicitacao>")

    return "\n".join(linhas)


# ==========================================
# HISTÓRICO
# ==========================================


def registrar_historico(
    ip_bri,
    rev_antiga,
    rev_nova,
    modelo,
    codigo,
    tipo,
    campo,
    antigo,
    novo,
    arquivo
):
    cursor.execute("""
    INSERT INTO historico_alteracoes (
        ip_bri,
        rev_antiga,
        rev_nova,
        modelo,
        codigo,
        tipo_alteracao,
        campo_alterado,
        valor_antigo,
        valor_novo,
        arquivo_pdf,
        data_hora
    )
    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        ip_bri,
        rev_antiga,
        rev_nova,
        modelo,
        codigo,
        tipo,
        campo,
        antigo,
        novo,
        arquivo,
        datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    ))

    commit_seguro()



def comparar_itens(
    ip_bri,
    rev_antiga,
    rev_nova,
    antigos,
    novos,
    arquivo
):
    antigos_dict = {
        r[2]: r for r in antigos
    }

    novos_dict = {
        r[2]: r for r in novos
    }

    for modelo in antigos_dict:
        if modelo not in novos_dict:
            antigo = antigos_dict[modelo]

            registrar_historico(
                ip_bri,
                rev_antiga,
                rev_nova,
                antigo[2],
                antigo[4],
                "ITEM_REMOVIDO",
                "",
                f"MARCA: {antigo[1]} | MODELO: {antigo[2]} | NOME: {antigo[3]} | CÓDIGO: {antigo[4]}",
                "",
                arquivo
            )

    for modelo in novos_dict:
        if modelo not in antigos_dict:
            novo = novos_dict[modelo]

            registrar_historico(
                ip_bri,
                rev_antiga,
                rev_nova,
                novo[2],
                novo[4],
                "ITEM_NOVO",
                "",
                "",
                f"MARCA: {novo[1]} | MODELO: {novo[2]} | NOME: {novo[3]} | CÓDIGO: {novo[4]}",
                arquivo
            )

    for modelo in novos_dict:
        if modelo in antigos_dict:
            antigo = antigos_dict[modelo]
            novo = novos_dict[modelo]

            campos = {
                "MARCA": (antigo[1], novo[1]),
                "NOME": (antigo[3], novo[3]),
                "CODIGO": (antigo[4], novo[4])
            }

            for campo in campos:
                antigo_valor, novo_valor = campos[campo]

                if str(antigo_valor) != str(novo_valor):
                    registrar_historico(
                        ip_bri,
                        rev_antiga,
                        rev_nova,
                        modelo,
                        novo[4],
                        "CAMPO_ALTERADO",
                        campo,
                        antigo_valor,
                        novo_valor,
                        arquivo
                    )


# ==========================================
# SALVAR / ATUALIZAR
# ==========================================


def garantir_estrutura_banco():
    """
    Fonte única de verdade para estrutura do banco.
    Chamada UMA VEZ na inicialização via atualizar_familias_certificados().
    NÃO chamar por transação individual — custo desnecessário.
    """
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS certificados (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        ip_bri TEXT UNIQUE,
        produto TEXT,
        ce_bri TEXT,
        rev INTEGER,
        data_emissao TEXT,
        arquivo_pdf TEXT,
        data_cadastro TEXT,
        data_atualizacao TEXT
    )
    """)

    cursor.execute("""
    CREATE TABLE IF NOT EXISTS itens (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        certificado_id INTEGER,
        ordem INTEGER,
        marca TEXT,
        modelo TEXT,
        nome TEXT,
        codigo TEXT
    )
    """)

    cursor.execute("""
    CREATE TABLE IF NOT EXISTS registros (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        cliente_base TEXT,
        fabrica TEXT,
        ce_bri TEXT,
        familia TEXT,
        registro TEXT,
        arquivo_excel TEXT,
        data_cadastro TEXT
    )
    """)

    commit_seguro()

    # Ajustes para bancos antigos (colunas que podem não existir)
    ajustes = [
        ("itens", "certificado_id", "INTEGER"),
        ("itens", "ordem", "INTEGER"),
        ("itens", "marca", "TEXT"),
        ("itens", "modelo", "TEXT"),
        ("itens", "nome", "TEXT"),
        ("itens", "codigo", "TEXT"),
        ("certificados", "produto", "TEXT"),
        ("certificados", "ce_bri", "TEXT"),
        ("certificados", "familia", "TEXT"),
        ("certificados", "rev", "INTEGER"),
        ("certificados", "data_emissao", "TEXT"),
        ("certificados", "arquivo_pdf", "TEXT"),
        ("certificados", "data_cadastro", "TEXT"),
        ("certificados", "data_atualizacao", "TEXT"),
        ("registros", "cliente_base", "TEXT"),
        ("registros", "ce_bri", "TEXT"),
        ("registros", "familia", "TEXT"),
        ("registros", "registro", "TEXT"),
        ("registros", "endereco_fabrica", "TEXT"),
        ("registros", "fabrica", "TEXT"),
        ("registros", "arquivo_excel", "TEXT"),
        ("registros", "data_cadastro", "TEXT"),
        ("sistema5_itens", "familia", "TEXT"),
        ("sistema5_itens", "item", "TEXT"),
        ("sistema5_itens", "modelo_ref_key", "TEXT"),
        ("itens", "modelo_ref_key", "TEXT"),
        ("ip_bri_familias", "ce_bri", "TEXT"),
        ("ip_bri_familias", "familia", "TEXT"),
        ("ip_bri_familias", "ip_bri", "TEXT"),
        ("ip_bri_familias", "observacao", "TEXT"),
        ("ip_bri_familias", "data_cadastro", "TEXT"),
        ("ip_bri_familias", "data_atualizacao", "TEXT"),
        ("textos_etiqueta", "tipo", "TEXT DEFAULT 'padrao'"),
    ]

    for tabela, coluna, tipo in ajustes:
        try:
            cursor.execute(f"ALTER TABLE {tabela} ADD COLUMN {coluna} {tipo}")
            commit_seguro()
        except Exception:
            pass

    try:
        cursor.execute("UPDATE registros SET cliente_base = 'BOLSA' WHERE cliente_base IS NULL OR cliente_base = ''")
        commit_seguro()
    except Exception:
        pass


def reparar_tabela_itens_se_necessario():
    """
    Verifica e repara a estrutura da tabela itens se necessário.
    Chamada UMA VEZ na inicialização. Nunca chamar por item inserido.
    """
    obrigatorias = {
        "id",
        "certificado_id",
        "ordem",
        "marca",
        "modelo",
        "nome",
        "codigo"
    }

    try:
        info = cursor.execute("PRAGMA table_info(itens)").fetchall()
        existentes = {linha[1] for linha in info}
    except Exception:
        existentes = set()

    if obrigatorias.issubset(existentes):
        return

    # Cria uma tabela nova correta e tenta preservar o que for possível
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS itens_corrigida (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        certificado_id INTEGER,
        ordem INTEGER,
        marca TEXT,
        modelo TEXT,
        nome TEXT,
        codigo TEXT
    )
    """)

    colunas_comuns = [c for c in ["id", "certificado_id", "ordem", "marca", "modelo", "nome", "codigo"] if c in existentes]

    if colunas_comuns:
        cols = ", ".join(colunas_comuns)
        try:
            cursor.execute(f"INSERT OR IGNORE INTO itens_corrigida ({cols}) SELECT {cols} FROM itens")
        except Exception:
            pass

    try:
        cursor.execute("DROP TABLE itens")
    except Exception:
        pass

    cursor.execute("ALTER TABLE itens_corrigida RENAME TO itens")
    commit_seguro()


def inserir_item_seguro(certificado_id, r):
    cursor.execute("""
    INSERT INTO itens (
        certificado_id,
        ordem,
        marca,
        modelo,
        nome,
        codigo
    )
    VALUES (?, ?, ?, ?, ?, ?)
    """, (
        certificado_id,
        r[0],
        r[1],
        r[2],
        r[3],
        r[4]
    ))


def salvar_ou_atualizar_certificado(
    dados_certificado,
    rows,
    nome_arquivo
):
    ip_bri = dados_certificado["ip_bri"]
    rev_nova = dados_certificado["rev"]

    if not ip_bri:
        return "erro", "IP-BRI não encontrado"

    existente = cursor.execute("""
    SELECT id, rev
    FROM certificados
    WHERE ip_bri = ?
    """, (ip_bri,)).fetchone()

    if not existente:
        cursor.execute("""
        INSERT INTO certificados (
            ip_bri,
            produto,
            ce_bri,
            familia,
            rev,
            data_emissao,
            arquivo_pdf,
            data_cadastro,
            data_atualizacao
        )
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            ip_bri,
            dados_certificado["produto"],
            dados_certificado["ce_bri"],
            dados_certificado.get("familia"),
            rev_nova,
            dados_certificado["data_emissao"],
            nome_arquivo,
            datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
            datetime.now().strftime("%d/%m/%Y %H:%M:%S")
        ))

        commit_seguro()

        certificado_id = cursor.lastrowid

        for r in rows:
            cursor.execute("""
            INSERT INTO itens (
                certificado_id,
                ordem,
                marca,
                modelo,
                nome,
                codigo
            )
            VALUES (?, ?, ?, ?, ?, ?)
            """, (
                certificado_id,
                r[0],
                r[1],
                r[2],
                r[3],
                r[4]
            ))

        commit_seguro()

        registrar_historico(
            ip_bri,
            None,
            rev_nova,
            "",
            "",
            "CERTIFICADO_NOVO",
            "",
            "",
            f"Novo certificado com {len(rows)} itens",
            nome_arquivo
        )

        return "novo", "Novo certificado salvo"

    certificado_id = existente[0]
    rev_antiga = int(existente[1] or 0)

    # Verifica se o certificado existe, mas ficou sem itens no banco.
    # Nesse caso, mesmo com REV igual ou menor, o sistema preenche os itens sem apagar dados úteis.
    qtd_itens_existentes = cursor.execute("""
    SELECT COUNT(*)
    FROM itens
    WHERE certificado_id = ?
    """, (certificado_id,)).fetchone()[0]

    if rev_nova <= rev_antiga and qtd_itens_existentes > 0:
        registrar_historico(
            ip_bri,
            rev_antiga,
            rev_nova,
            "",
            "",
            "REV_IGNORADA",
            "",
            f"REV banco: {rev_antiga}",
            f"REV enviada: {rev_nova}",
            nome_arquivo
        )

        return "ignorado", "REV menor ou igual. Banco não alterado."

    if rev_nova <= rev_antiga and qtd_itens_existentes == 0:
        cursor.execute("""
        UPDATE certificados
        SET
            produto = ?,
            ce_bri = ?,
            familia = ?,
            rev = ?,
            data_emissao = ?,
            arquivo_pdf = ?,
            data_atualizacao = ?
        WHERE id = ?
        """, (
            dados_certificado["produto"],
            dados_certificado["ce_bri"],
            dados_certificado.get("familia"),
            rev_nova,
            dados_certificado["data_emissao"],
            nome_arquivo,
            datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
            certificado_id
        ))

        for r in rows:
            inserir_item_seguro(certificado_id, r)

        commit_seguro()

        registrar_historico(
            ip_bri,
            rev_antiga,
            rev_nova,
            "",
            "",
            "ITENS_REINSERIDOS",
            "",
            "Certificado existia sem itens vinculados",
            f"{len(rows)} itens inseridos na REV {rev_nova}",
            nome_arquivo
        )

        return "corrigido", f"Certificado já existia, mas estava sem itens. {len(rows)} itens foram inseridos."

    antigos = cursor.execute("""
    SELECT
        ordem,
        marca,
        modelo,
        nome,
        codigo
    FROM itens
    WHERE certificado_id = ?
    """, (certificado_id,)).fetchall()

    comparar_itens(
        ip_bri,
        rev_antiga,
        rev_nova,
        antigos,
        rows,
        nome_arquivo
    )

    cursor.execute("""
    DELETE FROM itens
    WHERE certificado_id = ?
    """, (certificado_id,))

    cursor.execute("""
    UPDATE certificados
    SET
        produto = ?,
        ce_bri = ?,
        familia = ?,
        rev = ?,
        data_emissao = ?,
        arquivo_pdf = ?,
        data_atualizacao = ?
    WHERE id = ?
    """, (
        dados_certificado["produto"],
        dados_certificado["ce_bri"],
        dados_certificado.get("familia"),
        rev_nova,
        dados_certificado["data_emissao"],
        nome_arquivo,
        datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
        certificado_id
    ))

    for r in rows:
        inserir_item_seguro(certificado_id, r)

    commit_seguro()

    registrar_historico(
        ip_bri,
        rev_antiga,
        rev_nova,
        "",
        "",
        "CERTIFICADO_ATUALIZADO",
        "",
        f"REV {rev_antiga}",
        f"REV {rev_nova}",
        nome_arquivo
    )

    return "atualizado", f"Atualizado REV {rev_antiga} → {rev_nova}"


# ==========================================
# EXPORTAR
# ==========================================


@st.cache_data(ttl=120, show_spinner=False)
def exportar_todos_itens():
    return pd.read_sql_query("""
    SELECT
        i.marca AS marca,
        i.modelo AS modelo,
        i.nome AS nome,
        i.codigo AS codigo,
        c.ip_bri AS ip_bri,
        c.ce_bri AS ce_bri,
        r.registro AS registro,
        c.familia AS fam,
        r.fabrica AS fabrica,
        c.rev AS rev,
        c.produto AS produto,
        c.data_emissao AS data_emissao,
        i.ordem AS ordem
    FROM itens i
    INNER JOIN certificados c
    ON c.id = i.certificado_id
    LEFT JOIN registros r
    ON UPPER(r.ce_bri) = UPPER(c.ce_bri)
    AND r.familia = c.familia
    ORDER BY i.marca, i.modelo, c.ip_bri, i.ordem
    """, conn)


@st.cache_data(ttl=300, show_spinner=False)
def _ler_db_bytes():
    if not Path(DB_PATH).exists():
        return None
    with open(DB_PATH, "rb") as _f:
        return _f.read()


@st.cache_data(ttl=60, show_spinner=False)
def _listar_marcas_banco():
    return pd.read_sql_query("""
    SELECT DISTINCT marca FROM itens
    WHERE marca IS NOT NULL AND marca != ''
    ORDER BY marca
    """, conn)


@st.cache_data(ttl=60, show_spinner=False)
def _itens_por_marca(marca):
    return pd.read_sql_query("""
    SELECT
        i.marca AS marca,
        i.modelo AS modelo,
        i.nome AS nome,
        i.codigo AS codigo,
        c.ip_bri AS ip_bri,
        c.ce_bri AS ce_bri,
        r.registro AS registro,
        c.familia AS fam,
        r.fabrica AS fabrica,
        c.rev AS rev,
        c.produto AS produto,
        c.data_emissao AS data_emissao,
        i.ordem AS ordem
    FROM itens i
    INNER JOIN certificados c ON c.id = i.certificado_id
    LEFT JOIN registros r ON UPPER(r.ce_bri) = UPPER(c.ce_bri) AND r.familia = c.familia
    WHERE i.marca = ?
    ORDER BY i.modelo, c.ip_bri
    """, conn, params=(marca,))


@st.cache_data(ttl=30, show_spinner=False)
def _clientes_base_disponiveis_registros():
    return [r[0] for r in cursor.execute(
        "SELECT DISTINCT cliente_base FROM registros "
        "WHERE cliente_base IS NOT NULL AND cliente_base != '' ORDER BY cliente_base"
    ).fetchall()]


@st.cache_data(ttl=30, show_spinner=False)
def _familias_por_cliente_reg(cliente):
    return [r[0] for r in cursor.execute(
        "SELECT DISTINCT familia FROM registros "
        "WHERE UPPER(cliente_base) = UPPER(?) AND familia IS NOT NULL AND familia != '' ORDER BY familia",
        (cliente,)
    ).fetchall()]


@st.cache_data(ttl=30, show_spinner=False)
def _itens_registros_cliente_familia(cliente, familia):
    return cursor.execute(
        "SELECT id, cliente_base, fabrica, ce_bri, familia, registro, endereco_fabrica "
        "FROM registros WHERE UPPER(cliente_base) = UPPER(?) AND familia = ? ORDER BY fabrica, ce_bri",
        (cliente, familia)
    ).fetchall()


@st.cache_data(ttl=30, show_spinner=False)
def _bases_existentes_registros():
    return pd.read_sql_query("""
    SELECT DISTINCT cliente_base FROM registros
    WHERE cliente_base IS NOT NULL AND cliente_base != ''
    ORDER BY cliente_base
    """, conn)


@st.cache_data(ttl=30, show_spinner=False)
def _registros_por_base(base):
    return pd.read_sql_query("""
    SELECT cliente_base, fabrica, ce_bri, familia, registro, endereco_fabrica
    FROM registros WHERE cliente_base = ?
    ORDER BY fabrica, CAST(familia AS INTEGER)
    """, conn, params=(base,))


@st.cache_data(ttl=30, show_spinner=False)
def _bases_e_fabricas_para_editar():
    return pd.read_sql_query("""
    SELECT DISTINCT cliente_base FROM registros
    WHERE cliente_base IS NOT NULL AND cliente_base != ''
    ORDER BY cliente_base
    """, conn)


@st.cache_data(ttl=30, show_spinner=False)
def _fabricas_por_base_registros(base):
    return pd.read_sql_query("""
    SELECT fabrica, MAX(ce_bri) AS ce_bri, MAX(endereco_fabrica) AS endereco_fabrica
    FROM registros WHERE cliente_base = ?
    GROUP BY fabrica ORDER BY fabrica
    """, conn, params=(base,))


@st.cache_data(ttl=30, show_spinner=False)
def _bases_para_excluir_registros():
    return pd.read_sql_query("""
    SELECT DISTINCT cliente_base, COUNT(*) AS total_registros, COUNT(DISTINCT fabrica) AS total_fabricas
    FROM registros WHERE cliente_base IS NOT NULL AND cliente_base != ''
    GROUP BY cliente_base ORDER BY cliente_base
    """, conn)


@st.cache_data(ttl=30, show_spinner=False)
def _debug_nomes_sistema5():
    return pd.read_sql_query(
        "SELECT DISTINCT UPPER(TRIM(nome)) AS nome FROM sistema5_itens "
        "WHERE nome IS NOT NULL AND TRIM(nome)!='' ORDER BY nome LIMIT 30",
        conn
    )['nome'].tolist()


# ==========================================
# REGISTROS EXCEL
# ==========================================


def normalizar_familia(valor):
    if pd.isna(valor):
        return ""

    texto = str(valor).strip()

    if texto.endswith(".0"):
        texto = texto[:-2]

    numeros = re.findall(r"[0-9]+", texto)

    if numeros:
        return str(int(numeros[0]))

    return ""



def normalizar_registro(valor):
    if pd.isna(valor):
        return ""

    texto = str(valor).strip()

    if texto.endswith(".0"):
        texto = texto[:-2]

    return texto



def parece_registro(valor):
    texto = normalizar_registro(valor)

    if not texto:
        return False

    return bool(re.search(r"[0-9]+[ ]*/[ ]*[0-9]+", texto))



def extrair_ce_bri_da_aba(aba):
    match = re.search(
        r"CE-BRI-[A-Z0-9\-]+",
        str(aba),
        flags=re.IGNORECASE
    )

    if match:
        return match.group(0).upper()

    return None



def ler_registros_aba(excel_file, aba):
    bruto = pd.read_excel(
        excel_file,
        sheet_name=aba,
        header=None,
        dtype=object
    )

    registros = []

    for i, row in bruto.iterrows():
        valores = [str(v).strip().upper() for v in row.values]

        cols_familia = [
            idx for idx, valor in enumerate(valores)
            if "FAMILIA" in valor or "FAMÍLIA" in valor
        ]

        cols_registro = [
            idx for idx, valor in enumerate(valores)
            if "REGISTRO" in valor
        ]

        if not cols_familia or not cols_registro:
            continue

        for col_familia in cols_familia:
            registros_direita = [c for c in cols_registro if c > col_familia]

            if registros_direita:
                col_registro = registros_direita[0]
            else:
                col_registro = min(cols_registro, key=lambda c: abs(c - col_familia))

            for j in range(i + 1, len(bruto)):
                linha_atual = [str(v).strip().upper() for v in bruto.iloc[j].values]
                linha_texto = " ".join([v for v in linha_atual if v and v.lower() != "nan"])

                if ("FAMILIA" in linha_texto or "FAMÍLIA" in linha_texto) and "REGISTRO" in linha_texto:
                    break

                familia_raw = bruto.iat[j, col_familia] if col_familia < bruto.shape[1] else None
                registro_raw = bruto.iat[j, col_registro] if col_registro < bruto.shape[1] else None

                familia = normalizar_familia(familia_raw)
                registro = normalizar_registro(registro_raw)

                if familia and registro and parece_registro(registro):
                    registros.append({
                        "FAMILIA": familia,
                        "REGISTRO": registro,
                        "FABRICA": aba,
                        "CE_BRI": extrair_ce_bri_da_aba(aba)
                    })

    if not registros:
        for i, row in bruto.iterrows():
            for col in range(bruto.shape[1] - 1):
                familia = normalizar_familia(bruto.iat[i, col])
                registro = normalizar_registro(bruto.iat[i, col + 1])

                if familia and registro and parece_registro(registro):
                    registros.append({
                        "FAMILIA": familia,
                        "REGISTRO": registro,
                        "FABRICA": aba,
                        "CE_BRI": extrair_ce_bri_da_aba(aba)
                    })

    if not registros:
        return None

    dados = pd.DataFrame(registros)

    dados = dados.drop_duplicates(
        subset=["FAMILIA", "REGISTRO", "FABRICA", "CE_BRI"]
    )

    dados["FAMILIA_NUM"] = pd.to_numeric(dados["FAMILIA"], errors="coerce")
    dados = dados.sort_values(
        by=["FAMILIA_NUM", "REGISTRO"]
    ).drop(columns=["FAMILIA_NUM"])

    return dados



def salvar_registros_no_banco(banco_registros, arquivo_nome, cliente_base, enderecos_fabricas=None):
    if banco_registros is None or banco_registros.empty:
        return 0

    cliente_base = clean(cliente_base).upper()
    enderecos_fabricas = enderecos_fabricas or {}

    # Apaga somente os registros da base atual.
    # Exemplo: salvar BOLSA não apaga MOHNISH.
    cursor.execute("DELETE FROM registros WHERE UPPER(cliente_base) = UPPER(?)", (cliente_base,))

    total = 0

    for _, r in banco_registros.iterrows():
        fabrica = r.get("FABRICA", "")
        endereco = enderecos_fabricas.get(str(fabrica), "")

        cursor.execute("""
        INSERT INTO registros (
            cliente_base,
            fabrica,
            ce_bri,
            familia,
            registro,
            endereco_fabrica,
            arquivo_excel,
            data_cadastro
        )
        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            cliente_base,
            fabrica,
            r.get("CE_BRI", ""),
            str(r.get("FAMILIA", "")),
            r.get("REGISTRO", ""),
            endereco,
            arquivo_nome,
            datetime.now().strftime("%d/%m/%Y %H:%M:%S")
        ))
        total += 1

    commit_seguro()
    return total


def salvar_registros_mesclado(banco_registros, arquivo_nome, cliente_base, enderecos_fabricas_novas=None):
    """Mescla os registros do Excel com o que já existe no banco, SEM apagar
    nada (ao contrário de salvar_registros_no_banco, que substitui tudo da
    base). Fábricas que ainda não existem pra esse cliente são criadas
    normalmente, com o endereço informado no upload. Fábricas que JÁ
    existem mantêm o endereço que já está no sistema (o do formulário de
    upload é ignorado pra elas) e só recebem os registros (família/CE-BRI)
    que ainda não estavam cadastrados — os que já existem ficam como estão.
    Retorna um dict-resumo do que foi feito."""
    if banco_registros is None or banco_registros.empty:
        return {"fabricas_novas": [], "fabricas_existentes": [], "novos_registros": 0, "mantidos": 0}

    cliente_base = clean(cliente_base).upper()
    enderecos_fabricas_novas = enderecos_fabricas_novas or {}

    # Snapshot de quais fábricas já existiam ANTES deste upload -- fixo,
    # pra cada fábrica cair em só uma categoria no resumo mesmo que ganhe
    # registros novos ao longo do laço abaixo.
    _fabricas_originais = {
        r[0] for r in cursor.execute(
            "SELECT DISTINCT fabrica FROM registros WHERE UPPER(cliente_base) = UPPER(?)",
            (cliente_base,)
        ).fetchall()
    }

    _resumo = {"fabricas_novas": set(), "fabricas_existentes": set(), "novos_registros": 0, "mantidos": 0}

    for _, r in banco_registros.iterrows():
        fabrica = str(r.get("FABRICA", ""))
        familia = str(r.get("FAMILIA", ""))
        ce_bri = str(r.get("CE_BRI", "") or "")
        registro_valor = r.get("REGISTRO", "")

        if fabrica in _fabricas_originais:
            _end_row = cursor.execute(
                """SELECT endereco_fabrica FROM registros
                   WHERE UPPER(cliente_base) = UPPER(?) AND fabrica = ?
                   AND endereco_fabrica IS NOT NULL AND endereco_fabrica != '' LIMIT 1""",
                (cliente_base, fabrica)
            ).fetchone()
            endereco = _end_row[0] if _end_row else ""
            _resumo["fabricas_existentes"].add(fabrica)
        else:
            endereco = enderecos_fabricas_novas.get(fabrica, "")
            _resumo["fabricas_novas"].add(fabrica)

        _ja_tem = cursor.execute(
            """SELECT id FROM registros
               WHERE UPPER(cliente_base) = UPPER(?) AND fabrica = ?
               AND familia = ? AND IFNULL(ce_bri, '') = ?""",
            (cliente_base, fabrica, familia, ce_bri)
        ).fetchone()

        if _ja_tem:
            _resumo["mantidos"] += 1
            continue

        cursor.execute("""
        INSERT INTO registros (
            cliente_base, fabrica, ce_bri, familia, registro,
            endereco_fabrica, arquivo_excel, data_cadastro
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            cliente_base, fabrica, ce_bri, familia, registro_valor,
            endereco, arquivo_nome, datetime.now().strftime("%d/%m/%Y %H:%M:%S")
        ))
        _resumo["novos_registros"] += 1

    commit_seguro()
    _resumo["fabricas_novas"] = sorted(_resumo["fabricas_novas"])
    _resumo["fabricas_existentes"] = sorted(_resumo["fabricas_existentes"])
    return _resumo


@st.cache_data(ttl=120, show_spinner=False)
def exportar_registros_banco():
    return pd.read_sql_query("""
    SELECT
        cliente_base,
        fabrica,
        ce_bri,
        familia,
        registro,
        endereco_fabrica,
        arquivo_excel,
        data_cadastro
    FROM registros
    ORDER BY cliente_base, fabrica, CAST(familia AS INTEGER), registro
    """, conn)



@st.cache_data(ttl=60, show_spinner=False)
def buscar_registro_por_certificado(ce_bri, familia):
    if not ce_bri or not familia:
        return pd.DataFrame()

    return pd.read_sql_query("""
    SELECT
        fabrica,
        ce_bri,
        familia,
        registro,
        endereco_fabrica,
        arquivo_excel,
        data_cadastro
    FROM registros
    WHERE UPPER(ce_bri) = UPPER(?)
    AND familia = ?
    ORDER BY fabrica, familia, registro
    """, conn, params=(ce_bri, str(int(familia))))


def gerar_backup_geral_zip():
    buffer = BytesIO()

    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as zipf:
        data_hora = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")

        if Path(DB_PATH).exists():
            zipf.write(DB_PATH, f"backup_db/certificados_{data_hora}.db")

        try:
            banco_completo = exportar_todos_itens()
            zipf.writestr(
                f"csv/banco_completo_{data_hora}.csv",
                banco_completo.to_csv(index=False, sep=";").encode("ISO-8859-1", errors="replace")
            )
        except Exception:
            pass

        try:
            registros = exportar_registros_banco()
            zipf.writestr(
                f"csv/registros_{data_hora}.csv",
                registros.to_csv(index=False, sep=";").encode("ISO-8859-1", errors="replace")
            )
        except Exception:
            pass

        try:
            certificados = pd.read_sql_query("SELECT * FROM certificados ORDER BY ip_bri", conn)
            zipf.writestr(
                f"csv/certificados_{data_hora}.csv",
                certificados.to_csv(index=False, sep=";").encode("ISO-8859-1", errors="replace")
            )
        except Exception:
            pass

        try:
            itens = pd.read_sql_query("SELECT * FROM itens ORDER BY certificado_id, ordem", conn)
            zipf.writestr(
                f"csv/itens_puros_{data_hora}.csv",
                itens.to_csv(index=False, sep=";").encode("ISO-8859-1", errors="replace")
            )
        except Exception:
            pass

        try:
            historico = pd.read_sql_query("SELECT * FROM historico_alteracoes ORDER BY id DESC", conn)
            zipf.writestr(
                f"csv/historico_{data_hora}.csv",
                historico.to_csv(index=False, sep=";").encode("ISO-8859-1", errors="replace")
            )
        except Exception:
            pass

        try:
            resumo = f"""BACKUP GERAL C XML BR ENGINE
Gerado em: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}

Arquivos incluídos:
- certificados.db
- banco_completo.csv
- registros.csv
- certificados.csv
- itens_puros.csv
- historico.csv
"""
            zipf.writestr("LEIA-ME.txt", resumo.encode("ISO-8859-1", errors="replace"))
        except Exception:
            pass

    buffer.seek(0)
    return buffer



def aviso_backup_diario():
    try:
        hora_sp = datetime.now(ZoneInfo("America/Sao_Paulo")).hour
        if hora_sp >= 18:
            st.sidebar.warning("⚠️ Fim do dia: gere o backup geral (botão abaixo) e guarde o arquivo em local seguro.")
    except Exception:
        pass



@st.cache_data(ttl=10, show_spinner=False)
def metricas_banco():
    """Métricas gerais do banco — cached 10s para evitar 12 queries COUNT redundantes."""
    try:
        total_certs   = cursor.execute("SELECT COUNT(*) FROM certificados").fetchone()[0]
        total_itens   = cursor.execute("SELECT COUNT(*) FROM itens").fetchone()[0]
        total_marcas  = cursor.execute("SELECT COUNT(DISTINCT marca) FROM itens WHERE marca IS NOT NULL AND marca != ''").fetchone()[0]
        total_regs    = cursor.execute("SELECT COUNT(*) FROM registros").fetchone()[0]
        total_s5      = cursor.execute("SELECT COUNT(*) FROM sistema5_itens").fetchone()[0]
        ultimo_cert   = cursor.execute("SELECT ip_bri FROM certificados ORDER BY id DESC LIMIT 1").fetchone()
        return {
            "total_certs":  total_certs,
            "total_itens":  total_itens,
            "total_marcas": total_marcas,
            "total_regs":   total_regs,
            "total_s5":     total_s5,
            "ultimo_cert":  ultimo_cert[0] if ultimo_cert else "—",
        }
    except Exception:
        return {}


def atualizar_familias_certificados():
    """
    Executada UMA VEZ na inicialização.
    Centraliza: estrutura do banco, reparo da tabela itens, famílias faltantes
    e normalização de IPs de processo.
    """
    try:
        garantir_estrutura_banco()
    except Exception:
        pass

    try:
        reparar_tabela_itens_se_necessario()
    except Exception:
        pass

    try:
        certificados = cursor.execute("SELECT id, ip_bri FROM certificados").fetchall()
        for cert_id, ip_bri_atual in certificados:
            fam = extrair_familia_ip_bri(ip_bri_atual)
            if fam:
                cursor.execute("UPDATE certificados SET familia = ? WHERE id = ?", (fam, cert_id))
        commit_seguro()
    except Exception:
        pass

    # Normaliza IPs de processo salvos com espaço (IP 0852-26 → IP-0852-26)
    try:
        ips_antigos = cursor.execute(
            "SELECT id, ip_processo FROM sistema5_arquivos WHERE ip_processo LIKE 'IP %'"
        ).fetchall()
        for arq_id, ip_old in ips_antigos:
            ip_new = normalizar_ip_processo(ip_old)
            if ip_new != ip_old:
                cursor.execute(
                    "UPDATE sistema5_arquivos SET ip_processo = ? WHERE id = ?",
                    (ip_new, arq_id)
                )
        if ips_antigos:
            commit_seguro()
    except Exception:
        pass


atualizar_familias_certificados()

# ==========================================
# PREENCHIMENTO DE CONFIRMAÇÃO
# ==========================================


def cor_rgb(cell):
    try:
        fill = cell.fill
        if fill is None or fill.fill_type is None:
            return None

        color = fill.fgColor

        if color is None:
            return None

        rgb = color.rgb

        if not rgb:
            return None

        rgb = str(rgb).replace("#", "")

        if len(rgb) == 8:
            rgb = rgb[2:]

        if len(rgb) != 6:
            return None

        return tuple(int(rgb[i:i+2], 16) for i in (0, 2, 4))
    except Exception:
        return None



def eh_amarelo(cell):
    rgb = cor_rgb(cell)
    if not rgb:
        return False

    r, g, b = rgb

    # Amarelo comum/forte: FFEB00, FFFF00, FFE699, etc.
    if r >= 170 and g >= 140 and b <= 170:
        return True

    # Amarelo claro de templates
    if r >= 220 and g >= 200 and b <= 190:
        return True

    return False


def eh_verde(cell):
    rgb = cor_rgb(cell)
    if not rgb:
        return False

    r, g, b = rgb

    # Verde forte/claro: 92D050, 70AD47, A9D18E, etc.
    if g >= 110 and g >= r and g >= b and r <= 210:
        return True

    # Verde bem claro usado em alguns templates
    if g >= 170 and r <= 220 and b <= 220 and g > r - 10:
        return True

    return False


def eh_azul(cell):
    rgb = cor_rgb(cell)
    if not rgb:
        return False

    r, g, b = rgb
    return b >= 120 and b > r and b >= g



def normalizar_cabecalho(valor):
    texto = clean(valor).upper()
    texto = texto.replace("CÓDIGO", "CODIGO")
    texto = texto.replace("COD.", "CODIGO")
    texto = texto.replace("CÓD.", "CODIGO")
    texto = texto.replace("IP DO PROCESSO", "IP_PROCESSO")
    texto = texto.replace("IP_PROCESSO", "IP_PROCESSO")
    texto = texto.replace("IP-PROCESSO", "IP_PROCESSO")
    texto = texto.replace("IP PROCESSO", "IP_PROCESSO")
    texto = texto.replace("IP-BRI", "IP_BRI")
    texto = texto.replace("CE-BRI", "CE_BRI")
    texto = texto.replace("ENDEREÇO", "ENDERECO")
    texto = texto.replace("END.", "ENDERECO")
    texto = texto.replace("ENDERECO_DA_FABRICA", "ENDERECO")
    texto = texto.replace("ENDEREÇO_DA_FABRICA", "ENDERECO")
    texto = texto.replace("ENDERECO_FABRICA", "ENDERECO")
    texto = texto.replace("ENDEREÇO_FABRICA", "ENDERECO")
    texto = texto.replace(" ", "_")
    texto = texto.replace("ENDERECO_DA_FABRICA", "ENDERECO")
    texto = texto.replace("ENDERECO_FABRICA", "ENDERECO")
    return texto



def buscar_candidatos_confirmacao(valor_ref):
    """Envoltório: inclui o 'Filtro rigoroso' na chave do cache (ver buscar_item_sistema5_confirmacao)."""
    return _buscar_candidatos_confirmacao_cache(
        valor_ref, bool(st.session_state.get("filtro_referencia_rigoroso", False))
    )


@st.cache_data(ttl=60, show_spinner=False)
def _buscar_candidatos_confirmacao_cache(valor_ref, filtro_rig=False):
    """
    Retorna TODOS os candidatos únicos para uma referência.
    Se houver mais de 1 modelo distinto, o usuário precisa escolher.
    """
    ref = clean(valor_ref)
    if not ref:
        return []

    todos_candidatos = []

    # ---- Busca no Sistema 5 via função completa (já enriquece IP_BRI e REGISTRO) ----
    try:
        ref_key = referencia_chave_exata(ref)
        ref_sem_zero = ref.lstrip("0") or ref

        s5_result = pd.read_sql_query("""
        SELECT DISTINCT
            marca AS MARCA, modelo AS MODELO, nome AS NOME,
            codigo AS CODIGO, ip_processo AS IP_PROCESSO,
            ce_bri AS CE_BRI, NULL AS REGISTRO,
            endereco_fabrica AS ENDERECO,
            fabrica AS FABRICA, tipo_processo AS TIPO_PROCESSO,
            data_processo AS DATA_PROCESSO,
            familia AS FAMILIA, arquivo_nome AS ARQUIVO_ORIGEM,
            id AS ID_SISTEMA5
        FROM sistema5_itens
        WHERE (modelo_ref_key = ?
           OR UPPER(modelo) LIKE UPPER(?)
           OR UPPER(modelo) LIKE UPPER(?))
          AND UPPER(COALESCE(familia,'')) NOT LIKE '%DESCONSIDER%'
        ORDER BY COALESCE(
            data_processo,
            substr(data_upload,7,4) || '-' || substr(data_upload,4,2) || '-' || substr(data_upload,1,2),
            '1900-01-01'
        ) DESC, id DESC
        LIMIT 50
        """, conn, params=(ref_key, f"{ref}%", f"{ref_sem_zero}%"))

        if not s5_result.empty:
            s5_result = filtrar_resultado_por_referencia_exata(s5_result, ref)
            s5_result = s5_result.drop_duplicates(subset=["MODELO", "MARCA"])

            # Enriquecer cada candidato do S5 com IP_BRI e REGISTRO corretos
            for _, row in s5_result.iterrows():
                item = row.to_dict()
                ce_bri = clean(item.get("CE_BRI"))
                familia = clean(item.get("FAMILIA"))

                # IP_BRI: busca certificado oficial, senão usa família
                if ce_bri and familia:
                    oficial = cursor.execute("""
                    SELECT ip_bri FROM certificados
                    WHERE UPPER(ce_bri) = UPPER(?) AND familia = ?
                    ORDER BY rev DESC LIMIT 1
                    """, (ce_bri, familia)).fetchone()
                    if oficial:
                        item["IP_BRI"] = oficial[0]
                    else:
                        ip_manual = buscar_ip_bri_manual_familia(ce_bri, familia)
                        item["IP_BRI"] = ip_manual if ip_manual else familia

                # REGISTRO: busca na tabela registros pelo CE-BRI + família
                if ce_bri and familia:
                    reg = cursor.execute("""
                    SELECT registro FROM registros
                    WHERE UPPER(ce_bri) = UPPER(?) AND familia = ?
                    ORDER BY id DESC LIMIT 1
                    """, (ce_bri, familia)).fetchone()
                    if reg:
                        item["REGISTRO"] = reg[0]

                todos_candidatos.append(item)
    except Exception:
        pass

    # ---- Busca nos certificados ----
    try:
        ref_key = referencia_chave_exata(ref)

        cert_result = pd.read_sql_query("""
        SELECT
            i.marca AS MARCA, i.modelo AS MODELO, i.nome AS NOME,
            i.codigo AS CODIGO, c.ip_bri AS IP_BRI,
            c.ce_bri AS CE_BRI, r.registro AS REGISTRO,
            r.endereco_fabrica AS ENDERECO
        FROM itens i
        INNER JOIN certificados c ON c.id = i.certificado_id
        LEFT JOIN registros r
            ON UPPER(r.ce_bri) = UPPER(c.ce_bri)
            AND r.familia = c.familia
        WHERE i.modelo_ref_key = ?
           OR UPPER(i.modelo) LIKE UPPER(?)
        ORDER BY c.rev DESC, c.ip_bri DESC
        LIMIT 50
        """, conn, params=(ref_key, f"{ref}%"))

        if not cert_result.empty:
            cert_result = filtrar_resultado_por_referencia_exata(cert_result, ref)
            cert_result = cert_result.drop_duplicates(subset=["MODELO", "MARCA"])
            todos_candidatos.extend(cert_result.to_dict("records"))
    except Exception:
        pass

    # Deduplica por (modelo, marca) — mesma marca + mesmo modelo é o mesmo item
    vistos = set()
    unicos = []
    for c in todos_candidatos:
        modelo = str(c.get("MODELO", "")).strip().upper()
        marca  = str(c.get("MARCA",  "")).strip().upper()
        chave  = (modelo, marca)
        if modelo and chave not in vistos:
            vistos.add(chave)
            unicos.append(c)

    # Só há conflito real se os modelos COMPLETOS são diferentes
    if len(unicos) <= 1:
        return unicos

    modelos_distintos = set(str(c.get("MODELO","")).strip().upper() for c in unicos)
    if len(modelos_distintos) <= 1:
        return [unicos[0]]

    # ---- Colapsa variantes textuais do mesmo item ----
    # O que define o item é a "palavra-núcleo": a primeira palavra depois de
    # "BRINQUEDO" que não seja um termo genérico de embalagem/quantidade
    # (CONJUNTO, KIT, etc). Adjetivos ao redor (DE PLÁSTICO, DE METAL, C/ PILHA)
    # não contam. Se o núcleo é igual, é o mesmo item -> mantém só o primeiro
    # (a lista já vem ordenada pela prioridade padrão: Sistema 5 mais recente
    # primeiro, depois certificados por revisão).
    _PALAVRAS_GENERICAS = {
        "BRINQUEDO", "CONJUNTO", "KIT", "SET", "PACOTE", "MINI", "MODELO",
        "GRANDE", "PEQUENO", "MEDIO", "SORTIDO", "SORTIDOS",
    }

    def _nucleo_modelo(modelo_txt):
        palavras = re.findall(r'[A-ZÀ-Ü0-9]+', modelo_txt.upper())
        for p in palavras:
            if p in _PALAVRAS_GENERICAS or p.isdigit():
                continue
            return p
        return None

    # Colapsa variantes do mesmo item só quando marca E núcleo são iguais.
    # Marcas diferentes nunca são colapsadas — cada uma precisa ser apresentada ao usuário.
    _colapsados = []
    for cand in unicos:
        _nucleo_atual = _nucleo_modelo(str(cand.get("MODELO", "")))
        _marca_atual  = str(cand.get("MARCA", "")).strip().upper()
        _eh_variante  = False
        if _nucleo_atual:
            for existente in _colapsados:
                _nucleo_existente = _nucleo_modelo(str(existente.get("MODELO", "")))
                _marca_existente  = str(existente.get("MARCA", "")).strip().upper()
                if (_nucleo_existente and _nucleo_atual == _nucleo_existente
                        and _marca_atual == _marca_existente):
                    _eh_variante = True
                    break
        if not _eh_variante:
            _colapsados.append(cand)

    return _colapsados


def buscar_item_confirmacao(valor_ref, _debug_ref=None):
    ref = clean(valor_ref)
    if not ref:
        return None

    item_s5 = buscar_item_sistema5_confirmacao(ref, _debug_ref=_debug_ref)
    if item_s5:
        return item_s5

    ref_key = referencia_chave_exata(ref)

    resultado = pd.read_sql_query("""
    SELECT
        i.marca AS MARCA,
        i.modelo AS MODELO,
        i.nome AS NOME,
        i.codigo AS CODIGO,
        c.ip_bri AS IP_BRI,
        c.ce_bri AS CE_BRI,
        r.registro AS REGISTRO,
        r.endereco_fabrica AS ENDERECO
    FROM itens i
    INNER JOIN certificados c
    ON c.id = i.certificado_id
    LEFT JOIN registros r
    ON UPPER(r.ce_bri) = UPPER(c.ce_bri)
    AND r.familia = c.familia
    WHERE i.modelo_ref_key = ?
    ORDER BY c.rev DESC, c.ip_bri DESC
    LIMIT 10
    """, conn, params=(ref_key,))

    # Valida que o modelo encontrado realmente corresponde à referência
    if not resultado.empty:
        resultado = filtrar_resultado_por_referencia_exata(resultado, ref)

    if resultado.empty:
        candidatos = pd.read_sql_query("""
        SELECT
            i.marca AS MARCA,
            i.modelo AS MODELO,
            i.nome AS NOME,
            i.codigo AS CODIGO,
            c.ip_bri AS IP_BRI,
            c.ce_bri AS CE_BRI,
            r.registro AS REGISTRO,
            r.endereco_fabrica AS ENDERECO
        FROM itens i
        INNER JOIN certificados c
        ON c.id = i.certificado_id
        LEFT JOIN registros r
        ON UPPER(r.ce_bri) = UPPER(c.ce_bri)
        AND r.familia = c.familia
        WHERE UPPER(i.modelo) LIKE UPPER(?)
        ORDER BY c.rev DESC, c.ip_bri DESC
        LIMIT 100
        """, conn, params=(f"{ref}%",))
        resultado = filtrar_resultado_por_referencia_exata(candidatos, ref)

    if resultado.empty:
        return None

    return resultado.iloc[0].to_dict()


def descobrir_cabecalho_coluna(ws, row_idx, col_idx):
    # Primeiro procura cabeçalho azul acima da célula amarela
    for r in range(row_idx - 1, 0, -1):
        cell = ws.cell(r, col_idx)
        valor = clean(cell.value)

        if valor and (eh_azul(cell) or normalizar_cabecalho(valor) in ["MARCA", "MODELO", "NOME", "CODIGO", "IP_BRI", "CE_BRI", "REGISTRO", "ENDERECO", "FAMILIA", "ITEM", "TIPO_PROCESSO", "DATA_PROCESSO", "ARQUIVO_ORIGEM", "IP_PROCESSO"]):
            return normalizar_cabecalho(valor)

    # Plano B: procura qualquer texto de cabeçalho acima
    for r in range(row_idx - 1, 0, -1):
        valor = clean(ws.cell(r, col_idx).value)
        cab = normalizar_cabecalho(valor)

        if cab in ["MARCA", "MODELO", "NOME", "CODIGO", "IP_BRI", "CE_BRI", "REGISTRO", "ENDERECO", "FAMILIA", "ITEM", "TIPO_PROCESSO", "DATA_PROCESSO", "ARQUIVO_ORIGEM", "IP_PROCESSO"]:
            return cab

    return ""



def _limpar_excel_imagens(uploaded_file):
    """
    Remove arquivos de imagem E drawings problemáticos do Excel (ZIP).
    Também limpa referências a esses arquivos nos XMLs de relacionamento.
    Cobre:
      - imagens com extensão problemática (.mpo, .emf, .wmf)
      - drawings com XML inválido para o openpyxl (ex: valor fora de range no fill)
    """
    try:
        uploaded_file.seek(0)
    except Exception:
        pass

    data = uploaded_file.read()
    import zipfile as _zf
    import re as _re

    buf_limpo = BytesIO()
    extensoes_imagem = {".mpo", ".emf", ".wmf", ".jpeg", ".jpg", ".png", ".gif", ".bmp", ".tiff"}
    arquivos_removidos = set()

    with _zf.ZipFile(BytesIO(data), "r") as zin:
        nomes = {i.filename for i in zin.infolist()}

        # 1ª passagem: identifica quais arquivos remover
        for item in zin.infolist():
            nome_lower = item.filename.lower()
            ext = "." + nome_lower.rsplit(".", 1)[-1] if "." in nome_lower else ""

            # Remove imagens e drawings (drawings têm XML inválido com frequência)
            if ext in extensoes_imagem:
                arquivos_removidos.add(item.filename)
            elif "xl/drawings" in nome_lower and nome_lower.endswith(".xml"):
                arquivos_removidos.add(item.filename)

        # 2ª passagem: grava ZIP sem os arquivos removidos, corrigindo .rels
        with _zf.ZipFile(buf_limpo, "w", _zf.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename in arquivos_removidos:
                    continue

                conteudo = zin.read(item.filename)
                nome_lower = item.filename.lower()

                # Nos arquivos de relacionamento, remove <Relationship> que apontam
                # para arquivos removidos (evita que o openpyxl tente resolver a ref)
                if nome_lower.endswith(".rels"):
                    try:
                        texto = conteudo.decode("utf-8", errors="replace")
                        for arq_rem in arquivos_removidos:
                            nome_base = arq_rem.split("/")[-1]
                            # Remove a linha <Relationship ... Target="...nomebase..." .../>
                            texto = _re.sub(
                                rf'<Relationship\s[^>]*["\'/]{_re.escape(nome_base)}["\'][^>]*/?>',
                                '',
                                texto,
                                flags=_re.IGNORECASE
                            )
                        conteudo = texto.encode("utf-8")
                    except Exception:
                        pass

                # No [Content_Types].xml remove Default/Override das extensões/arquivos
                # removidos — sem isso o openpyxl levanta KeyError('<ext>') ao abrir o ZIP
                elif nome_lower == "[content_types].xml":
                    try:
                        texto = conteudo.decode("utf-8", errors="replace")
                        extensoes_removidas = {
                            ("." + f.rsplit(".", 1)[-1]).lower()
                            for f in arquivos_removidos
                            if "." in f.rsplit("/", 1)[-1]
                        }
                        for ext_rem in extensoes_removidas:
                            ext_sem_ponto = _re.escape(ext_rem.lstrip("."))
                            texto = _re.sub(
                                rf'<Default\b[^>]*\bExtension=["\']?{ext_sem_ponto}["\']?[^>]*/?>',
                                '',
                                texto,
                                flags=_re.IGNORECASE
                            )
                        for arq_rem in arquivos_removidos:
                            nome_base = _re.escape(arq_rem.split("/")[-1])
                            texto = _re.sub(
                                rf'<Override\b[^>]*\bPartName=["\'][^"\']*{nome_base}["\'][^>]*/?>',
                                '',
                                texto,
                                flags=_re.IGNORECASE
                            )
                        conteudo = texto.encode("utf-8")
                    except Exception:
                        pass

                zout.writestr(item, conteudo)

    buf_limpo.seek(0)
    return buf_limpo


def preencher_excel_confirmacao(uploaded_file, escolhas_pre=None):
    """
    escolhas_pre: dict {ref -> item_dict} com escolhas manuais para referências ambíguas.
    """
    if escolhas_pre is None:
        escolhas_pre = {}

    # Tenta abrir normalmente primeiro
    try:
        uploaded_file.seek(0)
    except Exception:
        pass

    wb = None
    _exc_final = None

    # Tentativa 1: abertura normal
    try:
        uploaded_file.seek(0)
        wb = load_workbook(uploaded_file)
    except Exception as _e1:
        _exc_final = _e1

    # Tentativa 2: limpa imagens problemáticas do ZIP (mpo/emf/wmf)
    if wb is None:
        try:
            wb = load_workbook(_limpar_excel_imagens(uploaded_file))
        except Exception as _e2:
            _exc_final = _e2

    # Tentativa 3: read_only=True (parser alternativo, mais tolerante a XML inválido)
    if wb is None:
        try:
            uploaded_file.seek(0)
            wb = load_workbook(uploaded_file, read_only=True, data_only=True)
        except Exception as _e3:
            _exc_final = _e3

    # Tentativa 4: repassa pelo LibreOffice (re-salva como XLSX limpo) e abre novamente
    if wb is None:
        try:
            import tempfile as _tmp_conf, subprocess as _sub_conf, glob as _glob_conf, os as _os_conf
            _soff = _localizar_soffice()
            _tdir = _tmp_conf.mkdtemp()
            _src = _os_conf.path.join(_tdir, "entrada.xlsx")
            uploaded_file.seek(0)
            with open(_src, "wb") as _f:
                _f.write(uploaded_file.read())
            _matar_processos_libreoffice()  # limpa instâncias residuais antes
            _sub_conf.run(
                [_soff, "--headless", "--convert-to", "xlsx", "--outdir", _tdir, _src,
                 f"-env:UserInstallation=file://{_tdir}/lo"],
                capture_output=True, timeout=120
            )
            _matar_processos_libreoffice()  # libera o processo após a conversão
            _convertidos = _glob_conf.glob(_os_conf.path.join(_tdir, "*.xlsx"))
            _convertido = next((x for x in _convertidos if "entrada" in x), None) or (_convertidos[0] if _convertidos else None)
            if _convertido:
                wb = load_workbook(_convertido)
        except Exception as _e4:
            _matar_processos_libreoffice()  # garante limpeza mesmo em erro
            _exc_final = _e4

    if wb is None:
        raise Exception(f"Não foi possível abrir o Excel após 4 tentativas. Último erro: {_exc_final}")

    preenchidos = 0
    nao_encontrados = []
    alertas_blocos = []  # itens com BLOCOS DE MONTAR sem qtd de peças

    diagnostico = {
        "referencias_verdes_lidas": 0,
        "linhas_com_referencia": 0,
        "itens_encontrados": 0,
        "celulas_amarelas_detectadas": 0,
        "campos_reconhecidos": 0
    }

    campos_validos = ["MARCA", "MODELO", "NOME", "CODIGO", "IP_BRI", "CE_BRI", "REGISTRO", "ENDERECO", "FAMILIA", "ITEM", "TIPO_PROCESSO", "DATA_PROCESSO", "ARQUIVO_ORIGEM", "IP_PROCESSO"]

    for ws in wb.worksheets:
        for row in ws.iter_rows():
            refs = []

            # REGRA OFICIAL:
            # Qualquer célula verde da linha é considerada referência.
            for cell in row:
                if eh_verde(cell) and clean(cell.value):
                    val = ler_valor_celula_preservando_zeros(cell)
                    if val:
                        refs.append(val)

            if not refs:
                continue

            diagnostico["linhas_com_referencia"] += 1
            diagnostico["referencias_verdes_lidas"] += len(refs)

            item = None

            for ref in refs:
                # Usa escolha manual se o usuário desambiguou
                if ref in escolhas_pre:
                    item = escolhas_pre[ref]
                else:
                    item = buscar_item_confirmacao(ref)
                if item:
                    break

            if not item:
                nao_encontrados.extend(refs)
                continue

            diagnostico["itens_encontrados"] += 1

            for cell in row:
                if not eh_amarelo(cell):
                    continue

                diagnostico["celulas_amarelas_detectadas"] += 1

                campo = descobrir_cabecalho_coluna(ws, cell.row, cell.column)

                if campo not in campos_validos:
                    continue

                diagnostico["campos_reconhecidos"] += 1

                valor = item.get(campo)

                if valor is None:
                    continue

                valor = str(valor).strip()

                if valor == "" or valor.lower() == "nan":
                    continue

                if campo == "CODIGO":
                    cell.number_format = "@"
                    cell.value = str(valor)
                elif campo == "NOME":
                    cell.value = limitar_nome(valor)
                    # Alerta: BLOCOS DE MONTAR sem quantidade de peças
                    import re as _re_bloco
                    _nome_up = valor.upper()
                    if 'BLOCO' in _nome_up:
                        _tem_qtd = bool(_re_bloco.search(
                            r'C/\s*\d+\s*PÇS|C/\s*\d+\s*PCS|\d+\s*PEÇAS|\d+\s*PARTES',
                            _nome_up))
                        if not _tem_qtd:
                            alertas_blocos.append({
                                'ref': refs[0] if refs else '?',
                                'nome': valor
                            })
                else:
                    cell.value = valor

                preenchidos += 1

    output = BytesIO()
    wb.save(output)
    output.seek(0)

    st.session_state["diagnostico_confirmacao"] = diagnostico
    st.session_state["alertas_blocos_confirmacao"] = alertas_blocos

    return output, preenchidos, nao_encontrados

def atualizar_endereco_fabrica_existente(cliente_base, fabrica, novo_endereco):
    cliente_base = clean(cliente_base).upper()
    fabrica = clean(fabrica)
    novo_endereco = clean(novo_endereco)

    cursor.execute("""
    UPDATE registros
    SET endereco_fabrica = ?
    WHERE UPPER(cliente_base) = UPPER(?)
    AND fabrica = ?
    """, (
        novo_endereco,
        cliente_base,
        fabrica
    ))

    commit_seguro()
    return cursor.rowcount


# ==========================================
# BIBLIOTECA DE SELOS "SEGURANÇA/REGISTRO" (base pro módulo de Geração de Etiquetas)
# ==========================================

_MAPA_VARIANTE_SELO = {
    "amarelo": "selo_amarelo",
    "pb": "selo_pb",
    "compacto_cor": "selo_compacto_cor",
    "compacto_pb": "selo_compacto_pb",
}


def salvar_variante_selo(cliente_base, fabrica, familia, variante, imagem_bytes, registro=None):
    """Salva UMA variante de selo (amarelo/pb/compacto_cor/compacto_pb) para a
    combinação Cliente+Fábrica+Família. Se a linha ainda não existe, cria; se já
    existe, atualiza só a variante enviada (preserva as outras). Se um registro
    for informado (lido por OCR), grava também."""
    cliente_base = clean(cliente_base).upper()
    fabrica = clean(fabrica)
    familia = clean(familia)

    coluna = _MAPA_VARIANTE_SELO.get(variante)
    if not coluna:
        raise ValueError(f"Variante inválida: {variante}")

    agora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")

    # Garante que a linha existe
    cursor.execute("""
    INSERT INTO selos_registro (cliente_base, fabrica, familia, data_cadastro, data_atualizacao)
    VALUES (?, ?, ?, ?, ?)
    ON CONFLICT(cliente_base, fabrica, familia) DO NOTHING
    """, (cliente_base, fabrica, familia, agora, agora))

    # Atualiza a variante enviada
    cursor.execute(f"""
    UPDATE selos_registro
    SET {coluna} = ?, data_atualizacao = ?
    WHERE cliente_base = ? AND fabrica = ? AND familia = ?
    """, (imagem_bytes, agora, cliente_base, fabrica, familia))

    # Grava o registro só se veio um valor e ainda não há um salvo
    if registro:
        cursor.execute("""
        UPDATE selos_registro
        SET registro = ?
        WHERE cliente_base = ? AND fabrica = ? AND familia = ?
          AND (registro IS NULL OR registro = '')
        """, (clean(registro), cliente_base, fabrica, familia))

    commit_seguro()


def atualizar_registro_selo(cliente_base, fabrica, familia, registro):
    """Atualiza manualmente o número de registro (caso o OCR erre)."""
    cliente_base = clean(cliente_base).upper()
    cursor.execute("""
    UPDATE selos_registro SET registro = ?
    WHERE cliente_base = ? AND fabrica = ? AND familia = ?
    """, (clean(registro), cliente_base, clean(fabrica), clean(familia)))
    commit_seguro()


@st.cache_data(ttl=30, show_spinner=False)
def listar_selos_registro():
    return pd.read_sql_query("""
    SELECT id, cliente_base, fabrica, familia, registro,
           (selo_amarelo IS NOT NULL) AS tem_amarelo,
           (selo_pb IS NOT NULL) AS tem_pb,
           (selo_compacto_cor IS NOT NULL) AS tem_compacto_cor,
           (selo_compacto_pb IS NOT NULL) AS tem_compacto_pb,
           data_cadastro, data_atualizacao
    FROM selos_registro
    ORDER BY cliente_base, fabrica, CAST(familia AS INTEGER)
    """, conn)


def buscar_variante_selo(cliente_base, fabrica, familia, variante):
    coluna = _MAPA_VARIANTE_SELO.get(variante)
    if not coluna:
        return None
    row = cursor.execute(f"""
    SELECT {coluna} FROM selos_registro
    WHERE UPPER(cliente_base) = UPPER(?) AND fabrica = ? AND familia = ?
    """, (clean(cliente_base).upper(), clean(fabrica), clean(familia))).fetchone()
    return row[0] if row and row[0] else None


def buscar_dados_selo(cliente_base, fabrica, familia):
    """Retorna o registro + quais variantes existem para essa combinação."""
    row = cursor.execute("""
    SELECT registro, selo_amarelo, selo_pb, selo_compacto_cor, selo_compacto_pb
    FROM selos_registro
    WHERE UPPER(cliente_base) = UPPER(?) AND fabrica = ? AND familia = ?
    """, (clean(cliente_base).upper(), clean(fabrica), clean(familia))).fetchone()
    if not row:
        return None
    return {
        "registro": row[0],
        "amarelo": row[1],
        "pb": row[2],
        "compacto_cor": row[3],
        "compacto_pb": row[4],
    }


def excluir_selo_registro(id_selo):
    cursor.execute("DELETE FROM selos_registro WHERE id = ?", (id_selo,))
    commit_seguro()
    return cursor.rowcount


# ---- Textos padrão de etiqueta (advertências, pilha, restritivos etc) ----

_NUM_EXTENSO = {
    0: "ZERO", 1: "UM", 2: "DOIS", 3: "TRÊS", 4: "QUATRO", 5: "CINCO",
    6: "SEIS", 7: "SETE", 8: "OITO", 9: "NOVE", 10: "DEZ", 11: "ONZE",
    12: "DOZE", 13: "TREZE", 14: "QUATORZE", 15: "QUINZE", 16: "DEZESSEIS",
    17: "DEZESSETE", 18: "DEZOITO",
}


def calcular_digito_ean13(doze_digitos):
    """Dígito verificador EAN-13 (cálculo exato do padrão GS1, não é palpite): soma dos dígitos das
    posições ímpares + 3 x soma das pares (posições 1 a 12); verificador = (10 - soma % 10) % 10.
    Ex.: 999966660481 -> 7. Devolve None se não forem exatamente 12 dígitos."""
    d = re.sub(r'\D', '', str(doze_digitos or ''))
    if len(d) != 12:
        return None
    soma = sum(int(x) for x in d[0::2]) + 3 * sum(int(x) for x in d[1::2])
    return str((10 - soma % 10) % 10)


def _eh_upca_valido(doze_digitos):
    """True se os 12 dígitos formam um UPC-A válido (o 12º é o verificador dos 11 primeiros)."""
    d = re.sub(r'\D', '', str(doze_digitos or ''))
    if len(d) != 12:
        return False
    soma = 3 * sum(int(x) for x in d[0:11:2]) + sum(int(x) for x in d[1:11:2])
    return str((10 - soma % 10) % 10) == d[11]


def descrever_codigo_barras(codigo):
    """Texto curto para a tela: se o código tem 12 dígitos, mostra o EAN-13 com o verificador calculado."""
    d = re.sub(r'\D', '', str(codigo or ''))
    if len(d) == 12:
        return f"{d} (12 dígitos → EAN-13 com verificador calculado: {d}{calcular_digito_ean13(d)})"
    return str(codigo or '(vazio)')


def gerar_codigo_barras_ean13(numero_13_digitos):
    """Gera a imagem PNG de um código de barras EAN-13 a partir dos 13 dígitos
    completos (como vêm no Excel). Retorna (png_bytes, aviso):
    - png_bytes: imagem do código de barras, ou None se falhar
    - aviso: mensagem de alerta se o dígito verificador não bater (possível erro
      de digitação no Excel), ou None se tudo certo."""
    import io as _io_bc
    numero = re.sub(r'\D', '', str(numero_13_digitos or ''))
    aviso_12 = None
    if len(numero) == 12:
        # Excel com 12 dígitos = EAN-13 sem o verificador: calcula o 13º dígito (cálculo exato do GS1,
        # sem chute) e avisa qual número foi usado, para conferir.
        _dv = calcular_digito_ean13(numero)
        aviso_12 = (f"ℹ️ Código com 12 dígitos ({numero}): dígito verificador EAN-13 calculado = {_dv} "
                    f"→ código usado na etiqueta: {numero}{_dv}.")
        if _eh_upca_valido(numero):
            aviso_12 += (" ⚠️ Atenção: esses 12 dígitos também formam um UPC-A válido; se o produto for UPC-A "
                         f"(e não EAN-13 sem verificador), o código certo seria 0{numero}.")
        numero = numero + _dv

    if len(numero) != 13:
        return None, f"Código de barras não tem 13 dígitos (tem {len(numero)}): {numero!r}"

    try:
        from barcode import EAN13
        from barcode.writer import ImageWriter, mm2px, pt2mm
        from PIL import Image as _PILImage, ImageDraw as _PILDraw, ImageFont as _PILFont
    except ImportError:
        return None, "Biblioteca de código de barras (python-barcode) não instalada."

    # Parâmetros do desenho — recalibrados a partir do arquivo codigo_de_barras.docx
    # (mesmo componente SmartCode, mas exibido bem maior: 260,25 x 108,95pt =
    # proporção 2,39:1 — mais "alto e estreito" do que a calibração anterior
    # de 2,07:1). Módulo mais alto pra bater essa proporção sem espremer.
    MODULE_WIDTH = 0.3   # mm por módulo
    MODULE_HEIGHT = 7.36 # mm de altura da barra "normal"
    QUIET_ZONE = 2.0     # mm de margem em branco de cada lado
    FONT_SIZE = 8         # pt
    TEXT_DISTANCE = 0.3  # mm entre a base da barra e o topo do texto (bem colado, como no SmartCode)
    GUARD_HEIGHT_FACTOR = 1.3  # barra de guarda nitidamente mais alta, ajustado a partir do print comparativo
    DPI = 300

    def _localizar_fonte_sem_zero_riscado():
        """A fonte padrão da lib (DejaVuSansMono) desenha o '0' com um risco
        no meio pra não confundir com 'O' — não é o padrão usado nas etiquetas.
        Usa a Arial do Windows (mesma fonte do resto da etiqueta), que não tem
        esse risco; se não achar, cai numa equivalente portátil."""
        import os as _osF
        candidatos = [
            r"C:\Windows\Fonts\arial.ttf",
            r"C:\Windows\Fonts\Arial.ttf",
            "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
        ]
        for c in candidatos:
            if _osF.path.exists(c):
                return c
        return None

    try:
        # EAN13 recebe 12 dígitos e calcula o verificador. Passamos os 12 primeiros
        # e conferimos se o 13º calculado bate com o que veio no Excel.
        # guardbar=True ativa as barras de guarda mais altas (esquerda/centro/direita),
        # no padrão visual de código de barras de verdade.
        writer = ImageWriter(mode="RGBA")
        ean = EAN13(numero[:12], writer=writer, guardbar=True)
        codigo_calculado = ean.ean  # dígitos puros (sem formatação)

        aviso = None
        if codigo_calculado != numero:
            aviso = (f"⚠️ Dígito verificador não confere: Excel='{numero}' | "
                     f"correto seria '{codigo_calculado}'. Verifique o número no Excel.")

        # 1) Gera só as barras (sem texto — o texto é desenhado manualmente
        # abaixo, dígito por dígito, pra cada um ficar sob seu grupo de 7
        # módulos, igual ao padrão real, em vez de um bloco só de texto colado).
        buffer_barras = _io_bc.BytesIO()
        ean.write(buffer_barras, options={
            'module_width': MODULE_WIDTH,
            'module_height': MODULE_HEIGHT,
            'quiet_zone': QUIET_ZONE,
            'font_size': FONT_SIZE,
            'text_distance': TEXT_DISTANCE,
            'write_text': False,
            'background': (255, 255, 255, 0),
            'guard_height_factor': GUARD_HEIGHT_FACTOR,
        })
        buffer_barras.seek(0)
        imagem = _PILImage.open(buffer_barras).convert("RGBA")

        # 2) Abre espaço embaixo pra caber o texto (a lib só reserva essa
        # altura sozinha quando write_text=True, que não usamos aqui) e o
        # tanto a mais que a barra de guarda ocupa além da margem padrão (1mm)
        altura_texto_mm = pt2mm(FONT_SIZE) + TEXT_DISTANCE
        altura_guarda_extra_mm = max(0.0, MODULE_HEIGHT * (GUARD_HEIGHT_FACTOR - 1) - 1.0)
        altura_extra_px = int(mm2px(altura_texto_mm + altura_guarda_extra_mm, DPI))
        tela = _PILImage.new("RGBA", (imagem.width, imagem.height + altura_extra_px), (255, 255, 255, 0))
        tela.paste(imagem, (0, 0))

        # 3) Desenha cada dígito centralizado no seu próprio grupo de 7 módulos
        # (estrutura padrão do EAN-13: guarda(3 módulos) + 6 dígitos×7 módulos
        # + guarda central(5) + 6 dígitos×7 módulos + guarda(3) = 95 módulos).
        desenho = _PILDraw.Draw(tela)
        caminho_fonte = _localizar_fonte_sem_zero_riscado() or writer.font_path
        fonte = _PILFont.truetype(caminho_fonte, int(mm2px(pt2mm(FONT_SIZE), DPI)))
        # anchor="ma": o ponto dado é o TOPO do texto (não a base) — assim o
        # texto sempre começa exatamente 'TEXT_DISTANCE' abaixo da barra, sem
        # depender de métrica de fonte (evita o texto subir e encostar na barra).
        topo_texto_mm = 1 + MODULE_HEIGHT + TEXT_DISTANCE  # 1mm = margem superior padrão da lib
        inicio_barras_mm = QUIET_ZONE

        def _desenhar_digito(caractere, centro_x_mm):
            desenho.text(
                (mm2px(centro_x_mm, DPI), mm2px(topo_texto_mm, DPI)),
                caractere, font=fonte, fill=(0, 0, 0, 255), anchor="ma"
            )

        _desenhar_digito(codigo_calculado[0], inicio_barras_mm - 4 * MODULE_WIDTH)
        x_grupo_esquerdo = inicio_barras_mm + 3 * MODULE_WIDTH
        for i in range(6):
            _desenhar_digito(codigo_calculado[1 + i], x_grupo_esquerdo + (i + 0.5) * 7 * MODULE_WIDTH)
        x_grupo_direito = inicio_barras_mm + (3 + 42 + 5) * MODULE_WIDTH
        for i in range(6):
            _desenhar_digito(codigo_calculado[7 + i], x_grupo_direito + (i + 0.5) * 7 * MODULE_WIDTH)

        buffer_final = _io_bc.BytesIO()
        tela.save(buffer_final, format="PNG")
        return buffer_final.getvalue(), (aviso or aviso_12)
    except Exception as e:
        return None, f"Erro ao gerar código de barras: {e}"


def formatar_quantidade(qtd_pecas):
    """Monta o texto de quantidade no padrão da etiqueta.
    - 1 peça  -> '1 Unidade'
    - >1 peça -> '1 Conjunto c/ 03 Peças' (peças com zero à esquerda)
    Retorna None se a quantidade for inválida."""
    try:
        n = int(qtd_pecas)
    except (ValueError, TypeError):
        return None
    if n <= 0:
        return None
    if n == 1:
        return "1 Unidade"
    return f"1 Conjunto c/ {n:02d} Peças"


def formatar_idade(numero, unidade):
    """Formata a idade no padrão da etiqueta.
    - Anos: número com zero à esquerda + extenso maiúsculo entre parênteses -> '03 (TRÊS) ANOS'
    - Meses: número com zero à esquerda, sem extenso -> '06 MESES'
    Retorna None se não conseguir montar."""
    try:
        n = int(numero)
    except (ValueError, TypeError):
        return None

    unidade = (unidade or "").strip().upper()
    num_fmt = f"{n:02d}"  # zero à esquerda

    if "MES" in unidade or "MÊS" in unidade:
        plural = "MESES" if n != 1 else "MÊS"
        return f"{num_fmt} {plural}"
    else:  # anos (default)
        extenso = _NUM_EXTENSO.get(n, str(n))
        plural = "ANOS" if n != 1 else "ANO"
        return f"{num_fmt} ({extenso}) {plural}"


def preencher_idade_no_texto(texto, idade_formatada):
    """Substitui o marcador {IDADE} pela idade formatada. Se não houver idade
    disponível, mantém o marcador visível pra você perceber que faltou preencher."""
    if not texto:
        return texto
    if idade_formatada:
        return texto.replace("{IDADE}", idade_formatada)
    return texto


def detectar_idade_do_nome(nome):
    """Detecta o INDICATIVO a partir do NOME do produto no Excel.
    Retorna dict: {'numero': int, 'unidade': 'ANOS'/'MESES', 'tipo': 'indicativo'}
    ou None se não achar."""
    if not nome:
        return None
    nome_upper = str(nome).upper()

    ind = re.search(r'INDICATIVO\s*\+?\s*(\d+)\s*(ANOS?|MESES?|M[ÊE]S)', nome_upper)
    if not ind:
        ind = re.search(r'\+\s*(\d+)\s*(ANOS?|MESES?|M[ÊE]S)', nome_upper)
    if ind:
        unidade = "MESES" if "MES" in ind.group(2) or "MÊS" in ind.group(2) else "ANOS"
        return {"numero": int(ind.group(1)), "unidade": unidade, "tipo": "indicativo"}

    return None


def detectar_restritivo_do_nome(nome):
    """Detecta o RESTRITIVO a partir do NOME do produto no Excel.
    Retorna dict: {'numero': int, 'unidade': 'ANOS'/'MESES', 'tipo': 'restritivo', 'grafia_estranha': bool}
    ou None se não houver RESTRITIVO no nome. Aceita a palavra escrita errado (ex.: 'RESTRTIVO -3ANOS')
    e, se o nome tem INDICATIVO, um '-3ANOS' solto depois dele; nesses casos 'grafia_estranha' = True
    (quem gera a etiqueta avisa, para corrigirem o Excel)."""
    if not nome:
        return None
    nome_upper = str(nome).upper()

    def _res(m, estranha):
        unidade = "MESES" if "MES" in m.group(2) or "MÊS" in m.group(2) else "ANOS"
        return {"numero": int(m.group(1)), "unidade": unidade, "tipo": "restritivo", "grafia_estranha": estranha}

    # Busca explícita: 'RESTRITIVO -3ANOS', 'RESTRITIVO -3 ANOS', 'RESTRIÇÃO -3ANOS'
    rest = re.search(r'RESTRIT\w*\s*-\s*(\d+)\s*(ANOS?|MESES?|M[ÊE]S)', nome_upper)
    if not rest:
        rest = re.search(r'RESTRI[ÇC][ÃA]O\s*-\s*(\d+)\s*(ANOS?|MESES?|M[ÊE]S)', nome_upper)
    if rest:
        return _res(rest, False)

    # Palavra escrita errado: começa com RESTR e traz '-N ANOS' (ex.: RESTRTIVO, RESTRTITIVO, RESTRTIVA)
    rest = re.search(r'RESTR[A-ZÇÃÕ]*\s*:?\s*[-–]\s*(\d+)\s*(ANOS?|MESES?|M[ÊE]S)', nome_upper)
    if rest:
        return _res(rest, True)

    # Sem a palavra, mas com INDICATIVO no nome: o '-N ANOS' que vem depois é o restritivo
    if 'INDICATIVO' in nome_upper:
        _depois = nome_upper[nome_upper.index('INDICATIVO'):]
        rest = re.search(r'[-–]\s*(\d+)\s*(ANOS?|MESES?|M[ÊE]S)', _depois)
        if rest:
            return _res(rest, True)

    return None


def aviso_restritivo_item(ref_curta, nome, rest_det, cfg, textos_por_chave, idade_fmt):
    """Avisos sobre o RESTRITIVO do item na hora de gerar a etiqueta (ou None):
    - grafia fora do padrão no Excel (ex.: RESTRTIVO) → entendeu, mas pede para corrigir;
    - nenhum restritivo no nome → a ATENÇÃO usaria o INDICATIVO no lugar: nunca em silêncio."""
    nome_up = str(nome or '').upper()
    if rest_det and rest_det.get('grafia_estranha'):
        return (f"⚠️ Item {ref_curta}: o restritivo está escrito fora do padrão no NOME do Excel; entendi como "
                f"-{rest_det['numero']} {rest_det['unidade']}. Corrija a palavra no Excel (RESTRITIVO -{rest_det['numero']}ANOS).")
    if not rest_det and 'SEM RESTRI' not in nome_up:
        _tit = (cfg.get('titulos_texto') or {}).get('ATENÇÃO')
        _cont = textos_por_chave.get((cfg.get('tipo'), 'ATENÇÃO', _tit)) if _tit else None
        if _cont and '{IDADE}' in _cont:
            return (f"⚠️ Item {ref_curta}: não achei o RESTRITIVO no NOME do Excel; a ATENÇÃO saiu com o indicativo "
                    f"({idade_fmt or 'sem idade'}) no lugar. Confira o nome e a etiqueta.")
    return None


def detectar_tem_pilha_do_nome(nome):
    """Detecta se o produto tem pilha/bateria pelo NOME do Excel."""
    if not nome:
        return False
    return bool(re.search(r'PILHA|BATERIA|À PILHA|A PILHA', str(nome).upper()))


def detectar_massa_do_nome(nome):
    """Produto de MASSA DE MODELAR (MASSA DE MODELAR, MASSAS DE MODELAR, MASSA MODELAR) pelo texto do item."""
    return bool(re.search(r'\bMASSAS?\s+(DE\s+)?MODELAR', str(nome or '').upper()))


def tipo_etiqueta_sugerido(item_ou_nome):
    """Tipo sugerido da etiqueta: massa de modelar > com pilha > padrão. Olha a referência e o NOME."""
    if isinstance(item_ou_nome, dict):
        txt = f"{item_ou_nome.get('referencia_full', '')} {item_ou_nome.get('nome', '')}"
        nome = item_ou_nome.get('nome', '')
    else:
        txt = nome = str(item_ou_nome or '')
    if detectar_massa_do_nome(txt):
        return 'massa'
    return 'pilha' if detectar_tem_pilha_do_nome(nome) else 'padrao'


def detectar_chorao_18m(nome, tem_corda=False):
    """Retorna qual chorão usar para este item:
      'chorao18' — usa o ícone -18 meses
      'chorao'   — usa o ícone -3 anos (padrão)
      None       — nenhum chorão

    Regras:
      1. Se NOME contém '+18MESES' ou '+18 MESES' (indicativo):
         a. E contém 'RESTRITIVO -18' ou 'RESTRIÇÃO -18' ou 'RESTRITIVO -18MESES':
            → 'chorao18' (independente de corda)
         b. E contém 'SEM RESTRIÇÃO' E tem_corda=True:
            → 'chorao18'
         c. E contém 'SEM RESTRIÇÃO' E tem_corda=False:
            → None (sem chorão — produto +18m sem corda, sem restrição)
      2. Caso contrário (produto de anos), retorna None aqui —
         a lógica de chorão de 3 anos já é tratada pelo campo idade_uni='ANOS'.
    """
    if not nome:
        return None
    n = str(nome).upper()
    is_18m = bool(re.search(r'\+\s*18\s*M[EÊ]S', n))
    if not is_18m:
        return None
    # Tem restritivo -18 explícito → chorão 18m sempre
    if re.search(r'RESTR\w*\s*-\s*18|RESTRI[ÇC][ÃA]O\s*-\s*18', n):
        return 'chorao18'
    # Sem restrição: só coloca se tiver corda
    if 'SEM RESTRI' in n:
        return 'chorao18' if tem_corda else None
    # +18m sem indicação clara de "sem restrição" — trata como restritivo
    return 'chorao18'


def separar_referencia_nome(texto_referencia):
    """Separa 'KK-1827 - BRINQUEDO MÓBILE DE PLÁSTICO' em:
    ('KK-1827', 'BRINQUEDO MÓBILE DE PLÁSTICO'). Limpa apóstrofo inicial.
    Também separa referências COM ESPAÇO ('TY 2701 - BRINQUEDO ...'): antes, nesse caso o
    texto inteiro virava 'referência' e a etiqueta saía com ' - ' sobrando no final."""
    if not texto_referencia:
        return "", ""
    txt = str(texto_referencia).replace("\xa0", " ").strip().lstrip("'\"`´").strip()
    txt = re.sub(r"\s+", " ", txt)
    txt = re.sub(r"(?:\s+-)+\s*$", "", txt)  # ' -' solto no fim (sobra de planilha)
    m = re.match(r'^([A-Z0-9][\w\-]*)\s*-\s*(.+)$', txt, re.IGNORECASE)
    if m:
        return m.group(1).strip(), m.group(2).strip()
    m = re.match(r'^(.+?)\s+-\s+(.+)$', txt)  # referência com espaço: separa no primeiro ' - '
    if m:
        return m.group(1).strip(), m.group(2).strip()
    return txt, ""


def aplicar_markdown_negrito_no_paragrafo(paragrafo, texto_com_marcacao):
    """Recebe um parágrafo do python-docx e um texto com marcação **negrito**.
    Divide o texto em trechos, aplicando negrito real onde estiver entre ** **,
    e removendo os asteriscos. Ex: '**ATENÇÃO:** não recomendável' vira
    'ATENÇÃO:' em negrito + ' não recomendável' normal."""
    partes = re.split(r'\*\*(.+?)\*\*', texto_com_marcacao)
    for i, parte in enumerate(partes):
        if not parte:
            continue
        run = paragrafo.add_run(parte)
        if i % 2 == 1:  # trecho que estava entre ** **
            run.bold = True
    return paragrafo


def texto_para_preview_html(texto_com_marcacao):
    """Converte a marcação **negrito** em <b> pra pré-visualizar na tela."""
    import html as _html
    escapado = _html.escape(texto_com_marcacao or "")
    return re.sub(r'\*\*(.+?)\*\*', r'<b>\1</b>', escapado)


def salvar_texto_etiqueta(categoria, titulo, conteudo, tipo="padrao", id_existente=None):
    agora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    if id_existente:
        cursor.execute("""
        UPDATE textos_etiqueta SET categoria = ?, titulo = ?, conteudo = ?, tipo = ?, data_atualizacao = ?
        WHERE id = ?
        """, (clean(categoria), clean(titulo), conteudo, tipo, agora, id_existente))
    else:
        cursor.execute("""
        INSERT INTO textos_etiqueta (categoria, titulo, conteudo, tipo, data_cadastro, data_atualizacao)
        VALUES (?, ?, ?, ?, ?, ?)
        """, (clean(categoria), clean(titulo), conteudo, tipo, agora, agora))
    commit_seguro()


@st.cache_data(ttl=30, show_spinner=False)
def listar_textos_etiqueta(tipo=None, categoria=None):
    """Lista textos cadastrados. Filtra por tipo e/ou categoria quando informado."""
    query = "SELECT id, tipo, categoria, titulo, conteudo, data_atualizacao FROM textos_etiqueta"
    condicoes = []
    params = []
    if tipo:
        condicoes.append("tipo = ?")
        params.append(tipo)
    if categoria:
        condicoes.append("categoria = ?")
        params.append(categoria)
    if condicoes:
        query += " WHERE " + " AND ".join(condicoes)
    query += " ORDER BY tipo, categoria, titulo"
    return pd.read_sql_query(query, conn, params=params)


def excluir_texto_etiqueta(id_texto):
    cursor.execute("DELETE FROM textos_etiqueta WHERE id = ?", (id_texto,))
    commit_seguro()
    return cursor.rowcount


# ---- Textos padrão extraídos dos moldes reais (MODELO_ETIQUETA.docx, 22 exemplos) ----
# Cada entrada é um texto distinto de ATENÇÃO/INDICAÇÃO/ADVERTÊNCIA/CUIDADOS DE USO/
# COMPOSIÇÃO encontrado nos exemplos reais da empresa, com a idade generalizada pra
# {IDADE}. Importável uma vez via botão na aba "Textos padrão da etiqueta".
_TEXTOS_PADRAO_SEED = [
    {'tipo': 'padrao', 'categoria': 'INDICAÇÃO', 'titulo': 'Padrão — indicação de idade (genérica, usada em quase tudo)', 'conteudo': '**INDICAÇÃO: **ESTE PRODUTO É INDICADO PARA CRIANÇAS A PARTIR DE {IDADE}.'},
    {'tipo': 'padrao', 'categoria': 'ATENÇÃO', 'titulo': 'Padrão — genérico (partes pequenas)', 'conteudo': '**ATENÇÃO: **NÃO RECOMENDÁVEL PARA CRIANÇAS MENORES DE {IDADE} POR CONTER PARTE (S) PEQUENA (S) QUE PODE(M) SER ENGOLIDA (S) OU ASPIRADA (S).'},
    {'tipo': 'padrao', 'categoria': 'ATENÇÃO', 'titulo': 'Padrão — genérico + montagem por um adulto', 'conteudo': '**ATENÇÃO: **NÃO RECOMENDÁVEL PARA CRIANÇAS MENORES DE {IDADE} POR CONTER PARTE (S) PEQUENA (S) QUE PODE(M) SER ENGOLIDA (S) OU ASPIRADA (S). ESTE PRODUTO DEVE SER MONTADO POR UM ADULTO ANTES DE SER ENTREGUE À CRIANÇA.'},
    {'tipo': 'padrao', 'categoria': 'ATENÇÃO', 'titulo': 'Padrão — genérico + montagem por um adulto (variante de digitação)', 'conteudo': '**ATENÇÃO: **NÃO RECOMENDÁVEL PARA CRIANÇAS MENORES DE {IDADE} POR CONTER PARTE (S) PEQUENA (S) QUE PODE (M) SER ENGOLIDA (S) OU ASPIRADA (S). ESTE PRODUTO DEVERÁ SER MONTADO POR UM ADULTO ANTES DE SER ENTREGUE A CRIANÇA'},
    {'tipo': 'padrao', 'categoria': 'ATENÇÃO', 'titulo': 'Padrão — genérico + risco de asfixia', 'conteudo': '**ATENÇÃO: **NÃO RECOMENDÁVEL PARA CRIANÇAS MENORES DE {IDADE} POR CONTER PARTE (S) PEQUENA (S) QUE PODE (M) SER ENGOLIDA (S) OU ASPIRADA (S). PARA EVITAR O PERIGO DE ASFIXIA, MANTER ESTA EMBALAGEM LONGE DO ALCANCE DAS CRIANÇAS.'},
    {'tipo': 'padrao', 'categoria': 'ATENÇÃO', 'titulo': 'Padrão — brinquedo tipo boneca de sentar (não é assento de verdade)', 'conteudo': '**ATENÇÃO: **NÃO RECOMENDÁVEL PARA CRIANÇAS MENORES DE {IDADE} POR CONTER PARTE (S) PEQUENA (S) QUE PODE(M) SER ENGOLIDA (S) OU ASPIRADA (S). ESTE BRINQUEDO É DESTINADO PARA USO COM BONECAS, A CRIANÇA NÃO DEVE SENTAR NO ASSENTO.'},
    {'tipo': 'padrao', 'categoria': 'ATENÇÃO', 'titulo': 'Padrão — item para berço/cama/carrinho de bebê', 'conteudo': '**ATENÇÃO:**ESTE PRODUTO FOI PROJETADO PARA SER INSTALADO EM BERÇOS, CAMAS OU CARRINHOS DE BEBÊ. DEVE SER INSTALADO DE ACORDO COM AS INSTRUÇÕES. NÃO DEVE SER ENTREGUE SOLTO Á CRIANÇA. PARA EVITAR QUE A CRIANÇA POSSA PRENDER-SE E FERIR-SE, RETIRAR O BRINQUEDO QUANDO A CRIANÇA COMEÇAR A SE LEVANTAR SOBRE AS MÃOS E OS JOELHOS.'},
    {'tipo': 'padrao', 'categoria': 'ATENÇÃO', 'titulo': 'Padrão — mordedor (não pode ir ao congelador/freezer + higienização)', 'conteudo': '**ATENÇÃO!** ESTE PRODUTO NÃO PODE SER COLOCADO EM CONGELADOR E FREEZER. ANTES DO USO RECOMENDA-SE COLOCAR EM ÁGUA FERVENTE OU IMERGIR DURANTE 15 MINUTOS EM SOLUÇÃO DE HIPOCLORITO DE SÓDIO COM 0,5% DE CLORO ATIVO, QUE PODE SER PREPARADA UTILIZANDO FRUTAS E VERDURAS AO FERVER O PRODUTO, ESPERE ESFRIAR TOTALMENTE ANTES DE FORNECER A CRIANÇA.'},
    {'tipo': 'padrao', 'categoria': 'ATENÇÃO', 'titulo': 'Padrão — odor característico (ventilar antes de usar)', 'conteudo': '**ATENÇÃO: **MANTER O PRODUTO FORA DA EMBALAGEM EM AMBIENTE BEM VENTILADO ANTES DE COLOCÁ-LO EM USO, PARA REDUÇÃO DO SEU ODOR CARACTERÍSTICO.'},
    {'tipo': 'padrao', 'categoria': 'ATENÇÃO', 'titulo': 'Padrão — pipa/similar (fios elétricos e tempestade)', 'conteudo': '**ATENÇÃO: **NÃO RECOMENDÁVEL PARA CRIANÇAS MENORES DE {IDADE} POR CONTER PARTE (S) PEQUENA (S) QUE PODE(M) SER ENGOLIDA (S) OU ASPIRADA (S). NÃO DEVE SER UTILIZADO PERTO DE FIOS ELÉTRICOS OU DURANTE UMA TEMPESTADE.'},
    {'tipo': 'padrao', 'categoria': 'ATENÇÃO', 'titulo': 'Padrão — boia/flutuador (não é equipamento salva-vidas)', 'conteudo': '**ATENÇÃO: **NÃO RECOMENDÁVEL PARA CRIANÇAS MENORES DE {IDADE} POR CONTER PARTE (S) PEQUENA (S) QUE PODE (M) SER ENGOLIDA (S) OU ASPIRADA(S). ESTE BRINQUEDO NÃO É UM EQUIPAMENTO SALVA-VIDAS.'},
    {'tipo': 'padrao', 'categoria': 'ADVERTÊNCIA', 'titulo': 'Padrão — patinete/bike (equipamento de proteção completo)', 'conteudo': '**ADVERTÊNCIA!** UTILIZAR COM EQUIPAMENTO DE PROTEÇÃO. TAIS COMO CAPACETE MUNHEQUEIRAS, JOELHEIRAS E COTOVELEIRAS.'},
    {'tipo': 'pilha', 'categoria': 'INDICAÇÃO', 'titulo': 'C/Pilha — indicação de idade (genérica)', 'conteudo': '**INDICAÇÃO: **ESTE PRODUTO É INDICADO PARA CRIANÇAS A PARTIR DE {IDADE}.'},
    {'tipo': 'pilha', 'categoria': 'ATENÇÃO', 'titulo': 'C/Pilha — genérico (partes pequenas) + montagem por adulto', 'conteudo': '**ATENÇÃO: **NÃO RECOMENDÁVEL PARA CRIANÇAS MENORES DE {IDADE} POR CONTER PARTE (S) PEQUENA (S) QUE PODE(M) SER ENGOLIDA (S) OU ASPIRADA (S). ESTE PRODUTO DEVE SER MONTADO POR UM ADULTO ANTES DE SER ENTREGUE À CRIANÇA.'},
    {'tipo': 'pilha', 'categoria': 'ATENÇÃO', 'titulo': 'C/Pilha — só montagem por adulto (sem menção a partes pequenas)', 'conteudo': '**ATENÇÃO: **ESTE PRODUTO DEVE SER MONTADO POR UM ADULTO ANTES DE SER ENTREGUE À CRIANÇA.'},
    {'tipo': 'pilha', 'categoria': 'ADVERTÊNCIA', 'titulo': 'C/Pilha — instruções de pilhas e baterias (texto fixo obrigatório)', 'conteudo': '**ADVERTÊNCIA:** COMO RETIRAR E COMO COLOCAR AS PILHAS E AS BATERIAS SUBSTITUIVEIS: AS PILHAS NÃO DEVEM SER RECARREGADAS; AS BATERIAS DEVEM SER RETIRADAS DO BRINQUEDO ANTES DE SEREM RECARREGADAS; AS BATERIAS SOMENTE DEVEM SER RECARREGADAS SOB A SUPERVISÃO DE UM ADULTO; DIFERENTES TIPOS DE PILHAS E BATERIAS NOVAS E USADAS NÃO DEVEM SER MISTURADAS; SÓ DEVEM SER USADAS PILHAS E BATERIAS DO TIPO RECOMENDADO OU UM SIMILAR; AS PILHAS E BATERIAS DEVEM SER COLOCADAS RESPEITANDO A POLARIDADE; AS PILHAS E BATERIAS DESCARREGADAS DEVEM SER RETIRADAS DO BRINQUEDO; OS TERMINAIS DE UMA PILHA OU BATERIA NÃO DEVEM SER COLOCADOS EM CURTO-CIRCUITO.'},
    {'tipo': 'maquiagem', 'categoria': 'INDICAÇÃO', 'titulo': 'Maquiagem — indicação de idade', 'conteudo': '**INDICAÇÃO: **ESTE PRODUTO É INDICADO PARA CRIANÇAS A PARTIR DE {IDADE}.'},
    {'tipo': 'maquiagem', 'categoria': 'ATENÇÃO', 'titulo': 'Maquiagem — partes pequenas', 'conteudo': '**ATENÇÃO: **NÃO RECOMENDÁVEL PARA CRIANÇAS MENORES DE {IDADE} POR CONTER PARTE (S) PEQUENA (S) QUE PODE(M) SER ENGOLIDA (S) OU ASPIRADA (S)'},
    {'tipo': 'maquiagem', 'categoria': 'ADVERTÊNCIA', 'titulo': 'Maquiagem — advertência de uso', 'conteudo': '**ADVERTÊNCIA!** NÃO PODE SER UTILIZADO EM CRIANÇAS'},
    {'tipo': 'massa', 'categoria': 'INDICAÇÃO', 'titulo': 'Massa de modelar — indicação de idade', 'conteudo': '**INDICAÇÃO: **ESTE PRODUTO É INDICADO PARA CRIANÇAS A PARTIR DE {IDADE}.'},
    {'tipo': 'massa', 'categoria': 'ATENÇÃO', 'titulo': 'Massa de modelar — partes pequenas + montagem por adulto', 'conteudo': '**ATENÇÃO: **NÃO RECOMENDÁVEL PARA CRIANÇAS MENORES DE {IDADE} POR CONTER PARTE (S) PEQUENA (S) QUE PODE(M) SER ENGOLIDA (S) OU ASPIRADA (S). ESTE PRODUTO DEVE SER MONTADO POR UM ADULTO ANTES DE SER ENTREGUE À CRIANÇA.'},
    {'tipo': 'massa', 'categoria': 'CUIDADOS DE USO', 'titulo': 'Massa de modelar — cuidados de uso', 'conteudo': '**CUIDADOS DE USO:** USAR SOB SUPERFÍCIES LIMPAS. O PRODUTO PODE GRUDAR EM CABELOS, TAPETES E OUTROS TECIDOS. NÃO RECOMENDÁVEL PARA PESSOAS HIPERSENSÍVEIS A QUALQUER UM DOS COMPONENTES. MANTER A TAMPA FECHADA APÓS O USO. PRODUTO NÃO TÓXICO. NÃO INGERIR.'},
    {'tipo': 'massa', 'categoria': 'COMPOSIÇÃO', 'titulo': 'Massa de modelar — composição', 'conteudo': '**COMPOSIÇÃO: **ÁGUA, GLICERINA, ESPESSANTES, DISPERSANTES, AROMATIZANTES E PIGMENTOS ARTIFICIAIS, CONSERVANTES.'},
]


def importar_textos_padrao_seed():
    """Insere os textos de _TEXTOS_PADRAO_SEED que ainda não existem no banco
    (checa por tipo+categoria+titulo, pra poder rodar de novo sem duplicar)."""
    existentes = pd.read_sql_query("SELECT tipo, categoria, titulo FROM textos_etiqueta", conn)
    chaves_existentes = {(r['tipo'], r['categoria'], r['titulo']) for _, r in existentes.iterrows()}
    inseridos = 0
    for item in _TEXTOS_PADRAO_SEED:
        chave = (item['tipo'], item['categoria'], item['titulo'])
        if chave in chaves_existentes:
            continue
        salvar_texto_etiqueta(item['categoria'], item['titulo'], item['conteudo'], tipo=item['tipo'])
        inseridos += 1
    return inseridos, len(_TEXTOS_PADRAO_SEED) - inseridos


def _extrair_textos_do_docx_sync(docx_bytes):
    """Lê um .docx e extrai blocos de texto reconhecíveis (ATENÇÃO/INDICAÇÃO/etc.),
    preservando negrito como **...** e tentando detectar o tipo de etiqueta pelos
    cabeçalhos/seções do documento. Retorna lista de dicts com tipo/categoria/conteudo."""
    from docx import Document
    from io import BytesIO as _Bio

    _CATS = ['CUIDADOS DE USO', 'COMPOSIÇÃO', 'ADVERTÊNCIA', 'ADVERTENCIA',
             'ATENÇÃO', 'ATENCAO', 'INDICAÇÃO', 'INDICACAO', 'RESTRITIVO']
    _TIPO_KEYWORDS = {
        'pilha': ['PILHA', 'BATERIA', 'C/ PILHA', 'COM PILHA'],
        'maquiagem': ['MAQUIAGEM', 'MAKE UP', 'MAKE-UP'],
        'massa': ['MASSA DE MODELAR', 'MASSA MODELAR', 'MODELAR'],
    }

    def _para_fmt(para):
        """Parágrafo → string com bold como **...**"""
        out = ''
        for run in para.runs:
            txt = run.text
            if not txt:
                continue
            if run.bold:
                out += f'**{txt}**'
            else:
                out += txt
        return out.strip()

    def _detectar_categoria(texto):
        t = texto.upper().replace('**', '')
        for cat in _CATS:
            if t.startswith(cat):
                return cat.replace('ATENCAO', 'ATENÇÃO').replace('INDICACAO', 'INDICAÇÃO').replace('ADVERTENCIA', 'ADVERTÊNCIA')
        return None

    def _detectar_tipo_from_header(texto):
        t = texto.upper()
        for tipo, kws in _TIPO_KEYWORDS.items():
            for kw in kws:
                if kw in t:
                    return tipo
        return None

    try:
        doc = Document(_Bio(docx_bytes))
    except Exception as e:
        return [], str(e)

    textos = []
    tipo_atual = 'padrao'

    def _processar_paragrafos(paras):
        nonlocal tipo_atual
        for para in paras:
            texto_fmt = _para_fmt(para)
            texto_plano = para.text.strip()
            if not texto_plano:
                continue
            # Verifica se é cabeçalho de seção que indica o tipo
            estilo = (para.style.name or '').lower()
            eh_header = 'heading' in estilo or 'title' in estilo
            tipo_det = _detectar_tipo_from_header(texto_plano)
            if tipo_det and (eh_header or len(texto_plano) < 80):
                tipo_atual = tipo_det
                continue
            # Reset para padrao se aparecer header sem tipo específico
            if eh_header and not tipo_det:
                tipo_atual = 'padrao'
                continue
            cat = _detectar_categoria(texto_fmt or texto_plano)
            if cat:
                textos.append({
                    'tipo': tipo_atual,
                    'categoria': cat,
                    'conteudo': texto_fmt or texto_plano,
                })

    _processar_paragrafos(doc.paragraphs)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                _processar_paragrafos(cell.paragraphs)

    return textos, None


def sincronizar_textos_do_word(docx_bytes):
    """Compara textos extraídos do .docx com o banco e executa o merge:
      - Novo (não existe no banco) → INSERT
      - Igual (conteúdo idêntico normalizado) → ignora
      - Mudou (mesmo título no banco, conteúdo diferente) → UPDATE
    Retorna dicts: inseridos, atualizados, ignorados, erros."""
    import unicodedata

    def _norm(s):
        s = unicodedata.normalize('NFC', str(s))
        return re.sub(r'\s+', ' ', s.replace('**', '')).strip().upper()

    textos_word, erro_parse = _extrair_textos_do_docx_sync(docx_bytes)
    if erro_parse:
        return [], [], [], [f"Erro ao abrir o arquivo: {erro_parse}"]

    df_db = pd.read_sql_query(
        "SELECT id, tipo, categoria, titulo, conteudo FROM textos_etiqueta", conn
    )
    db_por_conteudo_norm = {_norm(r['conteudo']): r for _, r in df_db.iterrows()}

    inseridos = []
    ignorados = []

    for item in textos_word:
        norm_item = _norm(item['conteudo'])
        if norm_item in db_por_conteudo_norm:
            ignorados.append({**item, 'match': db_por_conteudo_norm[norm_item]['titulo']})
            continue
        # Texto novo — gera um título automático
        cat = item['categoria']
        conteudo_plano = re.sub(r'\*+', '', item['conteudo'])
        titulo_auto = f"{cat[:20]} — {conteudo_plano[len(cat):].strip()[:60]}".strip(' —')
        salvar_texto_etiqueta(
            item['categoria'], titulo_auto, item['conteudo'], tipo=item['tipo']
        )
        inseridos.append({**item, 'titulo_gerado': titulo_auto})

    return inseridos, ignorados


# ---- Modelos-Word de selo (4 variantes fixas, número de registro editável) ----

_VARIANTES_SELO_VALIDAS = {
    "amarelo": "🟨 Amarelo",
    "pb": "⬛ Preto e Branco",
    "compacto_cor": "🎨 Compacto Colorido",
    "compacto_pb": "◽ Compacto Preto e Branco",
}


def _detectar_registro_no_docx(docx_bytes):
    """Lê o número de registro (formato NNN NNN/AAAA) de dentro de um selo-modelo Word."""
    import zipfile as _zf
    from io import BytesIO as _Bio
    try:
        with _zf.ZipFile(_Bio(docx_bytes)) as z:
            xml = z.read('word/document.xml').decode('utf-8', 'ignore')
        texto = ''.join(re.findall(r'<w:t[^>]*>(.*?)</w:t>', xml))
        m = re.search(r'\d{3}\s*\d{3}\s*/\s*\d{4}', texto)
        return m.group(0) if m else None
    except Exception:
        return None


def salvar_modelo_selo(variante, docx_bytes, nome_arquivo):
    if variante not in _VARIANTES_SELO_VALIDAS:
        raise ValueError(f"Variante inválida: {variante}")
    registro_exemplo = _detectar_registro_no_docx(docx_bytes)
    agora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    cursor.execute("""
    INSERT INTO modelos_selo (variante, arquivo_docx, nome_arquivo, registro_exemplo, data_atualizacao)
    VALUES (?, ?, ?, ?, ?)
    ON CONFLICT(variante) DO UPDATE SET
        arquivo_docx = excluded.arquivo_docx,
        nome_arquivo = excluded.nome_arquivo,
        registro_exemplo = excluded.registro_exemplo,
        data_atualizacao = excluded.data_atualizacao
    """, (variante, docx_bytes, nome_arquivo, registro_exemplo, agora))
    commit_seguro()
    return registro_exemplo


@st.cache_data(ttl=30, show_spinner=False)
def buscar_modelo_selo(variante):
    row = cursor.execute(
        "SELECT arquivo_docx, nome_arquivo, registro_exemplo FROM modelos_selo WHERE variante = ?",
        (variante,)
    ).fetchone()
    if not row:
        return None
    return {"docx": row[0], "nome": row[1], "registro_exemplo": row[2]}


def listar_modelos_selo():
    return pd.read_sql_query("""
    SELECT variante, nome_arquivo, registro_exemplo, data_atualizacao
    FROM modelos_selo ORDER BY variante
    """, conn)


def excluir_modelo_selo(variante):
    cursor.execute("DELETE FROM modelos_selo WHERE variante = ?", (variante,))
    commit_seguro()
    return cursor.rowcount


def gerar_selo_com_registro(variante, registro_sem_espaco):
    """Pega o modelo-Word da variante, substitui o número de registro pelo
    registro informado (formatando NNNNNN/AAAA -> NNN NNN/AAAA) e devolve os
    bytes do .docx pronto. Retorna None se o modelo não estiver cadastrado."""
    import zipfile as _zf
    from io import BytesIO as _Bio

    modelo = buscar_modelo_selo(variante)
    if not modelo or not modelo["docx"]:
        return None

    # Formata: 003565/2023 -> 003 565/2023
    reg_limpo = re.sub(r'\s', '', registro_sem_espaco or '')
    m = re.match(r'(\d{3})(\d{3})/(\d{4})', reg_limpo)
    novo_fmt = f"{m.group(1)} {m.group(2)}/{m.group(3)}" if m else registro_sem_espaco

    with _zf.ZipFile(_Bio(modelo["docx"])) as z:
        xml = z.read('word/document.xml').decode('utf-8')

    def processar_paragrafo(mp):
        bloco = mp.group(0)
        ts = re.findall(r'<w:t[^>]*>(.*?)</w:t>', bloco)
        concat = ''.join(ts)
        if not re.search(r'\d{3}\s*\d{3}\s*/\s*\d{4}', concat):
            return bloco
        novo_concat = re.sub(r'\d{3}\s*\d{3}\s*/\s*\d{4}', novo_fmt, concat)
        contador = {'i': 0}
        def repl_t(mt):
            abertura = re.match(r'(<w:t[^>]*>)', mt.group(0)).group(1)
            if contador['i'] == 0:
                contador['i'] += 1
                if 'xml:space' not in abertura:
                    abertura = abertura[:-1] + ' xml:space="preserve">'
                return abertura + novo_concat + '</w:t>'
            contador['i'] += 1
            return abertura + '</w:t>'
        return re.sub(r'<w:t[^>]*>.*?</w:t>', repl_t, bloco)

    novo_xml = re.sub(r'<w:p[ >].*?</w:p>', processar_paragrafo, xml, flags=re.DOTALL)

    saida = _Bio()
    with _zf.ZipFile(_Bio(modelo["docx"])) as zin:
        with _zf.ZipFile(saida, 'w', _zf.ZIP_DEFLATED) as zout:
            for item in zin.namelist():
                if item == 'word/document.xml':
                    zout.writestr(item, novo_xml)
                else:
                    zout.writestr(item, zin.read(item))
    return saida.getvalue()


def _localizar_soffice():
    """Localiza o executável do LibreOffice (versão global, usada por qualquer aba).
    Prioriza soffice.bin/soffice.com sobre soffice.exe, porque no LibreOffice Portable
    o soffice.exe é um wrapper que trava pedindo 'Press Enter to continue' em modo
    automático — o .bin/.com roda direto, sem travar."""
    import shutil as _sh0
    import os as _os0
    _userprofile = _os0.environ.get("USERPROFILE", "")
    try:
        _pasta_app = _os0.path.dirname(_os0.path.abspath(__file__))
    except Exception:
        _pasta_app = ""

    # Pastas onde o LibreOffice pode estar (o "program")
    _pastas_program = [
        _os0.path.join(_pasta_app, "LibreOfficePortable", "App", "libreoffice", "program"),
        r"C:\LibreOfficePortable\App\libreoffice\program",
        r"C:\Program Files\LibreOffice\program",
        r"C:\Program Files (x86)\LibreOffice\program",
        _os0.path.join(_userprofile, "Desktop", "LibreOfficePortable", "App", "libreoffice", "program"),
        _os0.path.join(_userprofile, "Downloads", "LibreOfficePortable", "App", "libreoffice", "program"),
        r"\\SOPTWVFLS01\perfil$\Carlos.patricio\Downloads\LibreOfficePortable\App\libreoffice\program",
    ]

    candidatos = []
    # Para cada pasta, tenta primeiro .bin, depois .com, depois .exe
    for _pasta in _pastas_program:
        candidatos.append(_os0.path.join(_pasta, "soffice.bin"))
        candidatos.append(_os0.path.join(_pasta, "soffice.com"))
        candidatos.append(_os0.path.join(_pasta, "soffice.exe"))
    # PATH do sistema (último recurso)
    candidatos.append(_sh0.which("soffice.bin"))
    candidatos.append(_sh0.which("soffice"))
    candidatos.append(_sh0.which("soffice.exe"))

    for c in candidatos:
        if c and _os0.path.exists(c):
            return c
    return "soffice"


def _matar_processos_libreoffice():
    """Mata qualquer processo LibreOffice pendurado (soffice.bin/.exe/_safe).
    O LibreOffice tem um comportamento conhecido no Windows: a primeira conversão
    headless pode deixar um processo 'de fundo' vivo (pra acelerar conversões
    seguintes), e esse processo pendurado causa o erro código 81 ('já existe uma
    instância aberta') nas próximas tentativas, mesmo usando perfis isolados.
    Chamada ANTES de iniciar uma tarefa (garante início limpo) e DEPOIS de
    terminar (não deixa nada pra trás pra próxima vez). Não gera erro se não
    houver nada rodando — é seguro chamar sempre."""
    import subprocess as _sp0, os as _os0b
    if _os0b.name != "nt":
        try:
            _sp0.run(["pkill", "-9", "-f", "soffice"], capture_output=True, timeout=10)
        except Exception:
            pass
        return
    for _nome_proc in ("soffice.bin", "soffice.exe", "soffice_safe.exe"):
        try:
            _sp0.run(["taskkill", "/F", "/IM", _nome_proc, "/T"], capture_output=True, timeout=10)
        except Exception:
            pass


def _run_com_prazo(cmd, timeout, env=None):
    """Roda um comando SEM pipes (saída em arquivos temporários) e, se estourar o
    tempo, mata a ÁRVORE de processos. Evita o travamento do subprocess.run no
    Windows quando um processo-neto segura os pipes depois do timeout.
    Retorna (returncode ou None, stdout, stderr, estourou)."""
    import subprocess as _sp, tempfile as _tf, os as _o, time as _t
    fo, fe = _tf.TemporaryFile(), _tf.TemporaryFile()
    try:
        kw = {"creationflags": 0x08000000} if _o.name == "nt" else {}
        proc = _sp.Popen(cmd, stdout=fo, stderr=fe, stdin=_sp.DEVNULL, env=env, **kw)
        fim = _t.time() + timeout
        while proc.poll() is None and _t.time() < fim:
            _t.sleep(0.2)
        estourou = proc.poll() is None
        if estourou:
            try:
                if _o.name == "nt":
                    _sp.run(["taskkill", "/F", "/T", "/PID", str(proc.pid)], capture_output=True, timeout=10)
                else:
                    proc.kill()
            except Exception:
                pass
            try:
                proc.wait(timeout=5)
            except Exception:
                pass
        fo.seek(0)
        fe.seek(0)
        return (None if estourou else proc.returncode,
                fo.read().decode("utf-8", "ignore"), fe.read().decode("utf-8", "ignore"), estourou)
    finally:
        fo.close()
        fe.close()


class _TarefaLibreOfficeLimpa:
    """Context manager: garante que não há LibreOffice pendurado antes de começar
    a tarefa, e limpa de novo ao final (sucesso ou erro), pra próxima tarefa
    começar sempre do zero. Uso: with _TarefaLibreOfficeLimpa(): ...código...

    A limpeza-antes evita que uma instância deixada por uma execução anterior
    (às vezes a própria página do Streamlit rodando outra tarefa em paralelo,
    ou um resquício de conversão anterior) atrapalhe esta nova tarefa.

    NOTA: usada apenas como MÉTODO DE RESERVA (fallback), quando o listener
    persistente (ver abaixo) não estiver disponível. Quando o listener funciona,
    não faz sentido matar processos, pois isso mataria o próprio listener."""
    def __enter__(self):
        _matar_processos_libreoffice()
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        _matar_processos_libreoffice()
        return False  # não engole exceções


# ==========================================================================
# LISTENER PERSISTENTE DO LIBREOFFICE (solução definitiva pro código 81)
# ==========================================================================
# Em vez de abrir e fechar uma instância do LibreOffice a cada conversão (o que
# no Windows pode deixar recursos internos "presos", causando o erro código 81
# em chamadas seguintes), mantemos UMA ÚNICA instância do LibreOffice sempre
# aberta, rodando como um "servidor" (--accept=socket). Todas as conversões
# conversam com essa mesma instância via a API UNO do LibreOffice, sem nunca
# precisar abrir uma instância nova. Se o suporte a isso não estiver disponível
# nesta instalação específica do LibreOffice Portable, o sistema cai automati-
# camente no método antigo (abrir uma instância por conversão).

_LO_LISTENER_PORTA = "2002"


def _pasta_trabalho_uno():
    """Pasta fixa (fora do TEMP do Windows) pra guardar o script auxiliar e o
    perfil do listener. Usa uma pasta ao lado do app.py quando possível."""
    import os as _osw
    try:
        _pasta_app = _osw.path.dirname(_osw.path.abspath(__file__))
    except Exception:
        _pasta_app = r"C:\CXMLBREngine"
    _pasta = _osw.path.join(_pasta_app, "_lo_listener")
    try:
        _osw.makedirs(_pasta, exist_ok=True)
    except Exception:
        import tempfile as _tmpw
        _pasta = _osw.path.join(_tmpw.gettempdir(), "cxml_lo_listener")
        _osw.makedirs(_pasta, exist_ok=True)
    return _pasta


def _python_bundled_libreoffice(soffice_path):
    """A partir do caminho do soffice.bin/exe, deduz o caminho do python.exe
    que vem EMBUTIDO no próprio LibreOffice (é esse Python que tem o módulo
    'uno' funcionando corretamente — o Python do Windows normal não tem).
    No Linux, se não houver Python na pasta do LO, tenta o python3 do sistema
    (instalações via pacote costumam ter python3-uno no PATH)."""
    import os as _osw, shutil as _shw, sys as _sysw
    if not soffice_path or soffice_path == "soffice":
        # Sem caminho completo — ainda tenta o sistema como fallback
        pass
    else:
        # Tenta primeiro na pasta do soffice (Windows bundled python.exe)
        _pasta_program = _osw.path.dirname(soffice_path)
        for _nome in ("python.exe", "python3", "python"):
            _cand = _osw.path.join(_pasta_program, _nome)
            if _osw.path.exists(_cand):
                return _cand
        # No Linux, /usr/bin/soffice é symlink — resolve o alvo real
        try:
            _real = _osw.path.realpath(soffice_path)
            _pasta_real = _osw.path.dirname(_real)
            if _pasta_real != _pasta_program:
                for _nome in ("python3", "python"):
                    _cand = _osw.path.join(_pasta_real, _nome)
                    if _osw.path.exists(_cand):
                        return _cand
        except Exception:
            pass
    # Fallback: python3/python do sistema (em distros Linux com python3-uno)
    for _cmd in ("python3", "python"):
        _p = _shw.which(_cmd)
        if _p and _osw.path.exists(_p):
            return _p
    # Último recurso: o próprio interpretador que está rodando o Streamlit
    return _sysw.executable or None


_SCRIPT_CONVERSOR_UNO = '''import sys
import uno
from com.sun.star.beans import PropertyValue


def make_prop(name, value):
    p = PropertyValue()
    p.Name = name
    p.Value = value
    return p


def connect(host="localhost", port="PORTA_AQUI"):
    local_context = uno.getComponentContext()
    resolver = local_context.ServiceManager.createInstanceWithContext(
        "com.sun.star.bridge.UnoUrlResolver", local_context
    )
    ctx = resolver.resolve(
        "uno:socket,host=" + host + ",port=" + port + ";urp;StarOffice.ComponentContext"
    )
    smgr = ctx.ServiceManager
    desktop = smgr.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
    return desktop


def convert(desktop, input_path, output_path, filter_name):
    input_url = uno.systemPathToFileUrl(input_path)
    output_url = uno.systemPathToFileUrl(output_path)
    in_props = (make_prop("Hidden", True),)
    doc = desktop.loadComponentFromURL(input_url, "_blank", 0, in_props)
    try:
        out_props = (make_prop("FilterName", filter_name),)
        doc.storeToURL(output_url, out_props)
    finally:
        doc.close(False)


if __name__ == "__main__":
    input_path, output_path, filter_name = sys.argv[1], sys.argv[2], sys.argv[3]
    desktop = connect()
    convert(desktop, input_path, output_path, filter_name)
    print("OK")
'''


def _garantir_script_conversor_uno():
    """Escreve (uma vez) o script auxiliar de conversão via UNO em disco."""
    import os as _osw
    _pasta = _pasta_trabalho_uno()
    _caminho = _osw.path.join(_pasta, "conversor_uno.py")
    _conteudo = _SCRIPT_CONVERSOR_UNO.replace("PORTA_AQUI", _LO_LISTENER_PORTA)
    try:
        _precisa_escrever = True
        if _osw.path.exists(_caminho):
            with open(_caminho, "r", encoding="utf-8") as _f:
                if _f.read() == _conteudo:
                    _precisa_escrever = False
        if _precisa_escrever:
            with open(_caminho, "w", encoding="utf-8") as _f:
                _f.write(_conteudo)
    except Exception:
        return None
    return _caminho


_SCRIPT_CONVERSOR_UNO_LOTE = '''import sys
import uno
from com.sun.star.beans import PropertyValue


def make_prop(name, value):
    p = PropertyValue()
    p.Name = name
    p.Value = value
    return p


def connect(host="localhost", port="PORTA_AQUI"):
    local_context = uno.getComponentContext()
    resolver = local_context.ServiceManager.createInstanceWithContext(
        "com.sun.star.bridge.UnoUrlResolver", local_context
    )
    ctx = resolver.resolve(
        "uno:socket,host=" + host + ",port=" + port + ";urp;StarOffice.ComponentContext"
    )
    smgr = ctx.ServiceManager
    desktop = smgr.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
    return desktop


def convert(desktop, input_path, output_path, filter_name):
    input_url = uno.systemPathToFileUrl(input_path)
    output_url = uno.systemPathToFileUrl(output_path)
    in_props = (make_prop("Hidden", True),)
    doc = desktop.loadComponentFromURL(input_url, "_blank", 0, in_props)
    try:
        out_props = (make_prop("FilterName", filter_name),)
        doc.storeToURL(output_url, out_props)
    finally:
        doc.close(False)


if __name__ == "__main__":
    manifesto_path = sys.argv[1]
    with open(manifesto_path, "r", encoding="utf-8") as f:
        linhas = [l.rstrip("\\n") for l in f if l.strip()]
    desktop = connect()
    for linha in linhas:
        input_path, output_path, filter_name = linha.split("\\t")
        try:
            convert(desktop, input_path, output_path, filter_name)
            print("OK\\t" + input_path)
        except Exception as e:
            print("ERR\\t" + input_path + "\\t" + str(e).replace("\\n", " ").replace("\\t", " "))
        sys.stdout.flush()
'''


def _garantir_script_conversor_uno_lote():
    """Escreve (uma vez) o script auxiliar de conversão EM LOTE via UNO em
    disco. Diferença pro script de arquivo único: conecta na ponte UNO
    (connect()) UMA VEZ só e reaproveita pra converter todos os arquivos do
    manifesto, em vez de reconectar a cada arquivo — é essa reconexão
    repetida (processo novo + handshake UNO novo por arquivo) que domina o
    tempo quando o lote tem muitos códigos de barras (EMF)."""
    import os as _osw
    _pasta = _pasta_trabalho_uno()
    _caminho = _osw.path.join(_pasta, "conversor_uno_lote.py")
    _conteudo = _SCRIPT_CONVERSOR_UNO_LOTE.replace("PORTA_AQUI", _LO_LISTENER_PORTA)
    try:
        _precisa_escrever = True
        if _osw.path.exists(_caminho):
            with open(_caminho, "r", encoding="utf-8") as _f:
                if _f.read() == _conteudo:
                    _precisa_escrever = False
        if _precisa_escrever:
            with open(_caminho, "w", encoding="utf-8") as _f:
                _f.write(_conteudo)
    except Exception:
        return None
    return _caminho


def _converter_lote_via_uno_listener(jobs, soffice_path, _log=None, timeout=None):
    """Converte VÁRIOS arquivos numa ÚNICA chamada do Python embutido do
    LibreOffice, reaproveitando a MESMA ponte UNO pra todos. Antes, cada
    arquivo de um lote (ex: os ~200 códigos de barras de uma lista grande)
    pagava o custo de abrir um processo novo + reconectar a ponte UNO do
    zero; isso é o maior custo de tempo da conversão em lotes grandes.
    'jobs': lista de tuplas (input_path, output_path, filter_name).
    Retorna dict {input_path: (ok, erro)}, ou None se o lote inteiro falhou
    (quem chamou deve cair pro método de reserva arquivo-a-arquivo)."""
    import subprocess as _spwL, tempfile as _tmpL2, os as _osL2, datetime as _dtL

    def _registrar(msg):
        if _log is not None:
            _log.append(f"[{_dtL.datetime.now().strftime('%H:%M:%S')}] {msg}")

    if not jobs:
        return {}

    _suporte = _verificar_suporte_uno(soffice_path)
    if not _suporte["suportado"]:
        _registrar(f"UNO não suportado (lote): {_suporte['motivo']}")
        return None

    _script = _garantir_script_conversor_uno_lote()
    if not _script:
        _registrar("Falha ao escrever o script auxiliar de conversão em lote")
        return None

    if not _iniciar_listener_libreoffice(soffice_path, timeout_inicio=60):
        _registrar("Não consegui iniciar/conectar ao listener (lote)")
        return None

    _manifesto_dir = _tmpL2.mkdtemp(prefix="uno_lote_manifesto_")
    try:
        _manifesto_path = _osL2.path.join(_manifesto_dir, "manifesto.txt")
        with open(_manifesto_path, "w", encoding="utf-8") as _f:
            for _inp, _outp, _filt in jobs:
                _f.write(f"{_inp}\t{_outp}\t{_filt}\n")

        _registrar(f"Convertendo lote de {len(jobs)} arquivo(s) numa única ponte UNO...")
        try:
            _rc, _out, _err, _estourou = _run_com_prazo(
                [_suporte["python_lo"], _script, _manifesto_path],
                timeout or max(60, 5 * len(jobs)))
        except Exception as _e:
            _registrar(f"Exceção ao chamar conversor em lote: {type(_e).__name__}: {_e}")
            return None
        if _estourou:
            _registrar("Conversor em lote estourou o tempo (LibreOffice não respondeu).")
            if _log is not None:
                _log.append("TIMEOUT")
            return None
        import types as _types
        _res = _types.SimpleNamespace(returncode=_rc, stdout=_out, stderr=_err)

        _resultados = {}
        for _linha in (_res.stdout or "").splitlines():
            _partes = _linha.split("\t")
            if _partes[0] == "OK" and len(_partes) >= 2:
                _resultados[_partes[1]] = (True, None)
            elif _partes[0] == "ERR" and len(_partes) >= 3:
                _resultados[_partes[1]] = (False, _partes[2])

        _registrar(f"Lote finalizado: código={_res.returncode} | "
                   f"convertidos={sum(1 for v in _resultados.values() if v[0])} de {len(jobs)} | "
                   f"stderr='{(_res.stderr or '').strip()[:200]}'")

        if not _resultados and _res.returncode != 0:
            # Nada foi processado (provável falha ao conectar/rodar o script
            # inteiro) -> sinaliza falha total pra cair no método de reserva.
            return None
        return _resultados
    finally:
        import shutil as _shL2
        _shL2.rmtree(_manifesto_dir, ignore_errors=True)


def _listener_uno_respondendo(porta=_LO_LISTENER_PORTA, timeout=1.0):
    """Testa (rápido, via socket puro, sem precisar do módulo uno) se já existe
    algo escutando na porta do listener."""
    import socket as _sockw
    try:
        with _sockw.create_connection(("localhost", int(porta)), timeout=timeout):
            return True
    except Exception:
        return False


_suporte_uno_cache = {}  # cache global: soffice_path -> resultado


@st.cache_resource(show_spinner=False)
def _verificar_suporte_uno(_soffice_path):
    """Testa se o Python embutido no LibreOffice consegue importar o módulo
    'uno'. Se não conseguir, o listener persistente não é viável nesta
    instalação e o sistema deve usar o método antigo (fallback).

    Resultado fica em cache global — o teste é feito apenas uma vez por caminho
    do soffice, evitando que cada item da geração pague 20-40s de overhead."""
    if _soffice_path in _suporte_uno_cache:
        return _suporte_uno_cache[_soffice_path]

    import subprocess as _spw, time as _timeuno
    _python_lo = _python_bundled_libreoffice(_soffice_path)
    if not _python_lo:
        _r = {"suportado": False, "motivo": "python.exe do LibreOffice não encontrado", "python_lo": None}
        _suporte_uno_cache[_soffice_path] = _r
        return _r

    _ultimo_erro = None
    for _tentativa in range(2):
        try:
            _rc_u, _out_u, _err_u, _est_u = _run_com_prazo([_python_lo, "-c", "import uno; print('OK')"], 20)
            import types as _types_u
            _res = _types_u.SimpleNamespace(returncode=_rc_u if _rc_u is not None else -1, stdout=_out_u,
                                            stderr=("timeout" if _est_u else _err_u))
            if _res.returncode == 0 and "OK" in (_res.stdout or ""):
                _r = {"suportado": True, "motivo": None, "python_lo": _python_lo}
                _suporte_uno_cache[_soffice_path] = _r
                return _r
            _ultimo_erro = f"módulo uno não importou (código {_res.returncode}): {_res.stderr[:200]}"
        except Exception as _e:
            _ultimo_erro = f"erro ao testar: {_e}"
        if _tentativa == 0:
            _timeuno.sleep(1.5)  # espera antes de tentar de novo

    _r = {"suportado": False, "motivo": _ultimo_erro, "python_lo": _python_lo}
    _suporte_uno_cache[_soffice_path] = _r
    return _r


def _iniciar_listener_libreoffice(soffice_path, porta=_LO_LISTENER_PORTA, timeout_inicio=15):
    """Garante que o listener persistente do LibreOffice está rodando. Se já
    estiver (de uma execução anterior desta mesma sessão do Windows), não faz
    nada. Se não estiver, inicia ele em segundo plano (independente do processo
    do Streamlit) e espera até responder ou até o tempo limite."""
    import subprocess as _spw, os as _osw, time as _timew

    if _listener_uno_respondendo(porta, timeout=0.5):
        return True

    _perfil = _osw.path.join(_pasta_trabalho_uno(), "listener_profile")
    _perfil_uri = _montar_uri_perfil(_perfil)

    _flags = 0
    if _osw.name == "nt":
        _flags = _spw.CREATE_NEW_PROCESS_GROUP | getattr(_spw, "DETACHED_PROCESS", 0x00000008)

    try:
        _spw.Popen(
            [soffice_path, "--headless", "--invisible", "--nologo",
             "--nofirststartwizard", "--nodefault", "--norestore",
             f"--accept=socket,host=localhost,port={porta};urp;",
             f"-env:UserInstallation={_perfil_uri}"],
            creationflags=_flags,
            stdout=_spw.DEVNULL, stderr=_spw.DEVNULL, stdin=_spw.DEVNULL,
            close_fds=True,
        )
    except Exception:
        return False

    _inicio = _timew.time()
    while _timew.time() - _inicio < timeout_inicio:
        if _listener_uno_respondendo(porta, timeout=0.5):
            return True
        _timew.sleep(0.5)
    return False


def _converter_via_uno_listener(entrada_path, saida_path, filtro_nome, soffice_path, _log=None):
    """Converte um documento usando o listener persistente (via UNO). Retorna
    (sucesso: bool, erro: str|None). Não abre nenhuma instância nova do
    LibreOffice — só conversa com a que já está rodando.

    Detecta e se recupera de 'listener zumbi': às vezes a porta responde
    (a conexão de rede funciona) mas o LibreOffice ali dentro está travado/
    corrompido internamente e a conversão falha mesmo assim. Nesse caso, mata
    o processo e inicia um novo, tentando de novo uma vez.

    _log: se for uma lista, recebe cada passo com hora, pra dar visibilidade
    total do que está acontecendo (pedido explícito: poder auditar o log)."""
    import subprocess as _spw, time as _timeu, datetime as _dtu

    def _registrar(msg):
        if _log is not None:
            _log.append(f"[{_dtu.datetime.now().strftime('%H:%M:%S')}] {msg}")

    _suporte = _verificar_suporte_uno(soffice_path)
    if not _suporte["suportado"]:
        _registrar(f"UNO não suportado: {_suporte['motivo']}")
        return False, f"UNO não suportado: {_suporte['motivo']}"

    _script = _garantir_script_conversor_uno()
    if not _script:
        _registrar("Falha ao escrever o script auxiliar de conversão")
        return False, "não consegui escrever o script auxiliar de conversão"

    def _tentar_converter_uma_vez():
        _ja_respondia = _listener_uno_respondendo(_LO_LISTENER_PORTA, timeout=0.5)
        _registrar(f"Porta {_LO_LISTENER_PORTA} já respondia antes de iniciar? {_ja_respondia}")

        if not _iniciar_listener_libreoffice(soffice_path):
            _registrar("Não consegui iniciar/conectar ao listener")
            return False, "não consegui iniciar/conectar ao listener do LibreOffice"

        try:
            _res = _spw.run(
                [_suporte["python_lo"], _script, entrada_path, saida_path, filtro_nome],
                capture_output=True, timeout=20, text=True
            )
            _registrar(f"Conversão via listener: código={_res.returncode} | "
                       f"stdout='{(_res.stdout or '').strip()[:100]}' | "
                       f"stderr='{(_res.stderr or '').strip()[:200]}'")
            if _res.returncode == 0 and "OK" in (_res.stdout or ""):
                return True, None
            return False, f"conversão via listener falhou: {_res.stderr[:300]}"
        except Exception as _e:
            _registrar(f"Exceção ao chamar conversor: {type(_e).__name__}: {_e}")
            return False, f"erro ao chamar conversor via listener: {_e}"

    _ok, _erro = _tentar_converter_uma_vez()
    if _ok:
        return True, None

    # LISTENER ZUMBI: a porta pode estar "respondendo" (TCP) mas o LibreOffice
    # internamente travado/corrompido, fazendo a conversão real falhar. Mata o
    # processo (libera a porta) e tenta de novo com uma instância nova.
    _registrar(f"Primeira tentativa falhou ({_erro}). Suspeita de listener zumbi — "
               f"matando processo e tentando de novo com instância nova.")
    _matar_processos_libreoffice()
    _timeu.sleep(1.5)
    _ok2, _erro2 = _tentar_converter_uma_vez()
    if _ok2:
        _registrar("✅ Recuperação automática funcionou (segunda tentativa, listener novo).")
        return True, None

    _registrar(f"Segunda tentativa também falhou: {_erro2}")
    return False, f"{_erro} | após reiniciar listener: {_erro2}"


def _localizar_tesseract():
    """Localiza o executável do Tesseract (versão global, usada por qualquer aba)."""
    import shutil as _sh1
    import os as _os1
    try:
        _pasta_app = _os1.path.dirname(_os1.path.abspath(__file__))
    except Exception:
        _pasta_app = ""
    candidatos = [
        _sh1.which("tesseract"),
        _sh1.which("tesseract.exe"),
        _os1.path.join(_pasta_app, "Tesseract-OCR", "tesseract.exe"),
        _os1.path.expandvars(r"%LOCALAPPDATA%\Programs\Tesseract-OCR\tesseract.exe"),
        r"C:\Program Files\Tesseract-OCR\tesseract.exe",
        r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
    ]
    for c in candidatos:
        if c and _os1.path.exists(c):
            return c
    return None


def _montar_uri_perfil(caminho_pasta):
    """Monta um file:// URI válido pro -env:UserInstallation do LibreOffice,
    funcionando tanto no Windows (C:\\... -> file:///C:/...) quanto no Linux."""
    import os as _osu
    _abs = _osu.path.abspath(caminho_pasta)
    _abs = _abs.replace("\\", "/")  # barras invertidas -> normais (Windows)
    if not _abs.startswith("/"):
        # Windows: "C:/..." -> "file:///C:/..."
        return "file:///" + _abs
    # Linux/Mac: "/tmp/..." -> "file:///tmp/..."
    return "file://" + _abs


def _selo_docx_para_png_metodo_antigo(selo_docx_bytes, soffice_path, coletar_erro=None, timeout_s=15):
    """MÉTODO DE RESERVA (fallback): abre uma instância nova do LibreOffice pra
    cada conversão. Usado apenas se o listener persistente (método principal,
    ver selo_docx_para_png) não estiver disponível nesta instalação."""
    import tempfile as _tmp, os as _os, subprocess as _sub, glob as _glob, time as _time
    import uuid as _uuid, shutil as _shutil
    from PIL import Image as _ImgS, ImageOps as _IOS
    from io import BytesIO as _BioS

    def _log(msg):
        if coletar_erro is not None:
            coletar_erro.append(msg)

    _bases_tmp = []

    def _uma_tentativa(tag):
        # Pasta de trabalho única + perfil único (PID + uuid) para NUNCA colidir
        # com outra instância do LibreOffice — evita o erro código 81.
        _base = _os.path.join(_tmp.gettempdir(), f"cxml_selo_{_os.getpid()}_{_uuid.uuid4().hex}_{tag}")
        _os.makedirs(_base, exist_ok=True)
        _bases_tmp.append(_base)
        _docx_path = _os.path.join(_base, "selo.docx")
        with open(_docx_path, "wb") as f:
            f.write(selo_docx_bytes)
        _profile_dir = _os.path.join(_base, "loprofile")
        _perfil = _montar_uri_perfil(_profile_dir)

        # Ambiente isolado: HOME/TMP próprios evitam o lock global do LibreOffice
        _env = dict(_os.environ)
        _env["HOME"] = _base
        _env["TMPDIR"] = _base
        _env["TMP"] = _base
        _env["TEMP"] = _base

        _cmd = [soffice_path, "--headless", "--norestore", "--invisible", "--nologo",
                "--nofirststartwizard", "--nodefault", "--nolockcheck",
                f"-env:UserInstallation={_perfil}",
                "--convert-to", "png", "--outdir", _base, _docx_path]
        # Sem pipes + mata a árvore de processos no timeout: não deixa soffice.bin órfão
        # e não trava no Windows quando um processo-neto segura os pipes.
        _rc, _so, _se, _est = _run_com_prazo(_cmd, timeout_s, env=_env)
        if _est:
            raise _sub.TimeoutExpired(_cmd, timeout_s)
        import types as _types_a
        _res = _types_a.SimpleNamespace(returncode=_rc, stdout=_so.encode("utf-8", "ignore"),
                                        stderr=_se.encode("utf-8", "ignore"))
        _pngs = _glob.glob(_os.path.join(_base, "*.png"))
        return _res, _pngs, _base

    if not _os.path.exists(soffice_path) and soffice_path not in ("soffice",):
        _log(f"Executável do LibreOffice não encontrado: {soffice_path}")
        return None

    try:
        _res, _pngs, _base = _uma_tentativa("t1")

        # Se falhou, tenta de novo com perfil totalmente novo (não mata processo,
        # só usa outro perfil isolado — mais confiável no Windows).
        if not _pngs:
            _time.sleep(1)
            _res, _pngs, _base = _uma_tentativa("t2")

        if not _pngs:
            _stderr = _res.stderr.decode('utf-8', 'ignore')[:300] if _res.stderr else ""
            _stdout = _res.stdout.decode('utf-8', 'ignore')[:300] if _res.stdout else ""
            _dica = ""
            if _res.returncode == 81:
                _dica = (" | Código 81 persistente mesmo com perfil isolado. "
                         "Pode ser antivírus bloqueando a pasta temporária, ou o soffice.bin "
                         "sem permissão de escrita no Temp.")
            _log(f"LibreOffice não gerou PNG. código de saída={_res.returncode} | "
                 f"stderr='{_stderr}' | stdout='{_stdout}'{_dica}")
            return None

        _img = _ImgS.open(_pngs[0])
        _inv = _IOS.invert(_img.convert("RGB"))
        _bbox = _inv.getbbox()
        if _bbox:
            _img = _img.crop(_bbox)
        _out = _BioS()
        _img.save(_out, format="PNG")
        return _out.getvalue()
    except _sub.TimeoutExpired:
        _log(f"LibreOffice travou (timeout). soffice='{soffice_path}'.")
        return None
    except Exception as _e:
        _log(f"Erro na conversão do selo: {type(_e).__name__}: {_e}")
        return None
    finally:
        for _b in _bases_tmp:
            _shutil.rmtree(_b, ignore_errors=True)


def selo_docx_para_png(selo_docx_bytes, soffice_path, coletar_erro=None):
    """Converte o selo (Word) em PNG recortado (sem espaço branco em volta),
    pra ser inserido como imagem na etiqueta. Retorna bytes PNG ou None.

    MÉTODO PRINCIPAL: usa o listener persistente do LibreOffice (uma única
    instância sempre aberta, evita o erro código 81 causado por abrir/fechar
    repetidamente). Se não for possível (instalação sem suporte a UNO, ou
    listener não conseguiu iniciar), cai automaticamente no método antigo."""
    import tempfile as _tmp2, os as _os2, uuid as _uuid2
    from PIL import Image as _ImgS2, ImageOps as _IOS2
    from io import BytesIO as _BioS2

    def _log(msg):
        if coletar_erro is not None:
            coletar_erro.append(msg)

    _base = _os2.path.join(_tmp2.gettempdir(), f"cxml_selo_uno_{_uuid2.uuid4().hex}")
    _os2.makedirs(_base, exist_ok=True)
    _docx_path = _os2.path.join(_base, "selo.docx")
    _png_path = _os2.path.join(_base, "selo.png")
    with open(_docx_path, "wb") as f:
        f.write(selo_docx_bytes)

    _ok, _erro = _converter_via_uno_listener(_docx_path, _png_path, "writer_png_Export", soffice_path)

    if _ok and _os2.path.exists(_png_path):
        try:
            _img = _ImgS2.open(_png_path)
            _inv = _IOS2.invert(_img.convert("RGB"))
            _bbox = _inv.getbbox()
            if _bbox:
                _img = _img.crop(_bbox)
            _out = _BioS2()
            _img.save(_out, format="PNG")
            return _out.getvalue()
        except Exception as _e:
            _log(f"Selo convertido via listener, mas erro ao processar imagem: {_e}")
            # cai pro método antigo como última tentativa
        finally:
            import shutil as _shutil2
            _shutil2.rmtree(_base, ignore_errors=True)
    else:
        _log(f"Listener não disponível/falhou ({_erro}) — usando método antigo (mais lento).")
        import shutil as _shutil3
        _shutil3.rmtree(_base, ignore_errors=True)

    # Fallback: método antigo (abre uma instância por conversão)
    return _selo_docx_para_png_metodo_antigo(selo_docx_bytes, soffice_path, coletar_erro=coletar_erro)


_TEXTO_CONTA_E_ORDEM = ("Importação por conta e ordem de terceiros, conforme determina a instrução normativa "
                        "(SFR) Nº 1.861 de 27 de dezembro de 2018.")

_FONTES_MEDIDA = {}


def _fonte_medida(negrito=False):
    """Fonte com as mesmas métricas da Arial (Arial no Windows, Liberation Sans no Linux) para medir texto."""
    chave = bool(negrito)
    if chave in _FONTES_MEDIDA:
        return _FONTES_MEDIDA[chave]
    import os as _o
    from PIL import ImageFont as _IF
    cands = (["C:\\Windows\\Fonts\\arialbd.ttf", "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"]
             if negrito else
             ["C:\\Windows\\Fonts\\arial.ttf", "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf"])
    fonte = None
    for c in cands:
        if _o.path.exists(c):
            try:
                fonte = _IF.truetype(c, 100)
                break
            except Exception:
                pass
    _FONTES_MEDIDA[chave] = fonte
    return fonte


def _largura_texto_cm(texto, tam_pt, negrito=False):
    f = _fonte_medida(negrito)
    if f is None:
        return None
    return f.getlength(texto) / 100.0 * tam_pt / 28.35


def _proteger_quebras(texto):
    """Evita quebra de linha NO MEIO de CEP e CNPJ: se não couber, o dado inteiro vai para a linha
    de baixo. Usa espaço não separável (\xa0) depois de 'CEP:'/'CNPJ:' e hífen não separável
    (\u2011, que _hifen_fixo_no_paragrafo troca por <w:noBreakHyphen/>) dentro do número."""
    t = str(texto)
    t = re.sub(r'(CEP:?)[ \xa0]*(\d{2}\.?\d{3})-(\d{3})', lambda m: f"{m.group(1)}\xa0{m.group(2)}\u2011{m.group(3)}", t, flags=re.IGNORECASE)
    t = re.sub(r'(CNPJ:?)[ \xa0]*(\d{2}\.\d{3}\.\d{3}/\d{4})-(\d{2})', lambda m: f"{m.group(1)}\xa0{m.group(2)}\u2011{m.group(3)}", t, flags=re.IGNORECASE)
    return t


def _hifen_fixo_no_paragrafo(par):
    """Troca o caractere \u2011 dos runs por <w:noBreakHyphen/> (hífen que o Word não quebra, na mesma fonte)."""
    from docx.oxml.ns import qn as _q
    from docx.oxml import OxmlElement as _Ox
    for run in par.runs:
        r = run._r
        for t in list(r.findall(_q('w:t'))):
            if t.text and '\u2011' in t.text:
                partes = t.text.split('\u2011')
                pos = list(r).index(t)
                r.remove(t)
                novos = []
                for k, parte in enumerate(partes):
                    if parte:
                        nt = _Ox('w:t'); nt.text = parte; nt.set(_q('xml:space'), 'preserve'); novos.append(nt)
                    if k < len(partes) - 1:
                        novos.append(_Ox('w:noBreakHyphen'))
                for j, n in enumerate(novos):
                    r.insert(pos + j, n)


def _contar_linhas(texto, tam_pt, largura_cm, negrito=False, prefixo_tam=None, largura_inicio_cm=None, linhas_inicio=0):
    """Quantas linhas o texto ocupa numa largura (quebra por palavra, como o Word). None se não souber medir.
    prefixo_tam: a 1ª palavra (ex: 'ATENÇÃO:') sai em negrito nesse tamanho.
    largura_inicio_cm/linhas_inicio: as primeiras linhas são mais estreitas (imagem flutuante ao lado)."""
    # separa só em espaço comum: NBSP (\xa0) e hífen fixo (\u2011) mantêm a palavra inteira, como no Word
    palavras = [w.replace('\xa0', ' ').replace('\u2011', '-')
                for w in re.split(r'[ \t\r\n]+', re.sub(r'\*\*', '', str(texto)).strip()) if w]
    if not palavras:
        return 1
    esp = _largura_texto_cm(" ", tam_pt, negrito)
    if esp is None:
        return None
    linhas, atual = 1, 0.0
    for i, w in enumerate(palavras):
        if i == 0 and prefixo_tam:
            lw = _largura_texto_cm(w, prefixo_tam, True)
        else:
            lw = _largura_texto_cm(w, tam_pt, negrito)
        lim = largura_inicio_cm if (largura_inicio_cm and linhas <= linhas_inicio) else largura_cm
        if atual == 0:
            atual = lw
        elif atual + esp + lw <= lim:
            atual += esp + lw
        else:
            linhas += 1
            atual = lw
    return linhas


def _inline_para_ancora(inline, afast_cm=0.0):
    """Converte a imagem inline (wp:inline) em imagem ancorada no caractere (wp:anchor): ela começa logo
    depois do texto da linha ('SAC: '), alinhada ao topo dessa linha, sem empurrar o texto. O espaço que
    a imagem ocupa abaixo da linha é reservado pelo space_after do parágrafo."""
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls, qn as _q
    ext = inline.find(_q('wp:extent'))
    dp = inline.find(_q('wp:docPr'))
    graphic = inline.find(_q('a:graphic'))
    afast = int(round(float(afast_cm or 0.0) * 360000))
    xml = (f'<wp:anchor {nsdecls("wp", "a", "pic")} distT="0" distB="0" distL="0" distR="0" simplePos="0" '
           f'relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
           f'<wp:simplePos x="0" y="0"/>'
           f'<wp:positionH relativeFrom="character"><wp:posOffset>{afast}</wp:posOffset></wp:positionH>'
           f'<wp:positionV relativeFrom="line"><wp:posOffset>0</wp:posOffset></wp:positionV>'
           f'<wp:extent cx="{ext.get("cx")}" cy="{ext.get("cy")}"/>'
           f'<wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>'
           f'<wp:docPr id="{dp.get("id")}" name="{dp.get("name")}"/><wp:cNvGraphicFramePr/></wp:anchor>')
    anchor = parse_xml(xml)
    anchor.append(graphic)
    inline.getparent().replace(inline, anchor)


def _montar_etiqueta_no_doc(doc, dados, selo_png, barcode_png, chorao_png=None, pilha_png=None, variante_selo=None,
                            pilha_pos_h_cm=1.767, pilha_pos_v_cm=0.172,
                            pilha_largura_cm=1.0, pilha_altura_cm=0.95,
                            logo_png=None, logo_pos_h_cm=0.5, logo_pos_v_cm=1.0,
                            logo_largura_cm=2.0, logo_altura_cm=1.0,
                            larg_col_cm=5.74, altura_linha_cm=None, ajuste_harmonico=True):
    """Monta uma etiqueta (tabela 2 colunas) dentro do documento `doc`.
    ajuste_harmonico: quando a coluna direita tem pouco texto, distribui a folga em respiros entre os
    blocos e num código de barras um pouco maior (sem aumentar a altura da etiqueta).
    Medidas extraídas do padrão real da empresa:
    - Fonte Arial 7pt (corpo), 8,5pt (prefixo ATENÇÃO/INDICAÇÃO/ADVERTÊNCIA e rodapé), 8pt (referência/nome)
    - Etiqueta 11.48cm de largura total (2 colunas de ~5.74cm)
    - Selo padrão 5.54cm × 2.5cm; selos compactos 2.0cm × 2.0cm; código de barras 5.34cm de largura"""
    from docx.shared import Pt as _Pt, Cm as _Cm
    from docx.enum.text import WD_ALIGN_PARAGRAPH as _ALIGN
    from docx.enum.table import WD_ALIGN_VERTICAL as _VALIGN
    from docx.oxml.ns import qn as _qn
    from docx.oxml import OxmlElement as _OxmlElement
    from io import BytesIO as _Bio

    FONTE = "Arial"
    TAM_CORPO = 7      # tamanho principal (padrão real)
    TAM_PREFIXO = 8.5  # prefixo "ATENÇÃO:" / "INDICAÇÃO:" / "ADVERTÊNCIA:" e rodapé
    TAM_REF = 8        # referência/nome
    LARG_COL = larg_col_cm
    _compacto = variante_selo in ("compacto_cor", "compacto_pb")
    LARG_SELO = 2.0 if _compacto else min(5.54, LARG_COL - 0.2)
    ALT_SELO  = 2.0 if _compacto else 2.5
    LARG_BARRAS = min(5.34, LARG_COL - 0.4)
    ALT_BARRAS = 2.24  # altura — proporção 2,39:1 (medida do codigo_de_barras.docx)

    def _fmt(run, tam=TAM_CORPO, bold=False):
        run.font.name = FONTE
        run.font.size = _Pt(tam)
        run.bold = bold

    def _tornar_imagem_flutuante_canto_superior_esquerdo(run, largura_coluna_cm, doc_pr_id=100):
        """Converte a imagem (recém-inserida em `run`) de inline pra ANCORADA
        (flutuante) no canto superior ESQUERDO do parágrafo, com o texto do
        próprio parágrafo contornando pela direita — igual ao que o Word
        gera quando você mesmo seleciona a imagem → Opções de Layout →
        'Com Disposição do Texto' → 'Quadrado' (wrapSquare), alinhada à
        esquerda da coluna. Precisa ser o PRIMEIRO run do parágrafo (antes do
        texto) pra âncora calcular a partir do início certo."""
        drawing = run._element.find(_qn('w:drawing'))
        inline = drawing.find(_qn('wp:inline'))
        filhos = {child.tag.split('}')[-1]: child for child in inline}
        extent = filhos['extent']
        docPr = filhos['docPr']
        cNvGraphicFramePr = filhos.get('cNvGraphicFramePr')
        graphic = filhos['graphic']

        anchor = _OxmlElement('wp:anchor')
        for _attr, _val in [('distT', '0'), ('distB', '0'), ('distL', '114300'), ('distR', '0'),
                             ('simplePos', '0'), ('relativeHeight', str(251659264 + doc_pr_id)),
                             ('behindDoc', '0'), ('locked', '0'), ('layoutInCell', '1'), ('allowOverlap', '1')]:
            anchor.set(_attr, _val)

        simplePos = _OxmlElement('wp:simplePos')
        simplePos.set('x', '0'); simplePos.set('y', '0')
        anchor.append(simplePos)

        positionH = _OxmlElement('wp:positionH')
        positionH.set('relativeFrom', 'column')
        alignH = _OxmlElement('wp:align')
        alignH.text = 'left'
        positionH.append(alignH)
        anchor.append(positionH)

        positionV = _OxmlElement('wp:positionV')
        positionV.set('relativeFrom', 'paragraph')
        alignV = _OxmlElement('wp:align')
        alignV.text = 'top'
        positionV.append(alignV)
        anchor.append(positionV)

        anchor.append(extent)

        effectExtent = _OxmlElement('wp:effectExtent')
        for _attr in ('l', 't', 'r', 'b'):
            effectExtent.set(_attr, '0')
        anchor.append(effectExtent)

        # wrapSquare ("Quadrado" no Word) — confirmado por você como o certo.
        # O "Através" seguia as partes transparentes do ícone redondo e
        # bagunçava o espaçamento do texto (espaços estranhos entre palavras).
        wrapSquare = _OxmlElement('wp:wrapSquare')
        wrapSquare.set('wrapText', 'right')
        anchor.append(wrapSquare)

        anchor.append(docPr)
        if cNvGraphicFramePr is not None:
            anchor.append(cNvGraphicFramePr)
        anchor.append(graphic)

        drawing.remove(inline)
        drawing.append(anchor)

    def _tornar_imagem_flutuante_canto_superior_direito(run, doc_pr_id=200, pos_h_cm=1.767, pos_v_cm=0.172):
        """Âncora flutuante no canto superior DIREITO da coluna (bateria/pilha).
        pos_h_cm: offset horizontal a partir da coluna (cm). Default ≈ 1.77 cm.
        pos_v_cm: offset vertical a partir do parágrafo (cm). Default ≈ 0.17 cm.
        wrapSquare wrapText="left" — texto flui à esquerda da imagem."""
        _EMU = 914400
        drawing = run._element.find(_qn('w:drawing'))
        inline = drawing.find(_qn('wp:inline'))
        filhos = {child.tag.split('}')[-1]: child for child in inline}
        extent = filhos['extent']
        docPr = filhos['docPr']
        cNvGraphicFramePr = filhos.get('cNvGraphicFramePr')
        graphic = filhos['graphic']

        anchor = _OxmlElement('wp:anchor')
        for _attr, _val in [('distT', '0'), ('distB', '0'), ('distL', '0'), ('distR', '114300'),
                             ('simplePos', '0'), ('relativeHeight', str(251658240 + doc_pr_id)),
                             ('behindDoc', '0'), ('locked', '0'), ('layoutInCell', '1'), ('allowOverlap', '1')]:
            anchor.set(_attr, _val)

        simplePos = _OxmlElement('wp:simplePos')
        simplePos.set('x', '0'); simplePos.set('y', '0')
        anchor.append(simplePos)

        positionH = _OxmlElement('wp:positionH')
        positionH.set('relativeFrom', 'column')
        posOffH = _OxmlElement('wp:posOffset')
        posOffH.text = str(int(pos_h_cm * _EMU))
        positionH.append(posOffH)
        anchor.append(positionH)

        positionV = _OxmlElement('wp:positionV')
        positionV.set('relativeFrom', 'paragraph')
        posOffV = _OxmlElement('wp:posOffset')
        posOffV.text = str(int(pos_v_cm * _EMU))
        positionV.append(posOffV)
        anchor.append(positionV)

        anchor.append(extent)

        effectExtent = _OxmlElement('wp:effectExtent')
        for _attr in ('l', 't', 'r', 'b'):
            effectExtent.set(_attr, '0')
        anchor.append(effectExtent)

        wrapSquare = _OxmlElement('wp:wrapSquare')
        wrapSquare.set('wrapText', 'left')
        anchor.append(wrapSquare)

        anchor.append(docPr)
        if cNvGraphicFramePr is not None:
            anchor.append(cNvGraphicFramePr)
        anchor.append(graphic)

        drawing.remove(inline)
        drawing.append(anchor)

    def _tornar_imagem_flutuante_xy(run, doc_pr_id=300, pos_h_cm=0.5, pos_v_cm=1.0, wrap_text='right'):
        """Âncora flutuante em posição X/Y absoluta (cm) — usada para logos de clientes.
        pos_h_cm: offset da esquerda da coluna. pos_v_cm: offset do topo do parágrafo.
        wrap_text: 'right' (texto flui à direita) ou 'left' (flui à esquerda)."""
        _EMU = 914400
        drawing = run._element.find(_qn('w:drawing'))
        inline = drawing.find(_qn('wp:inline'))
        filhos = {child.tag.split('}')[-1]: child for child in inline}
        extent = filhos['extent']
        docPr = filhos['docPr']
        cNvGraphicFramePr = filhos.get('cNvGraphicFramePr')
        graphic = filhos['graphic']

        anchor = _OxmlElement('wp:anchor')
        for _attr, _val in [('distT', '0'), ('distB', '0'), ('distL', '57150'), ('distR', '57150'),
                             ('simplePos', '0'), ('relativeHeight', str(251658240 + doc_pr_id)),
                             ('behindDoc', '0'), ('locked', '0'), ('layoutInCell', '1'), ('allowOverlap', '1')]:
            anchor.set(_attr, _val)

        simplePos = _OxmlElement('wp:simplePos')
        simplePos.set('x', '0'); simplePos.set('y', '0')
        anchor.append(simplePos)

        positionH = _OxmlElement('wp:positionH')
        positionH.set('relativeFrom', 'column')
        posOffH = _OxmlElement('wp:posOffset')
        posOffH.text = str(int(pos_h_cm * _EMU))
        positionH.append(posOffH)
        anchor.append(positionH)

        positionV = _OxmlElement('wp:positionV')
        positionV.set('relativeFrom', 'paragraph')
        posOffV = _OxmlElement('wp:posOffset')
        posOffV.text = str(int(pos_v_cm * _EMU))
        positionV.append(posOffV)
        anchor.append(positionV)

        anchor.append(extent)

        effectExtent = _OxmlElement('wp:effectExtent')
        for _attr in ('l', 't', 'r', 'b'):
            effectExtent.set(_attr, '0')
        anchor.append(effectExtent)

        wrapSquare = _OxmlElement('wp:wrapSquare')
        wrapSquare.set('wrapText', wrap_text)
        anchor.append(wrapSquare)

        anchor.append(docPr)
        if cNvGraphicFramePr is not None:
            anchor.append(cNvGraphicFramePr)
        anchor.append(graphic)

        drawing.remove(inline)
        drawing.append(anchor)

    def _adicionar_borda_superior(paragrafo):
        """Linha divisória preta acima do parágrafo, igual à do molde real
        (<w:pBdr><w:top w:val="single" w:sz="4" w:space="1" w:color="auto"/></w:pBdr>)."""
        pPr = paragrafo._p.get_or_add_pPr()
        pBdr = pPr.find(_qn('w:pBdr'))
        if pBdr is None:
            pBdr = _OxmlElement('w:pBdr')
            pPr.append(pBdr)
        top = _OxmlElement('w:top')
        top.set(_qn('w:val'), 'single')
        top.set(_qn('w:sz'), '4')
        top.set(_qn('w:space'), '1')
        top.set(_qn('w:color'), 'auto')
        pBdr.append(top)

    tabela = doc.add_table(rows=2, cols=2)
    tabela.style = 'Table Grid'
    tabela.autofit = False
    for row in tabela.rows:
        row.cells[0].width = _Cm(LARG_COL)
        row.cells[1].width = _Cm(LARG_COL)

    if altura_linha_cm:
        _twips = int(altura_linha_cm * 567)
        _trPr = tabela.rows[0]._tr.get_or_add_trPr()
        _trH = _OxmlElement('w:trHeight')
        _trH.set(_qn('w:val'), str(_twips))
        _trH.set(_qn('w:hRule'), 'atLeast')
        _trPr.append(_trH)

    # ---- ESQUERDA ----
    cell_esq = tabela.cell(0, 0)
    cell_esq.vertical_alignment = _VALIGN.TOP
    p0 = cell_esq.paragraphs[0]
    p0.paragraph_format.space_after = _Pt(0)
    if selo_png:
        p0.alignment = _ALIGN.LEFT
        p0.add_run().add_picture(_Bio(selo_png), width=_Cm(LARG_SELO), height=_Cm(ALT_SELO))

    # Logo do cliente: âncora flutuante ancorada em p0 (PRIMEIRO parágrafo da
    # coluna esquerda) para que pos_v_cm=0 corresponda ao TOPO da célula,
    # igual ao sistema de coordenadas do canvas de preview (V = do topo do label).
    if logo_png:
        _run_logo = p0.add_run()
        _run_logo.add_picture(_Bio(logo_png), width=_Cm(logo_largura_cm), height=_Cm(logo_altura_cm))
        _tornar_imagem_flutuante_xy(
            _run_logo, doc_pr_id=400,
            pos_h_cm=logo_pos_h_cm, pos_v_cm=logo_pos_v_cm,
            wrap_text='right'
        )

    def add_linha(cell, texto, tam=TAM_CORPO, bold_prefix=None, center=False, bold_all=False):
        texto = _proteger_quebras(texto)
        pp = cell.add_paragraph()
        pp.paragraph_format.space_after = _Pt(0)
        pp.paragraph_format.space_before = _Pt(0)
        if center:
            pp.alignment = _ALIGN.CENTER
        if bold_prefix:
            r1 = pp.add_run(bold_prefix); _fmt(r1, tam, bold=True)
            r2 = pp.add_run(texto); _fmt(r2, tam)
        else:
            r = pp.add_run(texto); _fmt(r, tam, bold=bold_all)
        _hifen_fixo_no_paragrafo(pp)
        return pp

    # Massa de modelar: a INDICAÇÃO sai da coluna direita (que fica com ATENÇÃO, CUIDADOS DE USO e
    # COMPOSIÇÃO) e vai para o fim da coluna esquerda, centralizada, depois do aviso de conta e ordem.
    _ind_esq_pendente = None
    if dados.get('tipo') == 'massa':
        _resto_dir = []
        for _b in dados['textos_direita']:
            if _ind_esq_pendente is None and re.sub(r'^\*+\s*', '', str(_b).strip()).upper().startswith('INDICAÇÃO'):
                _ind_esq_pendente = _b
            else:
                _resto_dir.append(_b)
        if _ind_esq_pendente is not None:
            dados = dict(dados)
            dados['textos_direita'] = _resto_dir

    if dados.get('solicitante_razao'):
        add_linha(cell_esq, "Solicitante da certificação:")
        add_linha(cell_esq, dados['solicitante_razao'])
        if dados.get('solicitante_endereco'):
            _cnpj_solic = f" / CNPJ: {dados['solicitante_cnpj']}" if dados.get('solicitante_cnpj') else ""
            add_linha(cell_esq, f"{dados['solicitante_endereco']}{_cnpj_solic}")
        elif dados.get('solicitante_cnpj'):
            add_linha(cell_esq, f"CNPJ: {dados['solicitante_cnpj']}")
        if dados.get('solicitante_sac'):
            add_linha(cell_esq, f"SAC: {dados['solicitante_sac']}")
    elif dados.get('solicitante_cnpj'):
        add_linha(cell_esq, "Solicitante da certificação:")
        add_linha(cell_esq, f"CNPJ: {dados['solicitante_cnpj']}")
    add_linha(cell_esq, dados['importador_razao'], bold_prefix="Importador: ")
    add_linha(cell_esq, dados['importador_endereco'])
    add_linha(cell_esq, f"CNPJ: {dados['importador_cnpj']} / Origem: {dados['origem']}")
    p_qtd = add_linha(cell_esq, f"Quantidade: {dados['quantidade']}")
    _adicionar_borda_superior(p_qtd)
    p_dtfab = add_linha(cell_esq, f"Data de Fabricação: {dados['data_fabricacao']} / Lote: {dados['lote']}")
    _adicionar_borda_superior(p_dtfab)
    add_linha(cell_esq, "Data de validade: Indeterminado")
    if dados.get('sac_imagem'):
        # cliente com imagem de SAC (ex.: AZUL): a imagem começa na MESMA linha do 'SAC:', logo depois dele;
        # a 2ª linha da imagem cai embaixo, alinhada com a 1ª.
        from PIL import Image as _PILi
        _larg_img = dados.get('sac_imagem_largura_cm') or 3.3
        try:
            _iw, _ih = _PILi.open(_Bio(dados['sac_imagem'])).size
            _alt_img = _larg_img * _ih / max(1, _iw)
        except Exception:
            _alt_img = 0.9
        _p_sac = add_linha(cell_esq, (f"SAC: {dados['sac']}".rstrip()) + " ")
        _r_img = _p_sac.add_run()
        _r_img.add_picture(_Bio(dados['sac_imagem']), width=_Cm(_larg_img))
        _inl = _r_img._r.find('.//' + _qn('wp:inline'))
        if _inl is not None:
            _inline_para_ancora(_inl, dados.get('sac_imagem_afast_cm') or 0.0)
        _p_sac.paragraph_format.space_after = _Pt(max(0.0, _alt_img - 0.30) * 28.35 + 3)
    else:
        add_linha(cell_esq, f"SAC: {dados['sac']}".rstrip())
    if dados.get('conta_e_ordem') and dados.get('tipo') != 'pilha':
        # Importação por conta e ordem de terceiros: aviso legal em letra menor, logo depois do SAC
        # (na etiqueta C/ Pilha ele vai embaixo do código de barras — ver mais abaixo)
        _p_ceo = add_linha(cell_esq, _TEXTO_CONTA_E_ORDEM, tam=6)
        _p_ceo.paragraph_format.space_before = _Pt(2)

    # ---- DIREITA ----
    cell_dir = tabela.cell(0, 1)
    cell_dir.vertical_alignment = _VALIGN.TOP

    def _preencher_bloco(pb, bloco):
        # Prefixos conhecidos: renderizados em TAM_PREFIXO (8,5pt) bold,
        # o restante do texto em TAM_CORPO (7pt) via markdown negrito normal.
        # Suporta texto armazenado como "ATENÇÃO: ..." ou "**ATENÇÃO:** ...".
        _PREFIXOS = ('ATENÇÃO:', 'INDICAÇÃO:', 'ADVERTÊNCIA:', 'ADVERTÊNCIA!',
                     'CUIDADOS DE USO:', 'COMPOSIÇÃO:')
        _bloco_restante = bloco
        _achou_pref = False
        for _pref in _PREFIXOS:
            # Verifica forma direta ("ATENÇÃO: ...") e forma markdown ("**ATENÇÃO:** ...")
            _pref_up = _pref.upper()
            _bloco_up = _bloco_restante.upper().lstrip()
            _offset = len(_bloco_restante) - len(_bloco_restante.lstrip())
            if _bloco_up.startswith(_pref_up):
                _run_pref = pb.add_run(_bloco_restante[_offset:_offset + len(_pref)] + ' ')
                _run_pref.font.name = FONTE
                _run_pref.font.size = _Pt(TAM_PREFIXO)
                _run_pref.bold = True
                _bloco_restante = _bloco_restante[_offset + len(_pref):].lstrip()
                _achou_pref = True
                break
            elif _bloco_up.startswith('**' + _pref_up):
                # Formato markdown: extrai texto real (sem os **)
                _run_pref = pb.add_run(_pref + ' ')
                _run_pref.font.name = FONTE
                _run_pref.font.size = _Pt(TAM_PREFIXO)
                _run_pref.bold = True
                # Remove o padrão **PREFIXO:** do início do bloco.
                # Tolera espaço antes do ** de fechamento ("**ATENÇÃO: **" e "**ATENÇÃO:**").
                _bloco_restante = re.sub(r'^\*\*\s*' + re.escape(_pref) + r'\s*\*\*\s*', '',
                                         _bloco_restante, flags=re.IGNORECASE).lstrip()
                _achou_pref = True
                break
        aplicar_markdown_negrito_no_paragrafo(pb, _bloco_restante)
        for run in pb.runs:
            if run.font.size is None:
                run.font.name = FONTE
                run.font.size = _Pt(TAM_CORPO)

    # ---- INDICAÇÃO da massa de modelar, no fim da coluna esquerda (centralizada) ----
    if _ind_esq_pendente:
        _p_ind = cell_esq.add_paragraph()
        _p_ind.alignment = _ALIGN.CENTER
        _p_ind.paragraph_format.space_before = _Pt(5)
        _p_ind.paragraph_format.space_after = _Pt(0)
        _preencher_bloco(_p_ind, _ind_esq_pendente)

    for _idx_bloco, bloco in enumerate(dados['textos_direita']):
        if _idx_bloco == 0:
            pb = cell_dir.paragraphs[0]
        else:
            pb = cell_dir.add_paragraph()
        pb.paragraph_format.space_after = _Pt(1)

        # Chorão (ícone -3 anos): imagem FLUTUANTE ancorada no canto superior
        # ESQUERDO do primeiro parágrafo (ATENÇÃO), com contorno "Quadrado"
        # (wrapSquare) — precisa ser o PRIMEIRO run do parágrafo, antes do
        # texto, senão a âncora calcula a partir do lugar errado.
        if _idx_bloco == 0 and chorao_png:
            _run_chorao = pb.add_run()
            _run_chorao.add_picture(_Bio(chorao_png), width=_Cm(0.95), height=_Cm(1.0))
            _tornar_imagem_flutuante_canto_superior_esquerdo(_run_chorao, LARG_COL)

        # Pilha/bateria: imagem FLUTUANTE ancorada no canto superior DIREITO
        # do parágrafo ADVERTÊNCIA (wrapSquare wrapText="left") — texto flui
        # à esquerda, imagem fica discreta no canto direito entre INDICAÇÃO e ADVERTÊNCIA.
        # Deve ser o PRIMEIRO run do parágrafo, antes do texto.
        _bloco_up_check = bloco.upper().lstrip().lstrip('*').lstrip()
        if pilha_png and dados.get('tipo') == 'pilha' and _bloco_up_check.startswith('ADVERTÊNCIA:'):
            _run_pilha = pb.add_run()
            _run_pilha.add_picture(_Bio(pilha_png), width=_Cm(pilha_largura_cm), height=_Cm(pilha_altura_cm))
            _tornar_imagem_flutuante_canto_superior_direito(
                _run_pilha, doc_pr_id=200,
                pos_h_cm=pilha_pos_h_cm, pos_v_cm=pilha_pos_v_cm
            )

        _preencher_bloco(pb, bloco)

    # Referência + nome + marca + código de barras: normalmente ficam na
    # coluna DIREITA (embaixo dos textos de ATENÇÃO/INDICAÇÃO/ADVERTÊNCIA),
    # centralizados. Na etiqueta C/Pilha esse bloco inteiro muda de COLUNA:
    # vai para a ESQUERDA, junto do selo/importador (não é só alinhamento).
    _bloco_na_esquerda = dados.get('tipo') == 'pilha'
    _cell_ref_barras = cell_esq if _bloco_na_esquerda else cell_dir
    _alinhamento_ref_barras = _ALIGN.CENTER  # sempre centralizado, independente da coluna

    # ---- Ajuste harmônico: com pouco texto na direita sobra vazio embaixo. Estima a altura
    # ocupada (Arial 7/8/8,5pt) e reparte a folga em respiros + código de barras maior. Nunca passa da
    # altura da linha (não faz a etiqueta crescer); com a coluna cheia a folga é ~0 e nada muda.
    _gap_ref_cm = 0.0
    _gap_barras_cm = 0.0
    _alt_barras_final = ALT_BARRAS
    if ajuste_harmonico and barcode_png and not _bloco_na_esquerda:
        _LARG_TXT = LARG_COL - 0.38  # largura útil da célula (margens de 0,19 cm)

        def _n_lin(_t, _cpl, _tam=TAM_CORPO, _neg=False, _pref=None, _lini=None, _nini=0):
            _m = _contar_linhas(_t, _tam, _LARG_TXT, _neg, _pref, _lini, _nini)
            if _m is not None:
                return _m
            return max(1, -(-len(re.sub(r'\*\*', '', str(_t))) // _cpl))  # sem fonte: média de caracteres

        _h_dir = 0.0
        for _ib, _bl in enumerate(dados['textos_direita']):
            _com_chorao = (_ib == 0 and chorao_png)
            _nl = _n_lin(_bl, 36, TAM_CORPO, False, TAM_PREFIXO,
                         (_LARG_TXT - 1.0) if _com_chorao else None, 3)
            _h_dir += 0.345 + (_nl - 1) * 0.284 + 0.035
        _h_dir += (0.106 + _n_lin((f"{dados['referencia']} - {dados['nome_curto']}" if dados['nome_curto'] else dados['referencia']), 30, TAM_REF, True) * 0.325
                   + 0.284 + 0.07 + ALT_BARRAS)

        _lin_esq = []
        if dados.get('solicitante_razao'):
            _lin_esq += ["Solicitante da certificação:", dados['solicitante_razao'],
                         f"{dados.get('solicitante_endereco', '')} / CNPJ: {dados.get('solicitante_cnpj', '')}"]
            if dados.get('solicitante_sac'):
                _lin_esq.append(f"SAC: {dados['solicitante_sac']}")
        elif dados.get('solicitante_cnpj'):
            _lin_esq += ["Solicitante da certificação:", f"CNPJ: {dados['solicitante_cnpj']}"]
        _lin_esq += [f"Importador: {dados['importador_razao']}", dados['importador_endereco'],
                     f"CNPJ: {dados['importador_cnpj']} / Origem: {dados['origem']}",
                     f"Quantidade: {dados['quantidade']}",
                     f"Data de Fabricação: {dados['data_fabricacao']} / Lote: {dados['lote']}",
                     "Data de validade: Indeterminado", f"SAC: {dados['sac']}"]
        _h_esq = (ALT_SELO if selo_png else 0.3) + sum(_n_lin(_proteger_quebras(_t), 43) for _t in _lin_esq) * 0.284 + 0.12
        if _ind_esq_pendente:
            _h_esq += _n_lin(_ind_esq_pendente, 40, TAM_CORPO, False, TAM_PREFIXO) * 0.284 + 0.18
        if dados.get('sac_imagem'):
            try:
                from PIL import Image as _PILimg
                _iw, _ih = _PILimg.open(_Bio(dados['sac_imagem'])).size
                _h_esq += max(0.0, (dados.get('sac_imagem_largura_cm') or 3.3) * _ih / max(1, _iw) - 0.30) + 0.11
            except Exception:
                _h_esq += 0.7
        if dados.get('conta_e_ordem'):
            _h_esq += _n_lin(_TEXTO_CONTA_E_ORDEM, 52, 6) * 0.243 + 0.07
        _altura_base = altura_linha_cm or 5.74
        # a linha nunca é menor que altura_linha_cm; da altura extra da esquerda uso só metade (margem de segurança)
        _orcamento = _altura_base + 0.8 * max(0.0, _h_esq - _altura_base) - 0.12
        _folga = _orcamento - _h_dir
        if _folga > 0.5:  # só quando a coluna está realmente vazia; etiqueta já cheia não muda
            # 1º o código de barras cresce (até +30%); o resto da folga vira respiro igual
            # antes do nome do produto e antes do código de barras (antes sobrava vazio embaixo).
            _cresc_barras = min(0.75, _folga * 0.45)
            _resto = max(0.0, _folga - _cresc_barras)
            _gap_ref_cm = min(0.80, _resto * 0.45)
            _gap_barras_cm = min(0.80, _resto * 0.45)
            _alt_barras_final = ALT_BARRAS + _cresc_barras

    pref = _cell_ref_barras.add_paragraph()
    pref.alignment = _alinhamento_ref_barras
    pref.paragraph_format.space_before = _Pt(3 + _gap_ref_cm * 28.35)
    pref.paragraph_format.space_after = _Pt(0)
    rref = pref.add_run(f"{dados['referencia']} - {dados['nome_curto']}" if dados['nome_curto'] else f"{dados['referencia']}")
    _fmt(rref, TAM_REF, bold=True)

    pmarca = _cell_ref_barras.add_paragraph()
    pmarca.alignment = _alinhamento_ref_barras
    pmarca.paragraph_format.space_after = _Pt(2 + _gap_barras_cm * 28.35)
    rmarca = pmarca.add_run(f"MARCA: {dados['marca']}")
    _fmt(rmarca, TAM_CORPO)

    _reduz_barras = 0.8 if (_bloco_na_esquerda and dados.get('conta_e_ordem')) else 1.0  # abre espaço p/ o aviso embaixo
    if barcode_png:
        pbar = _cell_ref_barras.add_paragraph()
        pbar.alignment = _alinhamento_ref_barras
        pbar.paragraph_format.space_after = _Pt(0)
        pbar.add_run().add_picture(_Bio(barcode_png), width=_Cm(LARG_BARRAS * _reduz_barras),
                                   height=_Cm(_alt_barras_final * _reduz_barras))
    if _bloco_na_esquerda and dados.get('conta_e_ordem'):
        _p_ceo = add_linha(cell_esq, _TEXTO_CONTA_E_ORDEM, tam=6)
        _p_ceo.paragraph_format.space_before = _Pt(2)

    # ---- RODAPÉ ----
    cell_rod = tabela.cell(1, 0).merge(tabela.cell(1, 1))
    prod = cell_rod.paragraphs[0]
    prod.alignment = _ALIGN.CENTER
    prod.paragraph_format.space_after = _Pt(0)
    prod.paragraph_format.space_before = _Pt(0)
    rrod = prod.add_run('"GUARDAR A EMBALAGEM POR CONTER INFORMAÇÕES IMPORTANTES"')
    _fmt(rrod, TAM_PREFIXO, bold=True)
    return tabela


# Quais categorias de texto se aplicam a cada tipo de etiqueta, e em que ordem
# aparecem no lado direito (mesma ordem observada nos modelos reais).
def item_tem_bolinha(item):
    """Regra de etiqueta: item cuja descrição tem a palavra BOLINHA (só ela: BOLA, BOLONA e
    BOLINHAS não contam) usa o texto de ATENÇÃO de bolinha. Olha a referência e o NOME do Excel."""
    txt = f"{item.get('referencia_full', '')} {item.get('nome', '')}".upper()
    return bool(re.search(r'(?<![A-ZÀ-Ü0-9])BOLINHA(?![A-ZÀ-Ü0-9])', txt))


def primeiro_titulo_sem_bolinha(titulos, tipo=None):
    """Posição do texto que vira o padrão da categoria. Regras:
    - o texto de BOLINHA nunca é o padrão (ele só entra nos itens com a palavra BOLINHA);
    - no tipo Massa de Modelar, prefere o texto cujo título é de massa de modelar (assim o padrão não é
      um texto de outro produto que calhou de vir primeiro na ordem alfabética)."""
    _bol = r'(?<![A-ZÀ-Ü0-9])BOLINHA(?![A-ZÀ-Ü0-9])'
    if tipo == 'massa':
        for _i, _t in enumerate(titulos):
            if 'MASSA' in str(_t).upper() and not re.search(_bol, str(_t).upper()):
                return _i
    for _i, _t in enumerate(titulos):
        if not re.search(_bol, str(_t).upper()):
            return _i
    return 0


def titulo_atencao_bolinha(df_atencao):
    """Título do texto de ATENÇÃO cadastrado para bolinha (o que tem a palavra BOLINHA no
    título), entre os textos de ATENÇÃO já filtrados do tipo. None se não houver."""
    if df_atencao is None or len(df_atencao) == 0:
        return None
    for _t in df_atencao['titulo']:
        if re.search(r'(?<![A-ZÀ-Ü0-9])BOLINHA(?![A-ZÀ-Ü0-9])', str(_t).upper()):
            return _t
    return None


def achar_titulo_bolinha(tipo):
    """Título do texto de ATENÇÃO de bolinha para a etiqueta do tipo dado. Procura no próprio
    tipo (C/ Pilha, Maquiagem...) e, se não houver, usa o do tipo Padrão (onde ele costuma estar
    cadastrado). Devolve (título, veio_do_padrao); (None, False) se não existir em lugar nenhum."""
    try:
        _t = titulo_atencao_bolinha(listar_textos_etiqueta(tipo=tipo, categoria='ATENÇÃO'))
        if _t:
            return _t, False
        if tipo != 'padrao':
            _t = titulo_atencao_bolinha(listar_textos_etiqueta(tipo='padrao', categoria='ATENÇÃO'))
            if _t:
                return _t, True
    except Exception:
        pass
    return None, False


CATEGORIAS_POR_TIPO_ETIQUETA = {
    'padrao': ['ATENÇÃO', 'INDICAÇÃO', 'ADVERTÊNCIA'],
    'pilha': ['ATENÇÃO', 'INDICAÇÃO', 'ADVERTÊNCIA'],
    'maquiagem': ['ATENÇÃO', 'INDICAÇÃO', 'ADVERTÊNCIA'],
    'massa': ['ATENÇÃO', 'INDICAÇÃO', 'CUIDADOS DE USO', 'COMPOSIÇÃO'],
}


def adicionar_texto_bolinha(textos_dir, item, tipo, textos_por_chave, idade_fmt):
    """Regra BOLINHA: o item que tem a palavra BOLINHA mantém a ATENÇÃO normal e recebe, logo depois
    dela, o texto de bolinha cadastrado (do próprio tipo ou, se não houver, do Padrão)."""
    if not item_tem_bolinha(item):
        return textos_dir
    titulo, do_padrao = achar_titulo_bolinha(tipo)
    if not titulo:
        return textos_dir
    conteudo = textos_por_chave.get(('padrao' if do_padrao else tipo, 'ATENÇÃO', titulo))
    if not conteudo:
        return textos_dir
    conteudo = preencher_idade_no_texto(conteudo, idade_fmt)
    if conteudo in textos_dir:  # já escolhido à mão na própria ATENÇÃO: não repete
        return textos_dir
    # texto de bolinha sem o título 'ATENÇÃO:' (ele continua o parágrafo da ATENÇÃO normal)
    _sem_titulo = re.sub(r'^\s*\*{0,2}\s*ATEN[ÇC][ÃA]O\s*:\s*\*{0,2}\s*', '', conteudo, flags=re.IGNORECASE).strip()
    blocos = list(textos_dir)
    for i, b in enumerate(blocos):
        if re.sub(r'^\*+\s*', '', str(b).strip()).upper().startswith('ATENÇÃO'):
            if _sem_titulo and _sem_titulo in b:  # já está dentro da ATENÇÃO
                return textos_dir
            _base = str(b).rstrip()
            if _base and _base[-1] not in '.!?':
                _base += '.'
            blocos[i] = f"{_base} {_sem_titulo}"
            return blocos
    # sem ATENÇÃO normal (ex.: +18m sem restrição): o texto de bolinha entra sozinho, com o título
    blocos.insert(0, conteudo)
    return blocos


def _montar_textos_direita(tipo, idade_formatada, titulos_escolhidos, textos_por_chave, idade_restritivo_fmt=None):
    """Monta a lista de blocos de texto do lado direito conforme o tipo de etiqueta.
    titulos_escolhidos: dict {categoria: titulo} com o texto escolhido pelo usuário
    pra esse item, em cada categoria aplicável ao tipo (None/'' pra pular a categoria).
    textos_por_chave: dict {(tipo, categoria, titulo): conteudo}, pré-montado a partir
    de listar_textos_etiqueta(). Preenche {IDADE} automaticamente.
    idade_restritivo_fmt: se informado, substitui {IDADE} em ATENÇÃO (restritivo).
    idade_formatada: substitui {IDADE} nas demais categorias (indicativo)."""
    # Categorias que usam a idade RESTRITIVA no {IDADE}
    _CATS_RESTRITIVO = {"ATENÇÃO", "ATENCAO"}
    blocos = []
    for categoria in CATEGORIAS_POR_TIPO_ETIQUETA.get(tipo, []):
        titulo = (titulos_escolhidos or {}).get(categoria)
        if not titulo:
            continue
        conteudo = textos_por_chave.get((tipo, categoria, titulo)) or textos_por_chave.get(('padrao', categoria, titulo))
        if conteudo:
            if categoria.upper() in _CATS_RESTRITIVO and idade_restritivo_fmt:
                blocos.append(preencher_idade_no_texto(conteudo, idade_restritivo_fmt))
            else:
                blocos.append(preencher_idade_no_texto(conteudo, idade_formatada))

    # fallback: se não houver textos escolhidos/cadastrados, avisa no próprio bloco
    if not blocos:
        blocos.append("**ATENÇÃO:** (cadastre e escolha os textos padrão na aba 'Textos padrão da etiqueta')")
    return blocos


def _html_preview_label(
    tem_pilha=False, pilha_pos_h=1.767, pilha_pos_v=0.172,
    logo_b64=None, logo_pos_h=0.5, logo_pos_v=1.0,
    textos=None
):
    """Retorna HTML com pré-visualização simplificada da etiqueta.
    Escala: 1 cm = 22 px. Coluna esquerda ≈ 8 cm, direita ≈ 10 cm."""
    S = 22  # px por cm
    COL_E = 8 * S   # coluna esquerda
    COL_D = 10 * S  # coluna direita
    ALT   = 9 * S   # altura total

    # blocos de texto direita (cores por categoria)
    _CORES = {'INDICAÇÃO': '#d4edda', 'ATENÇÃO': '#fff3cd',
              'ADVERTÊNCIA': '#f8d7da', 'default': '#e2e3e5'}
    _blocos_html = ''
    _bloco_tops = {}  # posição vertical aproximada de cada bloco
    _y = 0
    for bloco in (textos or ['INDICAÇÃO', 'ATENÇÃO', 'ADVERTÊNCIA']):
        cat = next((c for c in _CORES if bloco.upper().startswith(c)), 'default')
        _bloco_tops[cat] = _y
        _h = max(30, min(60, len(bloco) // 3))
        _cor = _CORES.get(cat, _CORES['default'])
        _label = bloco[:40] + ('…' if len(bloco) > 40 else '')
        _blocos_html += (
            f'<div style="background:{_cor};border:1px solid #ccc;border-radius:3px;'
            f'padding:3px 5px;margin-bottom:3px;font-size:9px;line-height:1.3;'
            f'height:{_h}px;overflow:hidden;box-sizing:border-box;">{_label}</div>'
        )
        _y += _h + 4

    # bateria (posição na coluna direita)
    _px_pilha_h = int(pilha_pos_h * S)
    _px_pilha_v = int(pilha_pos_v * S) + _bloco_tops.get('ADVERTÊNCIA', int(ALT * 0.55))
    _pilha_html = ''
    if tem_pilha:
        _pilha_html = (
            f'<div title="Imagem da pilha" style="position:absolute;'
            f'left:{_px_pilha_h}px;top:{_px_pilha_v}px;'
            f'width:22px;height:20px;background:#fd7e14;border-radius:50%;'
            f'display:flex;align-items:center;justify-content:center;'
            f'font-size:11px;z-index:10;box-shadow:0 1px 3px rgba(0,0,0,.3);">⚡</div>'
        )

    # logo (posição na coluna esquerda)
    _logo_html = ''
    if logo_b64:
        _px_logo_h = int(logo_pos_h * S)
        _px_logo_v = int(logo_pos_v * S)
        _logo_html = (
            f'<div title="Logo do cliente" style="position:absolute;'
            f'left:{_px_logo_h}px;top:{_px_logo_v}px;'
            f'width:44px;height:22px;z-index:10;box-shadow:0 1px 3px rgba(0,0,0,.2);">'
            f'<img src="data:image/png;base64,{logo_b64}" '
            f'style="width:100%;height:100%;object-fit:contain;"/></div>'
        )

    html = f"""
<div style="display:flex;border:2px solid #333;border-radius:4px;
            width:{COL_E+COL_D}px;height:{ALT}px;
            font-family:Arial,sans-serif;position:relative;overflow:hidden;">
  <!-- coluna esquerda -->
  <div style="width:{COL_E}px;min-width:{COL_E}px;height:{ALT}px;
              background:#f5f5f5;border-right:1px solid #aaa;
              padding:6px;box-sizing:border-box;position:relative;overflow:hidden;">
    <div style="background:#ccc;border-radius:2px;padding:2px 4px;
                font-size:8px;text-align:center;margin-bottom:4px;">SELO INMETRO</div>
    <div style="font-size:7px;color:#555;line-height:1.4;">
      Importador: ...<br>Endereço: ...<br>CNPJ: ...<br>Origem: ...
    </div>
    {_logo_html}
    <div style="position:absolute;bottom:8px;left:6px;right:6px;
                background:#ddd;height:18px;border-radius:2px;
                font-size:7px;text-align:center;line-height:18px;">||| CÓDIGO DE BARRAS |||</div>
  </div>
  <!-- coluna direita -->
  <div style="width:{COL_D}px;height:{ALT}px;padding:6px;
              box-sizing:border-box;position:relative;overflow:hidden;">
    {_blocos_html}
    {_pilha_html}
  </div>
</div>
<div style="font-size:10px;color:#666;margin-top:4px;">
  {'⚡ Pilha: H='+str(round(pilha_pos_h,2))+'cm  V='+str(round(pilha_pos_v,2))+'cm' if tem_pilha else ''}
  {'&nbsp;&nbsp;🏷 Logo: H='+str(round(logo_pos_h,2))+'cm  V='+str(round(logo_pos_v,2))+'cm' if logo_b64 else ''}
</div>
"""
    return html


def _html_drag_pilha_canvas(
    pilha_h_cm=1.767, pilha_v_cm=0.172, pilha_w_cm=1.0, pilha_hh_cm=0.95,
    pilha_b64=None,
    cliente_info=None, item_nome='', item_ref='', item_qtd='',
    textos_dir=None, tem_chorao=False, tipo_etiqueta='pilha',
):
    """Canvas HTML fiel ao layout real da etiqueta Word.
    Tabela 2 cols × 5.74cm cada + rodapé mesclado (Table Grid, Arial 7pt/8.5pt).
    Pilha: flutuante na col. direita — H da esq. da col., V do topo ADVERTÊNCIA."""
    S = 36               # px/cm  (≈ 91 dpi — fiel às proporções do Word)
    COL = int(5.74 * S)  # 206 px por coluna
    SEAL_W = min(int(5.54 * S), COL - 8)  # 199 px ≤ largura útil da célula
    SEAL_H = int(2.5  * S)   # 90 px
    BAR_W  = min(int(5.34 * S), COL - 8)  # 192 px
    BAR_H  = int(2.24 * S)   # 80 px

    px_h  = int(pilha_h_cm * S)
    px_w  = max(11, int(pilha_w_cm  * S))
    px_hh = max(11, int(pilha_hh_cm * S))
    ADV_FALLBACK = SEAL_H + 120          # estimativa antes do JS calcular
    px_v_init = ADV_FALLBACK + int(pilha_v_cm * S)

    def _esc(s):
        return str(s).replace('&','&amp;').replace('<','&lt;').replace('>','&gt;').replace('**','')

    ci = cliente_info or {}
    razao    = _esc(ci.get('razao_social', ''))
    cnpj     = _esc(ci.get('cnpj',         ''))
    endereco = _esc(ci.get('endereco',      ''))
    origem   = _esc(ci.get('origem',        ''))
    sac      = _esc(ci.get('sac',           ''))
    nome     = _esc(item_nome)
    ref      = _esc(item_ref)
    qtd      = _esc(item_qtd)

    if pilha_b64:
        pilha_inner = (
            f'<img src="data:image/png;base64,{pilha_b64}" '
            f'style="width:100%;height:100%;object-fit:contain;pointer-events:none;display:block">'
        )
    else:
        pilha_inner = (
            '<div style="width:100%;height:100%;background:#fd7e14;border-radius:50%;'
            'display:flex;align-items:center;justify-content:center;font-size:12px;'
            'pointer-events:none;color:#fff">⚡</div>'
        )

    # Bloco ref + marca + código de barras
    # Na etiqueta PILHA vai na col. esquerda; nos demais tipos vai na col. direita
    ref_barras = (
        f'<p style="font-family:Arial,sans-serif;font-size:11px;font-weight:bold;'
        f'text-align:center;margin:5px 0 1px">{ref} - {nome}</p>'
        f'<p style="font-family:Arial,sans-serif;font-size:9px;'
        f'text-align:center;margin:0 0 3px">MARCA: (marca)</p>'
        f'<div style="background:#ccc;width:{BAR_W}px;height:{BAR_H}px;max-width:100%;margin:0 auto;'
        f'display:flex;align-items:center;justify-content:center;font-size:8px;color:#555;'
        f'letter-spacing:3px;border:1px solid #999">||| CÓDIGO DE BARRAS |||</div>'
    )

    # ---- Coluna esquerda ----
    esq = (
        f'<div style="background:#d9d9d9;width:{SEAL_W}px;height:{SEAL_H}px;max-width:100%;'
        f'display:flex;align-items:center;justify-content:center;font-size:9px;color:#444;'
        f'border:1px solid #bbb;margin-bottom:3px">SELO INMETRO</div>'
        f'<p style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;margin:0 0 1px">'
        f'<b>Importador:</b> {razao}</p>'
        f'<p style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;margin:0 0 1px">'
        f'{endereco}</p>'
        f'<p style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;margin:0 0 1px">'
        f'CNPJ: {cnpj} / Origem: {origem}</p>'
        f'<p style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;margin:0 0 1px;'
        f'border-top:1px solid #888;padding-top:2px">Quantidade: {qtd}</p>'
        f'<p style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;margin:0 0 1px;'
        f'border-top:1px solid #888;padding-top:2px">Data de Fabricação: [data] / Lote: [lote]</p>'
        f'<p style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;margin:0 0 1px">'
        f'Data de validade: Indeterminado</p>'
        f'<p style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;margin:0">'
        f'SAC: {sac}</p>'
    )
    if tipo_etiqueta == 'pilha':
        esq += ref_barras

    # ---- Coluna direita: blocos de texto ----
    dir_html = ''
    adv_set = False

    if tem_chorao:
        dir_html += (
            '<div style="float:left;width:26px;height:28px;background:#444;border-radius:50%;'
            'display:flex;align-items:center;justify-content:center;font-size:6px;color:#fff;'
            'text-align:center;line-height:1.15;margin:0 3px 2px 0">-3<br>anos</div>'
        )

    if textos_dir:
        for idx, (cat, content) in enumerate(textos_dir):
            cont = _esc(content)
            is_adv = (cat.upper() == 'ADVERTÊNCIA')
            adv_id = ' id="adv-block"' if is_adv else ''
            if is_adv:
                adv_set = True
            bord = 'border-top:1px solid #888;padding-top:2px;margin-top:1px;' if idx > 0 else ''
            dir_html += (
                f'<p{adv_id} style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;'
                f'margin:0 0 2px;{bord}">'
                f'<b style="font-size:11px">{_esc(cat)}:</b> {cont}</p>\n'
            )
    else:
        dir_html += (
            '<p style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;'
            'margin:0 0 2px;min-height:28px">'
            '<b style="font-size:11px">ATENÇÃO:</b> (texto não selecionado)</p>\n'
            '<p style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;'
            'margin:0 0 2px;min-height:28px;border-top:1px solid #888;padding-top:2px">'
            '<b style="font-size:11px">INDICAÇÃO:</b> (texto não selecionado)</p>\n'
            '<p id="adv-block" style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;'
            'margin:0;min-height:28px;border-top:1px solid #888;padding-top:2px">'
            '<b style="font-size:11px">ADVERTÊNCIA:</b> (texto não selecionado)</p>\n'
        )
        adv_set = True

    if not adv_set:
        dir_html += '<p id="adv-block" style="height:0;margin:0"></p>\n'

    if tipo_etiqueta != 'pilha':
        dir_html += ref_barras

    footer = '&ldquo;GUARDAR A EMBALAGEM POR CONTER INFORMAÇÕES IMPORTANTES&rdquo;'

    return f"""<!DOCTYPE html><html><head><meta charset="utf-8">
<style>
*{{box-sizing:border-box;margin:0;padding:0}}
body{{font-family:Arial,sans-serif;background:#fff;padding:4px;user-select:none}}
#lbl{{border-collapse:collapse;table-layout:fixed;width:{COL*2+2}px}}
#lbl td{{border:1px solid #000;padding:3px 4px;vertical-align:top;position:relative;overflow:hidden;width:{COL}px}}
#foot{{text-align:center;font-family:Arial,sans-serif;font-size:11px;font-weight:bold;padding:3px 4px}}
#pg{{position:absolute;left:{px_h}px;top:{px_v_init}px;width:{px_w}px;height:{px_hh}px;cursor:move;border:2px dashed #e8710a;z-index:20}}
#rh{{position:absolute;bottom:-1px;right:-1px;width:12px;height:12px;background:#e8710a;cursor:se-resize}}
#cd{{font-size:11px;color:#b85800;font-family:monospace;margin-top:5px;padding:4px 8px;background:#fff8f0;border-radius:3px;border:1px solid #f5d0a9;display:inline-block}}
</style></head><body>
<table id="lbl">
<tr>
  <td id="cl">{esq}</td>
  <td id="cr">
    {dir_html}
    <div id="pg">{pilha_inner}<div id="rh"></div></div>
  </td>
</tr>
<tr><td colspan="2" id="foot">{footer}</td></tr>
</table>
<div id="cd">⚡ H=<b id="ch">{pilha_h_cm:.2f}</b>cm &nbsp; V=<b id="cv">{pilha_v_cm:.2f}</b>cm (do topo ADVERTÊNCIA) &nbsp; Largura=<b id="cw">{pilha_w_cm:.2f}</b>cm &nbsp; Altura=<b id="chh">{pilha_hh_cm:.2f}</b>cm
  &nbsp;&nbsp;<span style="color:#888;font-size:10px">⟲ arraste · alça laranja=redimensionar</span></div>
<script>
(function(){{
const S={S},CW={COL};
const el=document.getElementById('pg'),rh=document.getElementById('rh');
const cr=document.getElementById('cr');
const ch=document.getElementById('ch'),cv=document.getElementById('cv');
const cw=document.getElementById('cw'),chh=document.getElementById('chh');
let ADV={ADV_FALLBACK};
let dr=false,rs=false,sx,sy,sl,st2,sw,sh;
function fmt(n){{return(Math.round(n*20)/20).toFixed(2)}}
function upd(){{
  const l=parseInt(el.style.left)||0,t=parseInt(el.style.top)||0;
  ch.textContent=fmt(l/S);
  cv.textContent=fmt((t-ADV)/S);
  cw.textContent=fmt(el.offsetWidth/S);chh.textContent=fmt(el.offsetHeight/S);
}}
window.addEventListener('load',function(){{
  const advEl=document.getElementById('adv-block');
  if(advEl){{ADV=advEl.offsetTop;el.style.top=(ADV+Math.round({pilha_v_cm}*S))+'px';}}
  upd();
}});
el.addEventListener('mousedown',function(e){{
  if(e.target===rh)return;
  dr=true;sx=e.clientX;sy=e.clientY;
  sl=parseInt(el.style.left)||0;st2=parseInt(el.style.top)||0;
  e.preventDefault();
}});
rh.addEventListener('mousedown',function(e){{
  rs=true;sx=e.clientX;sy=e.clientY;sw=el.offsetWidth;sh=el.offsetHeight;
  e.preventDefault();e.stopPropagation();
}});
document.addEventListener('mousemove',function(e){{
  if(dr){{
    const crH=cr.offsetHeight;
    let nl=Math.max(0,Math.min(CW-el.offsetWidth-2,sl+(e.clientX-sx)));
    let nt=Math.max(ADV-S,Math.min(crH-el.offsetHeight-2,st2+(e.clientY-sy)));
    el.style.left=nl+'px';el.style.top=nt+'px';upd();
  }}else if(rs){{
    const crH=cr.offsetHeight;
    let nl=parseInt(el.style.left)||0,nt=parseInt(el.style.top)||0;
    let nw=Math.max(11,Math.min(CW-nl,sw+(e.clientX-sx)));
    let nh=Math.max(11,Math.min(crH-nt,sh+(e.clientY-sy)));
    el.style.width=nw+'px';el.style.height=nh+'px';upd();
  }}
}});
document.addEventListener('mouseup',function(){{dr=false;rs=false;}});
upd();
}})();
</script></body></html>"""


def _html_drag_logo_canvas(
    logo_b64, logo_h_cm=0.5, logo_v_cm=5.0, logo_w_cm=2.0, logo_hh_cm=1.0,
    tem_pilha=False, pilha_h_cm=1.767, pilha_v_cm=0.172,
    pilha_b64=None,
    cliente_info=None, item_nome='', item_ref='', item_qtd='',
    textos_dir=None, tem_chorao=False, tipo_etiqueta='padrao',
):
    """Canvas HTML fiel ao layout real da etiqueta Word.
    Tabela 2 cols × 5.74cm cada + rodapé mesclado (Table Grid, Arial 7pt/8.5pt).
    Logo: flutuante na col. esquerda — H da esq. da col., V do topo da col.
    Pilha (estático): indicador na col. direita na posição real (H da esq. col., V do topo ADVERTÊNCIA)."""
    S = 36               # px/cm  (≈ 91 dpi — fiel às proporções do Word)
    COL = int(5.74 * S)  # 206 px por coluna
    SEAL_W = min(int(5.54 * S), COL - 8)  # 199 px
    SEAL_H = int(2.5  * S)   # 90 px
    BAR_W  = min(int(5.34 * S), COL - 8)  # 192 px
    BAR_H  = int(2.24 * S)   # 80 px

    px_h   = int(logo_h_cm  * S)
    px_v   = int(logo_v_cm  * S)
    px_w   = max(11, int(logo_w_cm  * S))
    px_hh  = max(11, int(logo_hh_cm * S))
    # Pilha indicator (static): position in right col, V relative to ADVERTÊNCIA
    ADV_FALLBACK = SEAL_H + 120
    px_ph_init = int(pilha_h_cm * S)
    px_pv_init = ADV_FALLBACK + int(pilha_v_cm * S)
    PILHA_IND_W = 36   # ~1cm placeholder width for indicator
    PILHA_IND_H = 34   # ~0.95cm placeholder height

    def _esc(s):
        return str(s).replace('&','&amp;').replace('<','&lt;').replace('>','&gt;').replace('**','')

    ci = cliente_info or {}
    razao    = _esc(ci.get('razao_social', ''))
    cnpj     = _esc(ci.get('cnpj',         ''))
    endereco = _esc(ci.get('endereco',      ''))
    origem   = _esc(ci.get('origem',        ''))
    sac      = _esc(ci.get('sac',           ''))
    nome     = _esc(item_nome)
    ref      = _esc(item_ref)
    qtd      = _esc(item_qtd)

    # Bloco ref + barcode (pilha: col. esq; demais: col. dir.)
    ref_barras = (
        f'<p style="font-family:Arial,sans-serif;font-size:11px;font-weight:bold;'
        f'text-align:center;margin:5px 0 1px">{ref} - {nome}</p>'
        f'<p style="font-family:Arial,sans-serif;font-size:9px;'
        f'text-align:center;margin:0 0 3px">MARCA: (marca)</p>'
        f'<div style="background:#ccc;width:{BAR_W}px;height:{BAR_H}px;max-width:100%;margin:0 auto;'
        f'display:flex;align-items:center;justify-content:center;font-size:8px;color:#555;'
        f'letter-spacing:3px;border:1px solid #999">||| CÓDIGO DE BARRAS |||</div>'
    )

    # ---- Coluna esquerda ----
    esq = (
        f'<div style="background:#d9d9d9;width:{SEAL_W}px;height:{SEAL_H}px;max-width:100%;'
        f'display:flex;align-items:center;justify-content:center;font-size:9px;color:#444;'
        f'border:1px solid #bbb;margin-bottom:3px">SELO INMETRO</div>'
        f'<p style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;margin:0 0 1px">'
        f'<b>Importador:</b> {razao}</p>'
        f'<p style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;margin:0 0 1px">'
        f'{endereco}</p>'
        f'<p style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;margin:0 0 1px">'
        f'CNPJ: {cnpj} / Origem: {origem}</p>'
        f'<p style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;margin:0 0 1px;'
        f'border-top:1px solid #888;padding-top:2px">Quantidade: {qtd}</p>'
        f'<p style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;margin:0 0 1px;'
        f'border-top:1px solid #888;padding-top:2px">Data de Fabricação: [data] / Lote: [lote]</p>'
        f'<p style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;margin:0 0 1px">'
        f'Data de validade: Indeterminado</p>'
        f'<p style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;margin:0">'
        f'SAC: {sac}</p>'
    )
    if tipo_etiqueta == 'pilha':
        esq += ref_barras

    # ---- Coluna direita: blocos de texto ----
    dir_html = ''
    adv_set = False

    if tem_chorao:
        dir_html += (
            '<div style="float:left;width:26px;height:28px;background:#444;border-radius:50%;'
            'display:flex;align-items:center;justify-content:center;font-size:6px;color:#fff;'
            'text-align:center;line-height:1.15;margin:0 3px 2px 0">-3<br>anos</div>'
        )

    if textos_dir:
        for idx2, (cat, content) in enumerate(textos_dir):
            cont = _esc(content)
            is_adv = (cat.upper() == 'ADVERTÊNCIA')
            adv_id = ' id="adv-block"' if is_adv else ''
            if is_adv:
                adv_set = True
            bord = 'border-top:1px solid #888;padding-top:2px;margin-top:1px;' if idx2 > 0 else ''
            dir_html += (
                f'<p{adv_id} style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;'
                f'margin:0 0 2px;{bord}">'
                f'<b style="font-size:11px">{_esc(cat)}:</b> {cont}</p>\n'
            )
    else:
        dir_html += (
            '<p style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;'
            'margin:0 0 2px;min-height:28px">'
            '<b style="font-size:11px">ATENÇÃO:</b> (texto não selecionado)</p>\n'
            '<p style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;'
            'margin:0 0 2px;min-height:28px;border-top:1px solid #888;padding-top:2px">'
            '<b style="font-size:11px">INDICAÇÃO:</b> (texto não selecionado)</p>\n'
            '<p id="adv-block" style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;'
            'margin:0;min-height:28px;border-top:1px solid #888;padding-top:2px">'
            '<b style="font-size:11px">ADVERTÊNCIA:</b> (texto não selecionado)</p>\n'
        )
        adv_set = True

    if not adv_set:
        dir_html += '<p id="adv-block" style="height:0;margin:0"></p>\n'

    if tipo_etiqueta != 'pilha':
        dir_html += ref_barras

    # Pilha indicador estático na col. direita (não draggable aqui)
    if tem_pilha:
        if pilha_b64:
            pilha_ind_inner = (
                f'<img src="data:image/png;base64,{pilha_b64}" '
                f'style="width:100%;height:100%;object-fit:contain;display:block;pointer-events:none">'
            )
        else:
            pilha_ind_inner = (
                '<div style="width:100%;height:100%;background:#fd7e14;border-radius:50%;'
                'display:flex;align-items:center;justify-content:center;font-size:12px;'
                'color:#fff;pointer-events:none">⚡</div>'
            )
        dir_html += (
            f'<div id="pilha-ind" style="position:absolute;left:{px_ph_init}px;top:{px_pv_init}px;'
            f'width:{PILHA_IND_W}px;height:{PILHA_IND_H}px;border:2px dashed #e8710a;'
            f'opacity:0.7;z-index:10">{pilha_ind_inner}</div>'
        )

    footer = '&ldquo;GUARDAR A EMBALAGEM POR CONTER INFORMAÇÕES IMPORTANTES&rdquo;'

    return f"""<!DOCTYPE html><html><head><meta charset="utf-8">
<style>
*{{box-sizing:border-box;margin:0;padding:0}}
body{{font-family:Arial,sans-serif;background:#fff;padding:4px;user-select:none}}
#lbl{{border-collapse:collapse;table-layout:fixed;width:{COL*2+2}px}}
#lbl td{{border:1px solid #000;padding:3px 4px;vertical-align:top;position:relative;overflow:hidden;width:{COL}px}}
#foot{{text-align:center;font-family:Arial,sans-serif;font-size:11px;font-weight:bold;padding:3px 4px}}
#lg{{position:absolute;left:{px_h}px;top:{px_v}px;width:{px_w}px;height:{px_hh}px;cursor:move;border:2px dashed #007bff;z-index:20}}
#lg img{{width:100%;height:100%;object-fit:contain;pointer-events:none;display:block}}
#rh{{position:absolute;bottom:-1px;right:-1px;width:12px;height:12px;background:#007bff;cursor:se-resize}}
#cd{{font-size:11px;color:#1a6bcc;font-family:monospace;margin-top:5px;padding:4px 8px;background:#f0f7ff;border-radius:3px;border:1px solid #c8dcf5;display:inline-block}}
</style></head><body>
<table id="lbl">
<tr>
  <td id="cl">
    {esq}
    <div id="lg"><img src="data:image/png;base64,{logo_b64}"><div id="rh"></div></div>
  </td>
  <td id="cr">
    {dir_html}
  </td>
</tr>
<tr><td colspan="2" id="foot">{footer}</td></tr>
</table>
<div id="cd">🏷 H=<b id="ch">{logo_h_cm:.2f}</b>cm &nbsp; V=<b id="cv">{logo_v_cm:.2f}</b>cm &nbsp; Largura=<b id="cw">{logo_w_cm:.2f}</b>cm &nbsp; Altura=<b id="chh">{logo_hh_cm:.2f}</b>cm
  &nbsp;&nbsp;<span style="color:#888;font-size:10px">⟲ arraste · alça azul=redimensionar</span></div>
<script>
(function(){{
const S={S},CW={COL};
const el=document.getElementById('lg'),rh=document.getElementById('rh');
const cl=document.getElementById('cl');
const ch=document.getElementById('ch'),cv=document.getElementById('cv');
const cw=document.getElementById('cw'),chh=document.getElementById('chh');
const pi=document.getElementById('pilha-ind');
let ADV={ADV_FALLBACK};
let dr=false,rs=false,sx,sy,sl,st2,sw,sh;
function fmt(n){{return(Math.round(n*20)/20).toFixed(2)}}
function upd(){{
  const l=parseInt(el.style.left)||0,t=parseInt(el.style.top)||0;
  ch.textContent=fmt(l/S);cv.textContent=fmt(t/S);
  cw.textContent=fmt(el.offsetWidth/S);chh.textContent=fmt(el.offsetHeight/S);
}}
window.addEventListener('load',function(){{
  const advEl=document.getElementById('adv-block');
  if(advEl&&pi){{ADV=advEl.offsetTop;pi.style.top=(ADV+Math.round({pilha_v_cm}*S))+'px';}}
  upd();
}});
el.addEventListener('mousedown',function(e){{
  if(e.target===rh)return;
  dr=true;sx=e.clientX;sy=e.clientY;
  sl=parseInt(el.style.left)||0;st2=parseInt(el.style.top)||0;
  e.preventDefault();
}});
rh.addEventListener('mousedown',function(e){{
  rs=true;sx=e.clientX;sy=e.clientY;sw=el.offsetWidth;sh=el.offsetHeight;
  e.preventDefault();e.stopPropagation();
}});
document.addEventListener('mousemove',function(e){{
  if(dr){{
    const clH=cl.offsetHeight;
    let nl=Math.max(0,Math.min(CW-el.offsetWidth-2,sl+(e.clientX-sx)));
    let nt=Math.max(0,Math.min(clH-el.offsetHeight-2,st2+(e.clientY-sy)));
    el.style.left=nl+'px';el.style.top=nt+'px';upd();
  }}else if(rs){{
    const clH=cl.offsetHeight;
    let nl=parseInt(el.style.left)||0,nt=parseInt(el.style.top)||0;
    let nw=Math.max(11,Math.min(CW-nl,sw+(e.clientX-sx)));
    let nh=Math.max(11,Math.min(clH-nt,sh+(e.clientY-sy)));
    el.style.width=nw+'px';el.style.height=nh+'px';upd();
  }}
}});
document.addEventListener('mouseup',function(){{dr=false;rs=false;}});
upd();
}})();
</script></body></html>"""


def _html_drag_etiqueta_canvas(
    tipo_etiqueta='padrao',
    pilha_b64=None, pilha_h_cm=1.767, pilha_v_cm=0.172, pilha_w_cm=1.0, pilha_hh_cm=0.95,
    logo_b64=None, logo_h_cm=0.5, logo_v_cm=5.0, logo_w_cm=2.0, logo_hh_cm=1.0,
    cliente_info=None, item_nome='', item_ref='', item_qtd='',
    textos_dir=None, tem_chorao=False, item_idx=0,
    larg_cm=11.48, alt_cm=5.74,
):
    """Canvas unificado: pilha (col. direita) + logo (livre) ambos arrastáveis.
    Dimensões configuráveis via larg_cm/alt_cm, S=36px/cm. Só os elementos não-None aparecem."""
    S = 36
    COL = int((larg_cm / 2) * S)
    TBL_W = COL * 2 + 2
    WRAP_H = int(alt_cm * S)
    SEAL_W = min(int(5.54 * S), COL - 8)
    SEAL_H = int(2.5  * S)
    BAR_W  = min(int(5.34 * S), COL - 8)
    BAR_H  = int(2.24 * S)
    ADV_FALLBACK = SEAL_H + 120

    tem_pilha = pilha_b64 is not None
    tem_logo  = logo_b64  is not None

    px_ph = int(pilha_h_cm * S)
    px_pv_init = ADV_FALLBACK + int(pilha_v_cm * S)
    px_pw  = max(11, int(pilha_w_cm  * S))
    px_phh = max(11, int(pilha_hh_cm * S))
    pilha_left_init = COL + px_ph

    px_lh  = int(logo_h_cm  * S)
    px_lv  = int(logo_v_cm  * S)
    px_lw  = max(11, int(logo_w_cm  * S))
    px_lhh = max(11, int(logo_hh_cm * S))

    def _esc(s):
        return str(s).replace('&','&amp;').replace('<','&lt;').replace('>','&gt;').replace('**','')

    ci = cliente_info or {}
    razao    = _esc(ci.get('razao_social', ''))
    cnpj     = _esc(ci.get('cnpj',         ''))
    endereco = _esc(ci.get('endereco',      ''))
    origem   = _esc(ci.get('origem',        ''))
    sac      = _esc(ci.get('sac',           ''))
    nome     = _esc(item_nome)
    ref      = _esc(item_ref)
    qtd      = _esc(item_qtd)

    ref_barras = (
        f'<p style="font-family:Arial,sans-serif;font-size:11px;font-weight:bold;'
        f'text-align:center;margin:5px 0 1px">{ref} - {nome}</p>'
        f'<p style="font-family:Arial,sans-serif;font-size:9px;'
        f'text-align:center;margin:0 0 3px">MARCA: (marca)</p>'
        f'<div style="background:#ccc;width:{BAR_W}px;height:{BAR_H}px;max-width:100%;'
        f'margin:0 auto;display:flex;align-items:center;justify-content:center;'
        f'font-size:8px;color:#555;letter-spacing:3px;border:1px solid #999">'
        f'||| CÓDIGO DE BARRAS |||</div>'
    )

    esq = (
        f'<div style="background:#d9d9d9;width:{SEAL_W}px;height:{SEAL_H}px;max-width:100%;'
        f'display:flex;align-items:center;justify-content:center;font-size:9px;color:#444;'
        f'border:1px solid #bbb;margin-bottom:3px">SELO INMETRO</div>'
        f'<p style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;margin:0 0 1px">'
        f'<b>Importador:</b> {razao}</p>'
        f'<p style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;margin:0 0 1px">'
        f'{endereco}</p>'
        f'<p style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;margin:0 0 1px">'
        f'CNPJ: {cnpj} / Origem: {origem}</p>'
        f'<p style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;margin:0 0 1px;'
        f'border-top:1px solid #888;padding-top:2px">Quantidade: {qtd}</p>'
        f'<p style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;margin:0 0 1px;'
        f'border-top:1px solid #888;padding-top:2px">Data de Fabricação: [data] / Lote: [lote]</p>'
        f'<p style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;margin:0 0 1px">'
        f'Data de validade: Indeterminado</p>'
        f'<p style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;margin:0">'
        f'SAC: {sac}</p>'
    )
    # bc-measure: invisível mas reserva espaço real no layout da célula.
    # O JS mede sua posição e cria o #bc draggable sobre ele.
    if tipo_etiqueta == 'pilha':
        esq += f'<div id="bc-measure" style="visibility:hidden">{ref_barras}</div>'

    dir_html = ''
    adv_set = False
    if tem_chorao:
        dir_html += (
            '<div style="float:left;width:26px;height:28px;background:#444;border-radius:50%;'
            'display:flex;align-items:center;justify-content:center;font-size:6px;color:#fff;'
            'text-align:center;line-height:1.15;margin:0 3px 2px 0">-3<br>anos</div>'
        )
    if textos_dir:
        for idx2, (cat, content) in enumerate(textos_dir):
            cont = _esc(content)
            is_adv = (cat.upper() == 'ADVERTÊNCIA')
            adv_id = ' id="adv-block"' if is_adv else ''
            if is_adv:
                adv_set = True
            bord = 'border-top:1px solid #888;padding-top:2px;margin-top:1px;' if idx2 > 0 else ''
            dir_html += (
                f'<p{adv_id} style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;'
                f'margin:0 0 2px;{bord}"><b style="font-size:11px">{_esc(cat)}:</b> {cont}</p>\n'
            )
    else:
        dir_html += (
            '<p style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;'
            'margin:0 0 2px;min-height:28px"><b style="font-size:11px">ATENÇÃO:</b> (não selecionado)</p>\n'
            '<p style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;'
            'margin:0 0 2px;min-height:28px;border-top:1px solid #888;padding-top:2px">'
            '<b style="font-size:11px">INDICAÇÃO:</b> (não selecionado)</p>\n'
            '<p id="adv-block" style="font-family:Arial,sans-serif;font-size:9px;line-height:1.25;'
            'margin:0;min-height:28px;border-top:1px solid #888;padding-top:2px">'
            '<b style="font-size:11px">ADVERTÊNCIA:</b> (não selecionado)</p>\n'
        )
        adv_set = True
    if not adv_set:
        dir_html += '<p id="adv-block" style="height:0;margin:0"></p>\n'
    if tipo_etiqueta != 'pilha':
        dir_html += f'<div id="bc-measure" style="visibility:hidden">{ref_barras}</div>'

    footer = '&ldquo;GUARDAR A EMBALAGEM POR CONTER INFORMAÇÕES IMPORTANTES&rdquo;'

    # Draggable barcode element (always present; JS will show + position it)
    bc_el = (
        f'<div id="bc" style="position:absolute;left:0;top:0;cursor:move;'
        f'border:2px dashed #28a745;z-index:22;display:none">'
        f'{ref_barras}'
        f'<div id="bcrh" style="position:absolute;bottom:-1px;right:-1px;width:12px;'
        f'height:12px;background:#28a745;cursor:se-resize"></div></div>'
    )

    # Draggable pilha element (positioned over wrap)
    if tem_pilha:
        if pilha_b64:
            p_inner = (
                f'<img src="data:image/png;base64,{pilha_b64}" '
                f'style="width:100%;height:100%;object-fit:contain;pointer-events:none;display:block">'
            )
        else:
            p_inner = (
                '<div style="width:100%;height:100%;background:#fd7e14;border-radius:50%;'
                'display:flex;align-items:center;justify-content:center;font-size:12px;'
                'pointer-events:none;color:#fff">⚡</div>'
            )
        pilha_el = (
            f'<div id="pg" style="position:absolute;left:{pilha_left_init}px;top:{px_pv_init}px;'
            f'width:{px_pw}px;height:{px_phh}px;cursor:move;border:2px dashed #e8710a;z-index:20">'
            f'{p_inner}'
            f'<div id="prh" style="position:absolute;bottom:-1px;right:-1px;width:12px;'
            f'height:12px;background:#e8710a;cursor:se-resize"></div></div>'
        )
    else:
        pilha_el = ''

    # Draggable logo element (positioned over wrap, freely anywhere)
    if tem_logo:
        logo_el = (
            f'<div id="lg" style="position:absolute;left:{px_lh}px;top:{px_lv}px;'
            f'width:{px_lw}px;height:{px_lhh}px;cursor:move;border:2px dashed #007bff;z-index:21">'
            f'<img src="data:image/png;base64,{logo_b64}" '
            f'style="width:100%;height:100%;object-fit:contain;pointer-events:none;display:block">'
            f'<div id="lrh" style="position:absolute;bottom:-1px;right:-1px;width:12px;'
            f'height:12px;background:#007bff;cursor:se-resize"></div></div>'
        )
    else:
        logo_el = ''

    # Coordinate bar
    coord_parts = []
    if tem_pilha:
        coord_parts.append(
            f'⚡ H=<b id="pch">{pilha_h_cm:.2f}</b>cm &nbsp;'
            f'V=<b id="pcv">{pilha_v_cm:.2f}</b>cm &nbsp;'
            f'W=<b id="pcw">{pilha_w_cm:.2f}</b>cm &nbsp;'
            f'A=<b id="pca">{pilha_hh_cm:.2f}</b>cm'
        )
    if tem_logo:
        coord_parts.append(
            f'🏷 H=<b id="lch">{logo_h_cm:.2f}</b>cm &nbsp;'
            f'V=<b id="lcv">{logo_v_cm:.2f}</b>cm &nbsp;'
            f'W=<b id="lcw">{logo_w_cm:.2f}</b>cm &nbsp;'
            f'A=<b id="lca">{logo_hh_cm:.2f}</b>cm'
        )
    _label_dims = f'📐 <b id="clw">{larg_cm:.2f}</b>×<b id="clh">{alt_cm:.2f}</b>cm'
    coord_html = (' &nbsp;|&nbsp; '.join(coord_parts) + (' &nbsp;|&nbsp; ' if coord_parts else '')) + _label_dims
    coord_color = '#1a6bcc' if not tem_pilha else ('#b85800' if not tem_logo else '#333')

    return f"""<!DOCTYPE html><html><head><meta charset="utf-8">
<style>
*{{box-sizing:border-box;margin:0;padding:0}}
body{{font-family:Arial,sans-serif;background:#fff;padding:4px;user-select:none}}
#lbl{{border-collapse:collapse;table-layout:fixed;width:100%}}
#lbl td{{border:1px solid #000;padding:3px 4px;vertical-align:top;overflow:hidden;width:50%;word-break:break-word}}
#foot{{text-align:center;font-family:Arial,sans-serif;font-size:11px;font-weight:bold;padding:3px 4px}}
#wrap{{position:relative;display:inline-block;resize:both;overflow:hidden;width:{TBL_W}px;min-width:200px;min-height:80px}}
#bc{{position:absolute;cursor:move;border:2px dashed #28a745;z-index:22;display:none}}
#bcrh{{position:absolute;bottom:-1px;right:-1px;width:12px;height:12px;background:#28a745;cursor:se-resize}}
#cd{{font-size:11px;color:{coord_color};font-family:monospace;margin-top:4px;padding:3px 7px;
  background:#f8f8f8;border-radius:3px;border:1px solid #ddd;display:inline-block}}
</style></head><body>
<div id="wrap">
<table id="lbl">
<tr>
  <td id="cl">{esq}</td>
  <td id="cr">{dir_html}</td>
</tr>
<tr><td colspan="2" id="foot">{footer}</td></tr>
</table>
{pilha_el}{logo_el}{bc_el}
</div>
<div id="cd">{coord_html}
  &nbsp;&nbsp;<span style="color:#888;font-size:10px">arraste · alça=redimensionar</span></div>
<script>
(function(){{
const S={S},ITEM_IDX={item_idx};
let COL={COL},TBL_W={TBL_W},WRAP_H={WRAP_H};
const wrap=document.getElementById('wrap');
let ADV={ADV_FALLBACK};
// Sync TBL_W/COL/WRAP_H when user resizes; skip initial fires, send only on user resize
if(window.ResizeObserver){{
  var _rsTimer=null,_rsSkip=2;
  new ResizeObserver(function(entries){{
    var r=entries[0].contentRect;
    TBL_W=r.width; WRAP_H=r.height; COL=TBL_W/2;
    var clwEl=document.getElementById('clw'),clhEl=document.getElementById('clh');
    if(clwEl)clwEl.textContent=(TBL_W/S).toFixed(2);
    if(clhEl)clhEl.textContent=(WRAP_H/S).toFixed(2);
    if(_rsSkip>0){{_rsSkip--;return;}}
    clearTimeout(_rsTimer);
    _rsTimer=setTimeout(function(){{
      window.parent.postMessage({{type:'etiq_pos',idx:ITEM_IDX,
        json:JSON.stringify({{label_w:+(TBL_W/S).toFixed(2),label_h:+(WRAP_H/S).toFixed(2)}})}},'*');
    }},400);
  }}).observe(wrap);
}}
function fmt(n){{return(Math.round(n*20)/20).toFixed(2)}}

// Shared drag state: only one element active at a time
let cur=null; // {{el,mode,sx,sy,sl,st,sw,sh,upd,minL,maxLfn,minT,maxTfn}}

function startDrag(el,e,upd,minL,maxLfn,minT,maxTfn){{
  cur={{el,mode:'d',sx:e.clientX,sy:e.clientY,
    sl:parseInt(el.style.left)||0,st:parseInt(el.style.top)||0,
    upd,minL,maxLfn,minT,maxTfn}};
  e.preventDefault();
}}
function startResize(el,e,upd,minL,maxLfn,minT,maxTfn){{
  cur={{el,mode:'r',sx:e.clientX,sy:e.clientY,
    sl:parseInt(el.style.left)||0,st:parseInt(el.style.top)||0,
    sw:el.offsetWidth,sh:el.offsetHeight,
    upd,minL,maxLfn,minT,maxTfn}};
  e.preventDefault();e.stopPropagation();
}}
document.addEventListener('mousemove',function(e){{
  if(!cur)return;
  const wH=wrap.offsetHeight;
  if(cur.mode==='d'){{
    let nl=Math.max(cur.minL,Math.min(cur.maxLfn()-cur.el.offsetWidth-2,cur.sl+(e.clientX-cur.sx)));
    let nt=Math.max(cur.minT,Math.min(wH-cur.el.offsetHeight-2,cur.st+(e.clientY-cur.sy)));
    cur.el.style.left=nl+'px';cur.el.style.top=nt+'px';cur.upd();
  }}else{{
    let nl=parseInt(cur.el.style.left)||0,nt=parseInt(cur.el.style.top)||0;
    let nw=Math.max(11,Math.min(TBL_W-nl,cur.sw+(e.clientX-cur.sx)));
    let nh=Math.max(11,Math.min(wH-nt,cur.sh+(e.clientY-cur.sy)));
    cur.el.style.width=nw+'px';cur.el.style.height=nh+'px';cur.upd();
  }}
}});
document.addEventListener('mouseup',function(){{
  if(cur){{
    var pgEl=document.getElementById('pg'),lgEl=document.getElementById('lg');
    var msg={{type:'etiq_pos',idx:ITEM_IDX}};
    if(pgEl){{
      var pl=parseInt(pgEl.style.left)||0,pt=parseInt(pgEl.style.top)||0;
      msg.pilha_h=+((pl-COL)/S).toFixed(2);
      msg.pilha_v=+((pt-ADV)/S).toFixed(2);
      msg.pilha_w=+(pgEl.offsetWidth/S).toFixed(2);
      msg.pilha_hh=+(pgEl.offsetHeight/S).toFixed(2);
    }}
    if(lgEl){{
      var ll=parseInt(lgEl.style.left)||0,lt=parseInt(lgEl.style.top)||0;
      msg.logo_h=+(ll/S).toFixed(2);
      msg.logo_v=+(lt/S).toFixed(2);
      msg.logo_w=+(lgEl.offsetWidth/S).toFixed(2);
      msg.logo_hh=+(lgEl.offsetHeight/S).toFixed(2);
    }}
    var posJson=JSON.stringify({{
      logo_h:msg.logo_h,logo_v:msg.logo_v,logo_w:msg.logo_w,logo_hh:msg.logo_hh,
      pilha_h:msg.pilha_h,pilha_v:msg.pilha_v,pilha_w:msg.pilha_w,pilha_hh:msg.pilha_hh,
      label_w:+(TBL_W/S).toFixed(2),label_h:+(wrap.offsetHeight/S).toFixed(2)
    }});
    window.parent.postMessage({{type:'etiq_pos',idx:ITEM_IDX,json:posJson}},'*');
  }}
  cur=null;
}});

// --- Pilha ---
(function(){{
  const el=document.getElementById('pg');if(!el)return;
  const rh=document.getElementById('prh');
  const pch=document.getElementById('pch'),pcv=document.getElementById('pcv');
  const pcw=document.getElementById('pcw'),pca=document.getElementById('pca');
  function upd(){{
    const l=parseInt(el.style.left)||0,t=parseInt(el.style.top)||0;
    if(pch)pch.textContent=fmt((l-COL)/S);
    if(pcv)pcv.textContent=fmt((t-ADV)/S);
    if(pcw)pcw.textContent=fmt(el.offsetWidth/S);
    if(pca)pca.textContent=fmt(el.offsetHeight/S);
  }}
  el.addEventListener('mousedown',function(e){{
    if(e.target===rh)return;
    startDrag(el,e,upd,COL,()=>TBL_W,0,()=>9999);
  }});
  if(rh)rh.addEventListener('mousedown',function(e){{
    startResize(el,e,upd,COL,()=>TBL_W,0,()=>9999);
  }});
  upd();
}})();

// --- Logo ---
(function(){{
  const el=document.getElementById('lg');if(!el)return;
  const rh=document.getElementById('lrh');
  const lch=document.getElementById('lch'),lcv=document.getElementById('lcv');
  const lcw=document.getElementById('lcw'),lca=document.getElementById('lca');
  function upd(){{
    const l=parseInt(el.style.left)||0,t=parseInt(el.style.top)||0;
    if(lch)lch.textContent=fmt(l/S);
    if(lcv)lcv.textContent=fmt(t/S);
    if(lcw)lcw.textContent=fmt(el.offsetWidth/S);
    if(lca)lca.textContent=fmt(el.offsetHeight/S);
  }}
  el.addEventListener('mousedown',function(e){{
    if(e.target===rh)return;
    startDrag(el,e,upd,0,()=>TBL_W,0,()=>9999);
  }});
  if(rh)rh.addEventListener('mousedown',function(e){{
    startResize(el,e,upd,0,()=>TBL_W,0,()=>9999);
  }});
  upd();
}})();

// --- Barcode (visual-only, livre) ---
(function(){{
  const el=document.getElementById('bc');if(!el)return;
  const rh=document.getElementById('bcrh');
  function upd(){{}}  // visual only, no coord display
  el.addEventListener('mousedown',function(e){{
    if(e.target===rh)return;
    startDrag(el,e,upd,0,()=>TBL_W,0,()=>9999);
  }});
  if(rh)rh.addEventListener('mousedown',function(e){{
    startResize(el,e,upd,0,()=>TBL_W,0,()=>9999);
  }});
}})();

// ADV recalc + BC overlay positioning after layout
window.addEventListener('load',function(){{
  const advEl=document.getElementById('adv-block');
  if(advEl){{
    const wR=wrap.getBoundingClientRect(),aR=advEl.getBoundingClientRect();
    ADV=aR.top-wR.top;
    const pg=document.getElementById('pg');
    if(pg){{
      pg.style.top=(ADV+Math.round({pilha_v_cm}*S))+'px';
      const pch=document.getElementById('pch'),pcv=document.getElementById('pcv');
      const l=parseInt(pg.style.left)||0,t=parseInt(pg.style.top)||0;
      if(pch)pch.textContent=fmt((l-COL)/S);
      if(pcv)pcv.textContent=fmt((t-ADV)/S);
    }}
  }}
  // Position #bc over its invisible #bc-measure placeholder
  const bcm=document.getElementById('bc-measure');
  const bc=document.getElementById('bc');
  if(bcm&&bc){{
    const wR=wrap.getBoundingClientRect(),mR=bcm.getBoundingClientRect();
    bc.style.left=(mR.left-wR.left-2)+'px';
    bc.style.top=(mR.top-wR.top-2)+'px';
    bc.style.width=(mR.width+4)+'px';
    bc.style.height=(mR.height+4)+'px';
    bc.style.display='block';
  }}
}});
}})();
</script></body></html>"""


def _hash_modelo_selo(variante):
    import hashlib as _hl
    m = buscar_modelo_selo(variante)
    if not m or not m.get("docx"):
        return None
    return _hl.sha1(bytes(m["docx"])).hexdigest()


def _selo_cache_buscar(variante, registro, hash_modelo):
    try:
        row = cursor.execute(
            "SELECT png FROM cache_selo_png WHERE variante=? AND registro=? AND hash_modelo=?",
            (variante, registro, hash_modelo)).fetchone()
        return bytes(row[0]) if row and row[0] else None
    except Exception:
        return None


def _selo_cache_gravar(variante, registro, hash_modelo, png):
    try:
        cursor.execute(
            "INSERT OR REPLACE INTO cache_selo_png (variante, registro, hash_modelo, png) VALUES (?,?,?,?)",
            (variante, registro, hash_modelo, png))
        commit_seguro()
    except Exception:
        pass


_PRAZO_SELOS_SEG = 1200  # a geração espera TODOS os selos ficarem prontos (só entrega no fim); 20 min é só trava de segurança
_SELO_MEM = {}          # (variante, registro, hash_modelo) -> png
_SELO_THREADS = []
_SELO_AGENDADOS = set()
_SELO_DIAG = []         # últimos motivos de falha da conversão (mostrados nos avisos)
_SELO_STATUS = {'fase': ''}  # o que o worker está fazendo agora (mostrado na barra)
import threading as _threading_selos
_SELO_CONV_LOCK = _threading_selos.Lock()


def _log_geracao(msg):
    try:
        import os as _o, datetime as _d
        _pasta = _o.path.dirname(_o.path.abspath(__file__))
        with open(_o.path.join(_pasta, "log_geracao.txt"), "a", encoding="utf-8") as _f:
            _f.write(f"[{_d.datetime.now():%d/%m %H:%M:%S}] {msg}\n")
    except Exception:
        pass


def _png_selo_recortado(caminho_png):
    from PIL import Image as _Img, ImageOps as _IO
    from io import BytesIO as _Bio
    img = _Img.open(caminho_png)
    bbox = _IO.invert(img.convert("RGB")).getbbox()
    if bbox:
        img = img.crop(bbox)
    out = _Bio()
    img.save(out, format="PNG")
    return out.getvalue()


_SELO_UNO_FALHOU = [False]  # se o UNO não funcionou nesta máquina, não perde tempo tentando de novo


def _worker_converter_selos(itens, soffice):
    """Roda em thread (nunca mexe no banco). itens: lista de (chave3, docx_bytes).
    1) lote UNO (rápido, 1 tentativa curta); 2) o MÉTODO ANTIGO (um LibreOffice isolado
    por selo — o que sempre funcionou nesta instalação), UM por vez (em paralelo dá erro 81)."""
    import tempfile as _tmp, os as _os, shutil as _sh
    try:
        with _SELO_CONV_LOCK:
            pend = [(k, d) for k, d in itens if k not in _SELO_MEM]
            if not pend:
                return
            _SELO_DIAG.clear()

            if not _SELO_UNO_FALHOU[0]:
                pasta = _tmp.mkdtemp(prefix="cxml_etq_lote_")
                try:
                    jobs, cam = [], {}
                    for i, (k, d) in enumerate(pend):
                        dp = _os.path.join(pasta, f"selo_{i}.docx")
                        with open(dp, "wb") as f:
                            f.write(d)
                        jobs.append((dp, dp[:-5] + ".png", "writer_png_Export"))
                        cam[k] = (dp, dp[:-5] + ".png")
                    _SELO_STATUS['fase'] = "tentando a conexão rápida com o LibreOffice"
                    _log_geracao(f"Selos: lote UNO, {len(jobs)} arquivos")
                    lg = []
                    try:
                        _converter_lote_via_uno_listener(
                            jobs, soffice, _log=lg, timeout=min(60, max(30, 2 * len(jobs))))
                    except Exception as e:
                        _log_geracao(f"Selos: exceção no lote UNO: {type(e).__name__}: {e}")
                    for linha in lg:
                        _log_geracao("  " + linha)
                    for k, (dp, pp) in cam.items():
                        if _os.path.exists(pp):
                            try:
                                _SELO_MEM[k] = _png_selo_recortado(pp)
                            except Exception:
                                pass
                    feitos = sum(1 for k in cam if k in _SELO_MEM)
                    _log_geracao(f"Selos: UNO deu {feitos} de {len(cam)}")
                    if feitos == 0:
                        _SELO_UNO_FALHOU[0] = True
                        _SELO_DIAG.append("conexão rápida (UNO) não funcionou — usando o método antigo")
                finally:
                    _sh.rmtree(pasta, ignore_errors=True)

            restantes = [(k, d) for k, d in pend if k not in _SELO_MEM]
            if restantes:
                import time as _t
                total = len(pend)
                _SELO_STATUS['fase'] = "limpando o LibreOffice antes de converter"
                # Um LibreOffice vivo (inclusive o listener da tentativa rápida) causa o erro 81
                _matar_processos_libreoffice()
                _t.sleep(1.5)
                _log_geracao(f"Selos: método antigo, {len(restantes)} selos, um por vez")
                falhas_seguidas = 0
                for k, d in restantes:
                    feitos = sum(1 for kk, _ in pend if kk in _SELO_MEM)
                    _SELO_STATUS['fase'] = f"convertendo um por um com o LibreOffice ({feitos}/{total})"
                    png = None
                    for tent in (1, 2):
                        erros = []
                        png = _selo_docx_para_png_metodo_antigo(d, soffice, coletar_erro=erros, timeout_s=60)
                        if png:
                            break
                        msg = str(erros[0])[:120] if erros else "sem detalhe"
                        _log_geracao(f"Selos: falha ({k[1]}) tentativa {tent}: {msg}")
                        if msg not in _SELO_DIAG:
                            _SELO_DIAG.append(msg)
                        if tent == 1:
                            _matar_processos_libreoffice()
                            _t.sleep(1.5)
                    if png:
                        _SELO_MEM[k] = png
                        falhas_seguidas = 0
                    else:
                        falhas_seguidas += 1
                        if falhas_seguidas >= 3:
                            _SELO_DIAG.append("3 falhas seguidas — conversão interrompida")
                            _log_geracao("Selos: 3 falhas seguidas, abortando")
                            break
                _log_geracao(f"Selos: método antigo terminou: {sum(1 for k, _ in pend if k in _SELO_MEM)} de {total}")
    except Exception as e:
        _log_geracao(f"Selos: erro no worker: {type(e).__name__}: {e}")
        _SELO_DIAG.append(f"erro: {type(e).__name__}: {e}")
    finally:
        for k, _d in itens:
            _SELO_AGENDADOS.discard(k)
        _SELO_STATUS['fase'] = ""
        _log_geracao("Selos: worker terminou")


def _selos_prontos_e_faltantes(chaves):
    """Retorna ({(var,reg): png}, [(var,reg,hash) que faltam]). Procura na memória e no cache do banco."""
    prontos, faltam, hashes = {}, [], {}
    for cv, cr in chaves:
        if cv not in hashes:
            hashes[cv] = _hash_modelo_selo(cv)
        h = hashes[cv]
        if not h:
            continue
        png = _SELO_MEM.get((cv, cr, h))
        if png:
            _selo_cache_gravar(cv, cr, h, png)
        else:
            png = _selo_cache_buscar(cv, cr, h)
        if png:
            prontos[(cv, cr)] = png
        else:
            faltam.append((cv, cr, h))
    return prontos, faltam


def _agendar_selos(faltam, soffice):
    """Dispara a conversão dos selos que faltam em segundo plano (não espera)."""
    itens = []
    for cv, cr, h in faltam:
        k = (cv, cr, h)
        if k in _SELO_MEM or k in _SELO_AGENDADOS:
            continue
        docx_b = gerar_selo_com_registro(cv, cr)
        if docx_b:
            itens.append((k, docx_b))
    if not itens:
        return
    for k, _ in itens:
        _SELO_AGENDADOS.add(k)
    th = _threading_selos.Thread(target=_worker_converter_selos, args=(itens, soffice), daemon=True)
    try:
        from streamlit.runtime.scriptrunner import add_script_run_ctx
        add_script_run_ctx(th)
    except Exception:
        pass
    _SELO_THREADS[:] = [t for t in _SELO_THREADS if t.is_alive()] + [th]
    th.start()


def _aguardar_selos(prazo, chaves3=None, progresso=None):
    """Espera os workers até `prazo` s, avisando o andamento. Para cedo se tudo ficou pronto."""
    import time as _t
    ini = _t.time()
    while _t.time() - ini < prazo:
        vivos = [t for t in _SELO_THREADS if t.is_alive()]
        if not vivos:
            break
        if chaves3 and all(k in _SELO_MEM for k in chaves3):
            break
        if progresso:
            n = sum(1 for k in (chaves3 or []) if k in _SELO_MEM)
            progresso(f"Selos {n}/{len(chaves3 or [])} — {_SELO_STATUS.get('fase') or 'convertendo'} "
                      f"({int(_t.time() - ini)}s)")
        _t.sleep(1.0)
    return any(t.is_alive() for t in _SELO_THREADS)


def _chaves_selos(pares):
    """pares: [(item, variante)] -> lista única de (variante, registro DA PLANILHA) que precisam de selo."""
    chaves = []
    for item, variante in pares:
        reg = re.sub(r'\s', '', item.get('registro', '') or '')
        if reg and buscar_modelo_selo(variante):
            chaves.append((variante, reg))
    return list(dict.fromkeys(chaves))


def _pre_converter_selos_em_lote(chaves, soffice, prazo=None, progresso=None):
    """Garante os selos: cache (memória/banco) + conversão em segundo plano esperando no
    máximo `prazo` s. Retorna ({(var,reg): png}, pendentes[(var,reg)], ainda_rodando)."""
    prazo = _PRAZO_SELOS_SEG if prazo is None else prazo
    prontos, faltam = _selos_prontos_e_faltantes(chaves)
    if not faltam:
        return prontos, [], False
    _agendar_selos(faltam, soffice)
    vivo = _aguardar_selos(prazo, [(cv, cr, h) for cv, cr, h in faltam], progresso)
    prontos2, faltam2 = _selos_prontos_e_faltantes(chaves)
    return prontos2, [(cv, cr) for cv, cr, _h in faltam2], vivo


def _gerar_lote_etiquetas(itens_config, cliente, origem, solicitante_cnpj, data_fab, lote,
                          cliente_base_registro, chorao_png_bytes=None, pilha_png_bytes=None,
                          chorao18_png_bytes=None, progresso=None, conta_e_ordem=False):
    """Gera o Word com todas as etiquetas. O registro vem da BASE (tabela registros),
    buscado por fábrica+família, avisando se não bater com o Excel.
    cliente_base_registro: qual base usar pra buscar o registro (ex: 'BOLSA' ou o cliente escolhido)."""
    from docx import Document as _Doc
    from docx.shared import Cm as _Cm, Pt as _Pt
    from io import BytesIO as _Bio

    avisos = []
    soffice = _localizar_soffice()
    import os as _os_diag
    _soffice_existe = (soffice == "soffice") or _os_diag.path.exists(soffice)
    if not _soffice_existe:
        avisos.append(f"⚠️ LibreOffice NÃO encontrado em '{soffice}'. Os selos podem não ser gerados. Instale o LibreOffice e reinicie.")

    _df_txt = listar_textos_etiqueta()
    textos_por_chave = {}
    if not _df_txt.empty:
        for _, _row in _df_txt.iterrows():
            textos_por_chave[(_row['tipo'], _row['categoria'], _row['titulo'])] = _row['conteudo']

    _cache_selo = {}
    import time as _time_selo
    _log_geracao(f"=== Geração iniciada: {len(itens_config)} itens ===")

    def _prog(frac, texto):
        _log_geracao(texto)
        if progresso:
            try:
                progresso(frac, texto)
            except Exception:
                pass

    _t_selos = _time_selo.time()
    if _soffice_existe:
        _prog(0.03, "Preparando selos (cache + conversão em segundo plano)...")
        _chaves_lote = _chaves_selos([(c['item'], c['variante']) for c in itens_config])
        _convertidos, _pend, _vivo = _pre_converter_selos_em_lote(_chaves_lote, soffice,
                                                                 progresso=lambda t: _prog(0.1, t))
        _cache_selo.update(_convertidos)
        avisos.append(f"ℹ️ Selos: {len(_convertidos)} de {len(_chaves_lote)} prontos em "
                      f"{_time_selo.time() - _t_selos:.0f}s.")
        if _pend and _vivo:
            try:
                import sys as _sys_t, traceback as _tb_t, os as _os_t
                _frames = _sys_t._current_frames()
                for _th in _SELO_THREADS:
                    if _th.is_alive() and _th.ident in _frames:
                        _st = _tb_t.extract_stack(_frames[_th.ident])[-5:]
                        avisos.append("🧵 Parado em: " + " → ".join(
                            f"{_os_t.path.basename(f.filename)}:{f.lineno} {f.name}" for f in _st))
            except Exception:
                pass
            avisos.append(f"⏳ O LibreOffice ainda estava trabalhando ({_SELO_STATUS.get('fase') or 'convertendo'}). "
                          f"Aguarde e gere de novo — o andamento continua em segundo plano.")
        if _pend and _SELO_DIAG:
            avisos.append("🔎 Motivo da falha nos selos: " + " | ".join(list(dict.fromkeys(_SELO_DIAG))[-4:]))
        if _pend:
            avisos.append(f"⚠️ {len(_pend)} selo(s) ainda não ficaram prontos (o LibreOffice está lento). "
                          f"A conversão continua em segundo plano: espere cerca de 1 minuto e clique em "
                          f"Gerar de novo — o que já converteu fica salvo e a geração passa a ser instantânea.")

    doc = _Doc()
    for section in doc.sections:
        section.top_margin = _Cm(2.5)
        section.bottom_margin = _Cm(2.5)
        section.left_margin = _Cm(3.0)
        section.right_margin = _Cm(3.0)

    # NÃO mata/reinicia o LibreOffice aqui — o listener persistente é
    # gerenciado internamente por selo_docx_para_png() (inicia se precisar,
    # reaproveita se já estiver rodando). Matar processos aqui destruiria o
    # listener a cada geração, obrigando um cold-start lento toda vez.
    for idx, cfg in enumerate(itens_config):
        item = cfg['item']
        _prog(0.3 + 0.7 * idx / max(1, len(itens_config)), f"Montando etiqueta {idx + 1} de {len(itens_config)}...")
        ref_curta, nome_curto = separar_referencia_nome(item['referencia_full'])

        idade_fmt = formatar_idade(cfg['idade_num'], cfg['idade_uni']) if cfg.get('idade_num') else None
        qtd_fmt = formatar_quantidade(cfg.get('pecas', 1)) or "1 Unidade"

        # --- REGISTRO: sempre o da planilha (Excel) ---
        registro = re.sub(r'\s', '', item.get('registro', '') or '')
        if not registro:
            avisos.append(f"⚠️ Item {ref_curta}: sem registro na planilha — selo não pode ser gerado.")

        # Selo (já resolvido antes do laço: cache ou conversão em segundo plano)
        selo_png = _cache_selo.get((cfg['variante'], registro))
        if not selo_png:
            if not buscar_modelo_selo(cfg['variante']):
                avisos.append(f"Item {ref_curta}: modelo de selo '{cfg['variante']}' NÃO está cadastrado "
                              f"na aba 'Modelos de selo'. Cadastre-o primeiro.")
            elif not registro:
                avisos.append(f"Item {ref_curta}: sem número de registro pra gravar no selo.")
            else:
                avisos.append(f"Item {ref_curta}: selo '{cfg['variante']}' ainda não ficou pronto.")

        # Código de barras
        barcode_png, aviso_bc = gerar_codigo_barras_ean13(item.get('codigo_barras', ''))
        if aviso_bc:
            avisos.append(f"Item {ref_curta}: {aviso_bc}")

        # Chorão: determina qual (3 anos, 18 meses, ou nenhum) pelo nome e coluna CORDA
        _tem_corda = bool(item.get('corda', False))
        _tipo_chorao = detectar_chorao_18m(item.get('nome', ''), tem_corda=_tem_corda)
        if _tipo_chorao == 'chorao18':
            chorao_para_esse = chorao18_png_bytes
        elif cfg.get('idade_uni') == "ANOS":
            # Produto de anos (não +18m): usa chorão -3 anos padrão
            chorao_para_esse = chorao_png_bytes
        else:
            chorao_para_esse = None

        _rest_det = detectar_restritivo_do_nome(item.get('nome', ''))
        _restritivo_fmt = formatar_idade(_rest_det['numero'], _rest_det['unidade']) if _rest_det else None
        _av_rest = aviso_restritivo_item(ref_curta, item.get('nome', ''), _rest_det, cfg, textos_por_chave, idade_fmt)
        if _av_rest:
            avisos.append(_av_rest)
        textos_dir = _montar_textos_direita(cfg['tipo'], idade_fmt, cfg.get('titulos_texto', {}), textos_por_chave, _restritivo_fmt)
        textos_dir = adicionar_texto_bolinha(textos_dir, item, cfg['tipo'], textos_por_chave, idade_fmt)
        _sac_img_cli = buscar_sac_imagem_cliente(cliente.get('apelido', ''))

        dados = {
            'solicitante_cnpj': solicitante_cnpj or None,
            'conta_e_ordem': bool(conta_e_ordem),
            'importador_razao': cliente['razao_social'],
            'importador_endereco': cliente['endereco'],
            'importador_cnpj': cliente['cnpj'],
            'origem': origem,
            'quantidade': qtd_fmt,
            'data_fabricacao': data_fab,
            'lote': lote,
            'sac': cliente['sac'],
            'sac_imagem': _sac_img_cli[0], 'sac_imagem_largura_cm': _sac_img_cli[1], 'sac_imagem_afast_cm': _sac_img_cli[2],
            'referencia': ref_curta,
            'nome_curto': nome_curto,
            'marca': item.get('marca', ''),
            'textos_direita': textos_dir,
            'tipo': cfg['tipo'],
        }

        _montar_etiqueta_no_doc(
            doc, dados, selo_png, barcode_png,
            chorao_png=chorao_para_esse,
            pilha_png=pilha_png_bytes if cfg['tipo'] == "pilha" else None,
            variante_selo=cfg['variante'],
            pilha_pos_h_cm=cfg.get('pilha_pos_h', 1.767),
            pilha_pos_v_cm=cfg.get('pilha_pos_v', 0.172),
            pilha_largura_cm=cfg.get('pilha_largura_cm', 1.0),
            pilha_altura_cm=cfg.get('pilha_altura_cm', 0.95),
            logo_png=cfg.get('logo_png') if cfg.get('logo_ativo', False) else None,
            logo_pos_h_cm=cfg.get('logo_pos_h', 0.5),
            logo_pos_v_cm=cfg.get('logo_pos_v', 5.0),
            logo_largura_cm=cfg.get('logo_largura_cm', 2.0),
            logo_altura_cm=cfg.get('logo_altura_cm', 1.0),
            larg_col_cm=cfg.get('larg_col_cm', 5.74),
            altura_linha_cm=cfg.get('altura_linha_cm'),
        )

        if idx < len(itens_config) - 1:
            if idx % 2 == 0:
                # Primeira de um par: espaçador entre as duas etiquetas da página
                p_sep = doc.add_paragraph()
                p_sep.paragraph_format.space_after = _Pt(8)
                p_sep.paragraph_format.space_before = _Pt(8)
            else:
                # Segunda de um par: quebra de página para o próximo par
                doc.add_page_break()

    _buf_docx = _Bio()
    doc.save(_buf_docx)
    docx_bytes = _buf_docx.getvalue()

    return {'docx': docx_bytes, 'avisos': avisos}


def _gerar_lote_rotulagem(itens_config, origem, data_fab, lote,
                          cliente_base_registro, solicitante=None,
                          chorao_png_bytes=None, pilha_png_bytes=None,
                          chorao18_png_bytes=None, conta_e_ordem=False):
    """Gera o Word de rotulagem. Cada item em itens_config deve ter um campo 'cliente'
    com os dados do importador específico. 'solicitante' é um dict opcional com
    razao_social, cnpj, endereco, sac — aparece acima do importador na etiqueta."""
    from docx import Document as _Doc
    from docx.shared import Cm as _Cm, Pt as _Pt
    from io import BytesIO as _Bio

    avisos = []
    soffice = _localizar_soffice()
    import os as _os_diag
    _soffice_existe = (soffice == "soffice") or _os_diag.path.exists(soffice)
    if not _soffice_existe:
        avisos.append(f"⚠️ LibreOffice NÃO encontrado em '{soffice}'. Os selos podem não ser gerados.")

    _df_txt = listar_textos_etiqueta()
    textos_por_chave = {}
    if not _df_txt.empty:
        for _, _row in _df_txt.iterrows():
            textos_por_chave[(_row['tipo'], _row['categoria'], _row['titulo'])] = _row['conteudo']

    _cache_selo = {}
    _SELO_FALHOU = object()  # sentinela: distingue "não tentou" de "tentou e falhou"
    import streamlit as _st_lo
    _lo_indisponivel = _st_lo.session_state.get('_lo_indisponivel', False)

    # PRÉ-CONVERSÃO EM LOTE: resolve todos os selos numa única chamada ao
    # LibreOffice (UNO listener), evitando pagar o custo de inicialização por
    # item. Cai silenciosamente no modo individual se o lote falhar.
    if not _lo_indisponivel and _soffice_existe:
        import tempfile as _tmp_lote, os as _os_lote, shutil as _sh_lote
        from PIL import Image as _ImgLote, ImageOps as _IOLote
        from io import BytesIO as _BioLote

        _registros_por_item = []
        for _cfg in itens_config:
            _item_r = _cfg['item']
            _reg_excel = re.sub(r'\s', '', _item_r.get('registro', '') or '')
            _reg_base = buscar_registro_por_fabrica_familia(
                cliente_base_registro, _item_r.get('fabrica', ''), _item_r.get('familia', '')
            )
            _reg_base = re.sub(r'\s', '', _reg_base or '')
            _registros_por_item.append(_reg_base if _reg_base else _reg_excel)

        _chaves_unicas = list(dict.fromkeys(
            (c['variante'], r) for c, r in zip(itens_config, _registros_por_item)
            if r and buscar_modelo_selo(c['variante'])
        ))

        if _chaves_unicas:
            _pasta_lote = _tmp_lote.mkdtemp(prefix="cxml_rot_lote_")
            try:
                _jobs_lote = []
                _chave_para_docx_path = {}
                for _cv, _cr in _chaves_unicas:
                    _docx_b = gerar_selo_com_registro(_cv, _cr)
                    if _docx_b:
                        _cr_safe = re.sub(r'[/\\:*?"<>|]', '_', _cr)
                        _docx_p = _os_lote.path.join(_pasta_lote, f"selo_{_cv}_{_cr_safe}.docx")
                        _png_p = _docx_p.replace(".docx", ".png")
                        with open(_docx_p, "wb") as _f_lote:
                            _f_lote.write(_docx_b)
                        _jobs_lote.append((_docx_p, _png_p, "writer_png_Export"))
                        _chave_para_docx_path[(_cv, _cr)] = (_docx_p, _png_p)

                if _jobs_lote:
                    # UNO batch: uma única ponte UNO converte todos os selos.
                    # Se falhar, gera o Word sem selos (rápido) em vez de travar.
                    try:
                        _res_lote = _converter_lote_via_uno_listener(_jobs_lote, soffice)
                    except Exception:
                        _res_lote = None

                    if _res_lote is not None:
                        for (_cv, _cr), (_dp, _pp) in _chave_para_docx_path.items():
                            _ok_l, _ = _res_lote.get(_dp, (False, "sem resultado"))
                            if _ok_l and _os_lote.path.exists(_pp):
                                try:
                                    _img_l = _ImgLote.open(_pp)
                                    _inv_l = _IOLote.invert(_img_l.convert("RGB"))
                                    _bbox_l = _inv_l.getbbox()
                                    if _bbox_l:
                                        _img_l = _img_l.crop(_bbox_l)
                                    _out_l = _BioLote()
                                    _img_l.save(_out_l, format="PNG")
                                    _cache_selo[(_cv, _cr)] = _out_l.getvalue()
                                except Exception:
                                    pass
                    # Se UNO batch falhou (_res_lote is None), _cache_selo fica vazio
                    # e o loop por item abaixo converte cada um normalmente (metodo_antigo)
            finally:
                _sh_lote.rmtree(_pasta_lote, ignore_errors=True)

    doc = _Doc()
    for section in doc.sections:
        section.top_margin = _Cm(2.5)
        section.bottom_margin = _Cm(2.5)
        section.left_margin = _Cm(3.0)
        section.right_margin = _Cm(3.0)

    for idx, cfg in enumerate(itens_config):
        item = cfg['item']
        cliente = cfg['cliente']
        ref_curta, nome_curto = separar_referencia_nome(item['referencia_full'])

        idade_fmt = formatar_idade(cfg['idade_num'], cfg['idade_uni']) if cfg.get('idade_num') else None
        qtd_fmt = formatar_quantidade(cfg.get('pecas', 1)) or "1 Unidade"

        registro_excel = re.sub(r'\s', '', item.get('registro', '') or '')
        registro_base = buscar_registro_por_fabrica_familia(
            cliente_base_registro, item.get('fabrica', ''), item.get('familia', '')
        )
        registro_base = re.sub(r'\s', '', registro_base or '')

        if registro_base:
            registro = registro_base
            if registro_excel and registro_base != registro_excel:
                avisos.append(
                    f"⚠️ Item {ref_curta}: registro da base ({registro_base}) ≠ Excel ({registro_excel}). Usei o da base."
                )
        else:
            registro = registro_excel
            avisos.append(
                f"⚠️ Item {ref_curta}: sem registro na base para Fábrica '{item.get('fabrica','?')}' "
                f"+ Família '{item.get('familia','?')}' (cliente base '{cliente_base_registro}'). "
                f"Usei o do Excel ({registro_excel or 'vazio'})."
            )

        _chave_selo = (cfg['variante'], registro)
        _cached = _cache_selo.get(_chave_selo, _SELO_FALHOU)
        if _cached is _SELO_FALHOU:
            # Chave ainda não tentada
            selo_png = None
            _modelo_existe = buscar_modelo_selo(cfg['variante'])
            if not _modelo_existe:
                avisos.append(f"Item {ref_curta}: modelo de selo '{cfg['variante']}' não cadastrado.")
            elif not registro:
                avisos.append(f"Item {ref_curta}: sem número de registro para o selo.")
            else:
                _selo_docx = gerar_selo_com_registro(cfg['variante'], registro)
                if _selo_docx:
                    if _lo_indisponivel:
                        avisos.append(f"Item {ref_curta}: LibreOffice indisponível — selo não gerado.")
                    else:
                        _erros_conv = []
                        selo_png = selo_docx_para_png(_selo_docx, soffice, coletar_erro=_erros_conv)
                        if selo_png:
                            _st_lo.session_state.pop('_lo_indisponivel', None)
                        if not selo_png and _erros_conv:
                            _lo_indisponivel = any(
                                any(w in e.lower() for w in ('timeout', 'timed out', 'travou', 'não encontrado', 'not found', 'crashed', 'falhou'))
                                for e in _erros_conv
                            )
                            for _e in _erros_conv:
                                avisos.append(f"Item {ref_curta} — falha ao converter selo: {_e}")
                            if _lo_indisponivel:
                                _st_lo.session_state['_lo_indisponivel'] = True
                                avisos.append("⚠️ LibreOffice parece indisponível — conversão cancelada.")
                else:
                    avisos.append(f"Item {ref_curta}: não consegui gravar o registro no modelo de selo.")
            _cache_selo[_chave_selo] = selo_png  # None = falhou; será ignorado na próxima tentativa idêntica
        else:
            selo_png = _cached  # pode ser None (falhou antes) ou bytes (OK)
        if not selo_png:
            avisos.append(f"Item {ref_curta}: selo '{cfg['variante']}' não gerado.")

        barcode_png, aviso_bc = gerar_codigo_barras_ean13(item.get('codigo_barras', ''))
        if aviso_bc:
            avisos.append(f"Item {ref_curta}: {aviso_bc}")

        _tem_corda = bool(item.get('corda', False))
        _tipo_chorao = detectar_chorao_18m(item.get('nome', ''), tem_corda=_tem_corda)
        if _tipo_chorao == 'chorao18':
            chorao_para_esse = chorao18_png_bytes
        elif cfg.get('idade_uni') == "ANOS":
            chorao_para_esse = chorao_png_bytes
        else:
            chorao_para_esse = None

        _rest_det = detectar_restritivo_do_nome(item.get('nome', ''))
        _restritivo_fmt = formatar_idade(_rest_det['numero'], _rest_det['unidade']) if _rest_det else None
        _av_rest = aviso_restritivo_item(ref_curta, item.get('nome', ''), _rest_det, cfg, textos_por_chave, idade_fmt)
        if _av_rest:
            avisos.append(_av_rest)
        textos_dir = _montar_textos_direita(cfg['tipo'], idade_fmt, cfg.get('titulos_texto', {}), textos_por_chave, _restritivo_fmt)
        textos_dir = adicionar_texto_bolinha(textos_dir, item, cfg['tipo'], textos_por_chave, idade_fmt)
        _sac_img_cli = buscar_sac_imagem_cliente(cliente.get('apelido', ''))

        dados = {
            'solicitante_razao': solicitante.get('razao_social') if solicitante else None,
            'solicitante_endereco': solicitante.get('endereco') if solicitante else None,
            'solicitante_cnpj': solicitante.get('cnpj') if solicitante else None,
            'solicitante_sac': solicitante.get('sac') if solicitante else None,
            'conta_e_ordem': bool(conta_e_ordem),
            'importador_razao': cliente['razao_social'],
            'importador_endereco': cliente['endereco'],
            'importador_cnpj': cliente['cnpj'],
            'origem': origem,
            'quantidade': qtd_fmt,
            'data_fabricacao': data_fab,
            'lote': lote,
            'sac': cliente['sac'],
            'sac_imagem': _sac_img_cli[0], 'sac_imagem_largura_cm': _sac_img_cli[1], 'sac_imagem_afast_cm': _sac_img_cli[2],
            'referencia': ref_curta,
            'nome_curto': nome_curto,
            'marca': item.get('marca', ''),
            'textos_direita': textos_dir,
            'tipo': cfg['tipo'],
        }

        _montar_etiqueta_no_doc(
            doc, dados, selo_png, barcode_png,
            chorao_png=chorao_para_esse,
            pilha_png=pilha_png_bytes if cfg['tipo'] == "pilha" else None,
            variante_selo=cfg['variante'],
            pilha_pos_h_cm=cfg.get('pilha_pos_h', 1.767),
            pilha_pos_v_cm=cfg.get('pilha_pos_v', 0.172),
            pilha_largura_cm=cfg.get('pilha_largura_cm', 1.0),
            pilha_altura_cm=cfg.get('pilha_altura_cm', 0.95),
            logo_png=cfg.get('logo_png') if cfg.get('logo_ativo', False) else None,
            logo_pos_h_cm=cfg.get('logo_pos_h', 0.5),
            logo_pos_v_cm=cfg.get('logo_pos_v', 5.0),
            logo_largura_cm=cfg.get('logo_largura_cm', 2.0),
            logo_altura_cm=cfg.get('logo_altura_cm', 1.0),
            larg_col_cm=cfg.get('larg_col_cm', 5.74),
            altura_linha_cm=cfg.get('altura_linha_cm'),
        )

        if idx < len(itens_config) - 1:
            if idx % 2 == 0:
                p_sep = doc.add_paragraph()
                p_sep.paragraph_format.space_after = _Pt(8)
                p_sep.paragraph_format.space_before = _Pt(8)
            else:
                doc.add_page_break()

    _buf_docx = _Bio()
    doc.save(_buf_docx)
    docx_bytes = _buf_docx.getvalue()

    return {'docx': docx_bytes, 'avisos': avisos}


# ---- Clientes (importadores) para geração de etiquetas ----

def salvar_cliente_etiqueta(apelido, razao_social, cnpj, endereco, sac, origem, id_existente=None):
    agora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    if id_existente:
        cursor.execute("""
        UPDATE clientes_etiqueta
        SET apelido=?, razao_social=?, cnpj=?, endereco=?, sac=?, origem=?, data_atualizacao=?
        WHERE id=?
        """, (clean(apelido), clean(razao_social), clean(cnpj), clean(endereco),
              clean(sac), clean(origem), agora, id_existente))
    else:
        cursor.execute("""
        INSERT INTO clientes_etiqueta (apelido, razao_social, cnpj, endereco, sac, origem, data_cadastro, data_atualizacao)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT(apelido) DO UPDATE SET
            razao_social=excluded.razao_social, cnpj=excluded.cnpj,
            endereco=excluded.endereco, sac=excluded.sac, origem=excluded.origem,
            data_atualizacao=excluded.data_atualizacao
        """, (clean(apelido), clean(razao_social), clean(cnpj), clean(endereco),
              clean(sac), clean(origem), agora, agora))
    commit_seguro()


@st.cache_data(ttl=30, show_spinner=False)
def listar_clientes_etiqueta():
    return pd.read_sql_query("""
    SELECT id, apelido, razao_social, cnpj, endereco, sac, origem, data_atualizacao
    FROM clientes_etiqueta ORDER BY apelido
    """, conn)


# ---- Logos de clientes ----

def salvar_logo_cliente(apelido, logo_bytes, nome_arquivo, pos_h_cm=0.5, pos_v_cm=1.0):
    agora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    cursor.execute("""
    INSERT INTO logos_cliente (cliente_apelido, logo_bytes, nome_arquivo, pos_h_cm, pos_v_cm, data_atualizada)
    VALUES (?, ?, ?, ?, ?, ?)
    ON CONFLICT(cliente_apelido) DO UPDATE SET
        logo_bytes=excluded.logo_bytes, nome_arquivo=excluded.nome_arquivo,
        pos_h_cm=excluded.pos_h_cm, pos_v_cm=excluded.pos_v_cm,
        data_atualizada=excluded.data_atualizada
    """, (clean(apelido), logo_bytes, nome_arquivo, pos_h_cm, pos_v_cm, agora))
    commit_seguro()


def atualizar_posicao_logo_cliente(apelido, pos_h_cm, pos_v_cm):
    cursor.execute(
        "UPDATE logos_cliente SET pos_h_cm=?, pos_v_cm=? WHERE cliente_apelido=?",
        (pos_h_cm, pos_v_cm, clean(apelido))
    )
    commit_seguro()


@st.cache_data(ttl=30, show_spinner=False)
def buscar_logo_cliente(apelido):
    row = cursor.execute(
        "SELECT logo_bytes, nome_arquivo, pos_h_cm, pos_v_cm FROM logos_cliente WHERE cliente_apelido=?",
        (clean(apelido),)
    ).fetchone()
    if not row:
        return None, None, 0.5, 1.0
    return row[0], row[1], row[2] or 0.5, row[3] or 1.0


def salvar_sac_imagem_cliente(apelido, imagem_bytes, nome_arquivo="", largura_cm=3.3, afast_cm=0.0):
    """Imagem do SAC (ex.: telefone + Instagram da AZUL). Na etiqueta ela começa na MESMA linha do
    'SAC:', logo depois dele; afast_cm é o afastamento extra depois do 'SAC:' (padrão 0)."""
    agora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    cursor.execute("""
    INSERT INTO sac_imagem_cliente (cliente_apelido, imagem, nome_arquivo, largura_cm, afast_cm, data_atualizada)
    VALUES (?, ?, ?, ?, ?, ?)
    ON CONFLICT(cliente_apelido) DO UPDATE SET
        imagem=excluded.imagem, nome_arquivo=excluded.nome_arquivo,
        largura_cm=excluded.largura_cm, afast_cm=excluded.afast_cm, data_atualizada=excluded.data_atualizada
    """, (clean(apelido), imagem_bytes, nome_arquivo, float(largura_cm), float(afast_cm), agora))
    commit_seguro()


def atualizar_medidas_sac_imagem_cliente(apelido, largura_cm, afast_cm):
    cursor.execute("UPDATE sac_imagem_cliente SET largura_cm=?, afast_cm=? WHERE cliente_apelido=?",
                   (float(largura_cm), float(afast_cm), clean(apelido)))
    commit_seguro()


def buscar_sac_imagem_cliente(apelido):
    """(bytes, largura_cm, afast_cm) da imagem de SAC do cliente, ou (None, None, None)."""
    try:
        row = cursor.execute(
            "SELECT imagem, largura_cm, afast_cm FROM sac_imagem_cliente WHERE cliente_apelido=?",
            (clean(apelido),)
        ).fetchone()
    except Exception:
        return None, None, None
    if not row or not row[0]:
        return None, None, None
    return bytes(row[0]), (row[1] or 3.3), (0.0 if row[2] is None else row[2])


def excluir_sac_imagem_cliente(apelido):
    cursor.execute("DELETE FROM sac_imagem_cliente WHERE cliente_apelido=?", (clean(apelido),))
    commit_seguro()


def excluir_logo_cliente(apelido):
    cursor.execute("DELETE FROM logos_cliente WHERE cliente_apelido=?", (clean(apelido),))
    commit_seguro()


def buscar_registro_por_fabrica_familia(cliente_base, fabrica, familia):
    """Busca o registro na tabela `registros` pela combinação cliente + fábrica + família.
    Compara família por número (FAM 20 == 20). Retorna o registro (str) ou None.
    Como fábrica+família é único, retorna o primeiro match."""
    fam_num = re.sub(r'\D', '', str(familia or ''))
    fab_limpa = clean(fabrica).upper()

    rows = cursor.execute("""
    SELECT fabrica, familia, registro FROM registros
    WHERE UPPER(cliente_base) = UPPER(?)
    """, (clean(cliente_base),)).fetchall()

    for _fab, _fam, _reg in rows:
        _fab_r = clean(_fab).upper()
        _fam_r = re.sub(r'\D', '', str(_fam or ''))
        _fab_ok = (fab_limpa == _fab_r) or (fab_limpa and fab_limpa in _fab_r) or (_fab_r and _fab_r in fab_limpa)
        _fam_ok = (fam_num and fam_num == _fam_r)
        if _fab_ok and _fam_ok and _reg:
            return _reg
    return None


@st.cache_data(ttl=60, show_spinner=False)
def listar_clientes_base_registros():
    """Lista os clientes distintos cadastrados na tabela registros."""
    rows = cursor.execute("""
    SELECT DISTINCT cliente_base FROM registros
    WHERE cliente_base IS NOT NULL AND cliente_base != ''
    ORDER BY cliente_base
    """).fetchall()
    return [r[0] for r in rows]


def buscar_cliente_etiqueta(apelido):
    row = cursor.execute("""
    SELECT id, apelido, razao_social, cnpj, endereco, sac, origem
    FROM clientes_etiqueta WHERE apelido = ?
    """, (clean(apelido),)).fetchone()
    if not row:
        return None
    return {
        "id": row[0], "apelido": row[1], "razao_social": row[2],
        "cnpj": row[3], "endereco": row[4], "sac": row[5], "origem": row[6],
    }


def excluir_cliente_etiqueta(id_cliente):
    cursor.execute("DELETE FROM clientes_etiqueta WHERE id = ?", (id_cliente,))
    commit_seguro()
    return cursor.rowcount


def ler_registro_via_ocr(imagem_bytes):
    """Lê o número de registro de uma imagem de selo via OCR (Tesseract).
    Reutiliza a mesma lógica da conferência de etiquetas: recorte central,
    upscale, variantes de contraste/binarização/nitidez, votação por maioria.
    Retorna a string do registro (ex: '004871/2025') ou None se não conseguir."""
    try:
        import os as _osR
        import shutil as _shR
        from PIL import Image as _ImgR, ImageEnhance as _IER, ImageFilter as _IFR
        from io import BytesIO as _BioR
        from collections import Counter as _CounterR
    except Exception:
        return None

    # Localizar Tesseract
    _tess = None
    for c in [
        _shR.which("tesseract"), _shR.which("tesseract.exe"),
        _osR.path.expandvars(r"%LOCALAPPDATA%\Programs\Tesseract-OCR\tesseract.exe"),
        r"C:\Program Files\Tesseract-OCR\tesseract.exe",
        r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
    ]:
        if c and _osR.path.exists(c):
            _tess = c
            break
    if not _tess:
        return None

    try:
        import pytesseract as _pt
        _pt.pytesseract.tesseract_cmd = _tess
    except ImportError:
        return None

    try:
        _img = _ImgR.open(_BioR(imagem_bytes))
    except Exception:
        return None

    w, h = _img.size

    def _variantes(base_img, regiao):
        cinza = base_img.convert("L")
        bw, bh = cinza.size
        cinza = cinza.resize((bw * 4, bh * 4), _ImgR.LANCZOS)
        cinza = _IER.Contrast(cinza).enhance(2.0)
        bin_ = cinza.point(lambda p: 255 if p > 140 else 0)
        bin_inv = cinza.point(lambda p: 0 if p > 140 else 255)
        nitida = cinza.filter(_IFR.UnsharpMask(radius=2, percent=200, threshold=2))
        return [(cinza, f'{regiao}/contraste'), (bin_, f'{regiao}/binário'),
                (bin_inv, f'{regiao}/binário-inv'), (nitida, f'{regiao}/nítida')]

    def _tentar(variantes):
        candidatos = []
        for img_t, _rot in variantes:
            for psm in ('6', '11'):
                try:
                    txt = _pt.image_to_string(img_t, lang='por', config=f'--psm {psm} --oem 3')
                except Exception:
                    try:
                        txt = _pt.image_to_string(img_t, config=f'--psm {psm} --oem 3')
                    except Exception:
                        txt = ""
                m = re.search(r'(?<!\d)(\d{3})\s?(\d{3})(?!\d)\s*/\s*(\d{4})', txt)
                if m:
                    candidatos.append(f"{m.group(1)}{m.group(2)}/{m.group(3)}")
        for img_t, _rot in variantes:
            for psm in ('7', '8'):
                for oem in ('3', '0'):
                    try:
                        txt = _pt.image_to_string(img_t, config=f'--psm {psm} --oem {oem} -c tessedit_char_whitelist=0123456789/')
                    except Exception:
                        txt = ""
                    m = re.search(r'(?<!\d)(\d{6})(?!\d)\s*/\s*(\d{4})', txt)
                    if m:
                        candidatos.append(f"{m.group(1)}/{m.group(2)}")
        return candidatos

    crop_box = (int(w * 0.10), int(h * 0.25), int(w * 0.90), int(h * 0.75))
    candidatos = _tentar(_variantes(_img.crop(crop_box), 'recorte'))
    if not candidatos:
        candidatos = _tentar(_variantes(_img, 'completa'))

    if not candidatos:
        return None

    escolhido, _n = _CounterR(candidatos).most_common(1)[0]
    return escolhido


# ---- Assets genéricos reaproveitáveis (chorão, pilha/bateria) ----

def salvar_asset_generico(tipo, imagem_bytes, nome_arquivo):
    tipo = clean(tipo).lower()

    try:
        from PIL import Image as _ImgAsset
        from io import BytesIO as _BioAsset
        _w, _h = _ImgAsset.open(_BioAsset(imagem_bytes)).size
    except Exception:
        _w, _h = None, None

    agora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")

    cursor.execute("""
    INSERT INTO assets_etiqueta_genericos (tipo, imagem, nome_arquivo, largura, altura, data_cadastro, data_atualizacao)
    VALUES (?, ?, ?, ?, ?, ?, ?)
    ON CONFLICT(tipo) DO UPDATE SET
        imagem = excluded.imagem,
        nome_arquivo = excluded.nome_arquivo,
        largura = excluded.largura,
        altura = excluded.altura,
        data_atualizacao = excluded.data_atualizacao
    """, (tipo, imagem_bytes, nome_arquivo, _w, _h, agora, agora))

    commit_seguro()


@st.cache_data(ttl=60, show_spinner=False)
def buscar_asset_generico(tipo):
    tipo = clean(tipo).lower()
    row = cursor.execute("""
    SELECT imagem, nome_arquivo FROM assets_etiqueta_genericos WHERE tipo = ?
    """, (tipo,)).fetchone()
    if not row:
        return None, None
    return row[0], row[1]


@st.cache_data(ttl=30, show_spinner=False)
def listar_assets_genericos():
    return pd.read_sql_query("""
    SELECT tipo, nome_arquivo, largura, altura, data_cadastro, data_atualizacao
    FROM assets_etiqueta_genericos
    ORDER BY tipo
    """, conn)






# ==========================================
# IP-BRI MANUAL POR FAMÍLIA
# ==========================================

def normalizar_ip_bri_manual(valor):
    texto = clean(valor).upper()

    if not texto:
        return ""

    if texto.startswith("IP-BRI-"):
        return texto

    if texto.startswith("IP-"):
        numero = texto.replace("IP-", "")
        return f"IP-BRI-{numero}"

    return f"IP-BRI-{texto}"


def salvar_ip_bri_familia(ce_bri, familia, ip_bri, observacao=""):
    ce_bri = clean(ce_bri).upper()
    familia = normalizar_familia(familia)
    ip_bri = normalizar_ip_bri_manual(ip_bri)
    observacao = clean(observacao)

    if not ce_bri or not familia or not ip_bri:
        return False, "Informe CE-BRI, família e IP-BRI."

    # Bloqueia o mesmo IP-BRI em outra família/CE-BRI.
    duplicado = cursor.execute("""
    SELECT ce_bri, familia
    FROM ip_bri_familias
    WHERE UPPER(ip_bri) = UPPER(?)
    AND NOT (
        UPPER(ce_bri) = UPPER(?)
        AND familia = ?
    )
    LIMIT 1
    """, (ip_bri, ce_bri, familia)).fetchone()

    if duplicado:
        return False, (
            f"Este IP-BRI já está cadastrado em outro vínculo: "
            f"{duplicado[0]} / família {duplicado[1]}. "
            f"Edite ou exclua o cadastro antigo antes de salvar."
        )

    existente = cursor.execute("""
    SELECT id
    FROM ip_bri_familias
    WHERE UPPER(ce_bri) = UPPER(?)
    AND familia = ?
    """, (ce_bri, familia)).fetchone()

    agora_txt = datetime.now().strftime("%d/%m/%Y %H:%M:%S")

    if existente:
        cursor.execute("""
        UPDATE ip_bri_familias
        SET ip_bri = ?, observacao = ?, data_atualizacao = ?
        WHERE id = ?
        """, (ip_bri, observacao, agora_txt, existente[0]))
    else:
        cursor.execute("""
        INSERT INTO ip_bri_familias (
            ce_bri, familia, ip_bri, observacao, data_cadastro, data_atualizacao
        )
        VALUES (?, ?, ?, ?, ?, ?)
        """, (ce_bri, familia, ip_bri, observacao, agora_txt, agora_txt))

    commit_seguro()
    return True, f"IP-BRI {ip_bri} salvo para {ce_bri} / família {familia}."

def _limpar_caches_ip_bri_manual():
    for _fn in (listar_ip_bri_manuais, buscar_ip_bri_manual_familia, listar_ip_bri_pendentes_sistema5):
        try:
            _fn.clear()
        except Exception:
            pass


def atualizar_ip_bri_manual_por_id(registro_id, novo_ip_bri, observacao=""):
    """Edita o IP-BRI e a observação de um cadastro manual. Bloqueia IP-BRI já usado em outro vínculo."""
    ip_bri = normalizar_ip_bri_manual(novo_ip_bri)
    observacao = clean(observacao)

    if not ip_bri:
        return False, "Informe o IP-BRI."

    atual = cursor.execute(
        "SELECT ce_bri, familia FROM ip_bri_familias WHERE id = ?", (registro_id,)
    ).fetchone()
    if not atual:
        return False, "Cadastro não encontrado (talvez já tenha sido excluído)."

    duplicado = cursor.execute("""
    SELECT ce_bri, familia
    FROM ip_bri_familias
    WHERE UPPER(ip_bri) = UPPER(?) AND id != ?
    LIMIT 1
    """, (ip_bri, registro_id)).fetchone()
    if duplicado:
        return False, (
            f"Este IP-BRI já está cadastrado em outro vínculo: {duplicado[0]} / família {duplicado[1]}. "
            f"Edite ou exclua o cadastro antigo antes de salvar."
        )

    agora_txt = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    cursor.execute("""
    UPDATE ip_bri_familias
    SET ip_bri = ?, observacao = ?, data_atualizacao = ?
    WHERE id = ?
    """, (ip_bri, observacao, agora_txt, registro_id))
    commit_seguro()
    _limpar_caches_ip_bri_manual()
    return True, f"IP-BRI atualizado para {ip_bri} ({atual[0]} / família {atual[1]})."


def excluir_ip_bri_manual_por_id(registro_id):
    """Exclui um cadastro manual de IP-BRI. A família volta para a lista de pendentes."""
    atual = cursor.execute(
        "SELECT ce_bri, familia, ip_bri FROM ip_bri_familias WHERE id = ?", (registro_id,)
    ).fetchone()
    if not atual:
        return False, "Cadastro não encontrado (talvez já tenha sido excluído)."

    cursor.execute("DELETE FROM ip_bri_familias WHERE id = ?", (registro_id,))
    commit_seguro()
    _limpar_caches_ip_bri_manual()
    return True, f"Cadastro {atual[2]} ({atual[0]} / família {atual[1]}) excluído. A família volta para a lista de pendentes."


@st.cache_data(ttl=60, show_spinner=False)
def buscar_ip_bri_manual_familia(ce_bri, familia):
    ce_bri = clean(ce_bri).upper()
    familia = normalizar_familia(familia)

    if not ce_bri or not familia:
        return ""

    resultado = pd.read_sql_query("""
    SELECT ip_bri
    FROM ip_bri_familias
    WHERE UPPER(ce_bri) = UPPER(?)
    AND familia = ?
    ORDER BY id DESC
    LIMIT 1
    """, conn, params=(ce_bri, familia))

    if resultado.empty:
        return ""

    return clean(resultado.iloc[0]["ip_bri"])


@st.cache_data(ttl=20, show_spinner=False)
def listar_ip_bri_pendentes_sistema5():
    return pd.read_sql_query("""
    SELECT
        s.cliente_base,
        s.categoria,
        s.fabrica,
        s.ce_bri,
        s.familia,
        MAX(r.registro) AS registro,
        GROUP_CONCAT(DISTINCT s.tipo_processo) AS tipos_processo,
        GROUP_CONCAT(DISTINCT s.ip_processo) AS ips_processos,
        MAX(s.data_processo) AS ultima_data_processo,
        COUNT(DISTINCT s.ip_processo) AS qtd_processos,
        COUNT(*) AS qtd_itens
    FROM sistema5_itens s
    LEFT JOIN certificados c
    ON UPPER(c.ce_bri) = UPPER(s.ce_bri)
    AND c.familia = s.familia
    LEFT JOIN ip_bri_familias m
    ON UPPER(m.ce_bri) = UPPER(s.ce_bri)
    AND m.familia = s.familia
    LEFT JOIN registros r
    ON UPPER(r.ce_bri) = UPPER(s.ce_bri)
    AND r.familia = s.familia
    WHERE s.ce_bri IS NOT NULL
    AND s.ce_bri != ''
    AND s.familia IS NOT NULL
    AND s.familia != ''
    AND c.ip_bri IS NULL
    AND m.ip_bri IS NULL
    GROUP BY
        s.cliente_base,
        s.categoria,
        s.fabrica,
        s.ce_bri,
        s.familia
    ORDER BY
        s.cliente_base,
        s.fabrica,
        CAST(s.familia AS INTEGER)
    """, conn)

@st.cache_data(ttl=20, show_spinner=False)
def listar_ip_bri_manuais():
    return pd.read_sql_query("""
    SELECT
        id,
        ce_bri,
        familia,
        ip_bri,
        observacao,
        data_cadastro,
        data_atualizacao
    FROM ip_bri_familias
    ORDER BY ce_bri, CAST(familia AS INTEGER)
    """, conn)

# ==========================================
# PESQUISA AVANÇADA
# ==========================================

@st.cache_data(ttl=30, show_spinner=False)
def pesquisar_por_ip_bri(ip_bri_busca):
    termo = clean(ip_bri_busca).upper()

    if not termo:
        return pd.DataFrame()

    termo_sem_prefixo = termo.replace("IP-BRI-", "")
    termo_com_prefixo = termo if termo.startswith("IP-BRI-") else f"IP-BRI-{termo}"

    return pd.read_sql_query("""
    SELECT DISTINCT
        c.ip_bri AS ip_bri,
        c.ce_bri AS ce_bri,
        c.familia AS fam,
        r.registro AS registro,
        r.fabrica AS fabrica,
        r.endereco_fabrica AS endereco,
        c.rev AS rev,
        c.produto AS produto,
        c.data_emissao AS data_emissao
    FROM certificados c
    LEFT JOIN registros r
    ON UPPER(r.ce_bri) = UPPER(c.ce_bri)
    AND r.familia = c.familia
    WHERE UPPER(c.ip_bri) LIKE ?
       OR REPLACE(UPPER(c.ip_bri), 'IP-BRI-', '') LIKE ?
    ORDER BY c.ip_bri, r.fabrica, r.registro
    """, conn, params=(f"{termo_com_prefixo}%", f"{termo_sem_prefixo}%"))


@st.cache_data(ttl=30, show_spinner=False)
def pesquisar_por_registro(registro_busca):
    termo = clean(registro_busca)

    if not termo:
        return pd.DataFrame()

    return pd.read_sql_query("""
    SELECT
        r.registro AS registro,
        c.ip_bri AS ip_bri,
        c.ce_bri AS ce_bri,
        c.familia AS fam,
        r.fabrica AS fabrica,
        r.endereco_fabrica AS endereco,
        marcas.fabricante AS fabricante,
        c.rev AS rev,
        c.produto AS produto,
        c.data_emissao AS data_emissao
    FROM registros r
    LEFT JOIN certificados c
    ON UPPER(c.ce_bri) = UPPER(r.ce_bri)
    AND c.familia = r.familia
    LEFT JOIN (
        SELECT
            certificado_id,
            MIN(marca) AS fabricante
        FROM itens
        GROUP BY certificado_id
    ) marcas
    ON marcas.certificado_id = c.id
    WHERE r.registro LIKE ?
    ORDER BY r.registro, c.ip_bri, marcas.fabricante
    """, conn, params=(f"{termo}%",))


# ==========================================
# SISTEMA 5 - INCLUSÕES / MANUTENÇÕES
# ==========================================

def normalizar_categoria_sistema5(valor):
    valor = clean(valor).upper()
    if "NOVO" in valor:
        return "SISTEMA 5 NOVO PROJETO"
    if "PROPR" in valor:
        return "SISTEMA 5 PROPRIOS"
    if "FOCUS" in valor:
        return "SISTEMA 5 FOCUS"
    return valor


def normalizar_df_para_exibicao(df):
    """
    Converte colunas com tipos mistos (int/str) para string
    antes de exibir no st.dataframe, evitando ArrowTypeError.
    """
    if df is None or df.empty:
        return df
    df = df.copy()
    for col in df.columns:
        if df[col].dtype == object:
            try:
                df[col] = df[col].astype(str).replace("None", "").replace("nan", "")
            except Exception:
                pass
    return df


def normalizar_ip_processo(ip):
    """
    Normaliza IP de processo para formato padrão: IP-XXXX-XX
    Aceita: IP-0852-26, IP 0852-26, IP0852-26, ip-0852-26
    Sempre retorna no formato IP-XXXX-XX em maiúsculas.
    """
    if not ip:
        return ""
    # Remove espaços extras, uppercase
    ip = clean(ip).upper()
    # Garante que entre IP e os números sempre tem hífen
    ip = re.sub(r"\bIP[\s\-]*(\d)", r"IP-\1", ip)
    return ip


def extrair_ip_processo(nome):
    texto = clean(nome).upper()
    match = re.search(r"\bIP[- ]?\d+[-/]\d+\b", texto)
    if match:
        return normalizar_ip_processo(match.group(0))
    return None


def normalizar_data_processo_manual(texto):
    """Normaliza uma data digitada manualmente (nos campos 'Data' do upload do
    Sistema 5) para o formato ISO 'AAAA-MM-DD', que é o único formato que
    ordena corretamente como texto no banco. Sem essa normalização, digitar
    '09/04/2026' (formato brasileiro natural) em vez de '2026-04-09' quebra
    silenciosamente a ordenação por 'processo mais recente', pois a comparação
    de texto trata '09/04/2026' como sendo 'menor' que '2025-10-27' (compara
    caractere a caractere, '0' < '2'). Aceita AAAA-MM-DD, DD-MM-AAAA, DD/MM/AAAA,
    DD.MM.AAAA. Se não reconhecer o formato, devolve o texto original (para não
    apagar silenciosamente o que a pessoa digitou) e um aviso."""
    texto = clean(texto)
    if not texto:
        return texto, None

    # Já está em ISO? (AAAA-MM-DD)
    m_iso = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})", texto)
    if m_iso:
        ano, mes, dia = m_iso.groups()
        try:
            if 1 <= int(mes) <= 12 and 1 <= int(dia) <= 31:
                return texto, None
        except ValueError:
            pass

    # Formato brasileiro DD-MM-AAAA / DD/MM/AAAA / DD.MM.AAAA
    m_br = re.fullmatch(r"(\d{2})[-/.](\d{2})[-/.](\d{4})", texto)
    if m_br:
        dia, mes, ano = m_br.groups()
        try:
            if 1 <= int(dia) <= 31 and 1 <= int(mes) <= 12:
                return f"{ano}-{mes}-{dia}", None
        except ValueError:
            pass

    # Não reconheceu o formato — devolve como veio, mas avisa
    return texto, (f"⚠️ Data '{texto}' não está em um formato reconhecido (esperado AAAA-MM-DD "
                   f"ou DD-MM-AAAA). Foi salva como digitada, mas pode prejudicar a ordenação "
                   f"por 'processo mais recente'. Corrija para o formato AAAA-MM-DD se possível.")


def extrair_data_processo(nome):
    """Extrai a data (AAAA-MM-DD) do nome do arquivo do Sistema 5.
    CORRIGIDO (bug encontrado): a versão anterior usava \\b (fronteira de palavra),
    que NÃO reconhece fronteira entre '_' e dígito (ex: '..._09_04_2026' falhava
    silenciosamente, fazendo o processo virar '1900-01-01' no COALESCE e perder
    pra processos mais antigos). Também podia capturar fragmentos de códigos como
    'ZS02-26-07-03' como se fosse uma data (2003-07-26), o que é errado.
    Agora: usa (?<!\\d)/(?!\\d) em vez de \\b, e valida que dia/mês/ano formam uma
    data real e plausível (ano entre 2015 e 2035) antes de aceitar o candidato."""
    texto = clean(nome)
    candidatos = re.finditer(r"(?<!\d)(\d{2})[-_.](\d{2})[-_.](\d{2,4})(?!\d)", texto)
    melhor = None
    for m in candidatos:
        dia_s, mes_s, ano_s = m.groups()
        try:
            dia, mes = int(dia_s), int(mes_s)
        except ValueError:
            continue
        if not (1 <= dia <= 31 and 1 <= mes <= 12):
            continue  # não forma uma data real -> provavelmente fragmento de código
        ano = ano_s if len(ano_s) == 4 else "20" + ano_s
        try:
            ano_num = int(ano)
        except ValueError:
            continue
        if not (2015 <= ano_num <= 2035):
            continue  # ano fora de faixa plausível pro sistema
        candidato_data = f"{ano}-{mes_s.zfill(2)}-{dia_s.zfill(2)}"
        if melhor is None:
            melhor = candidato_data
        if len(ano_s) == 4:
            melhor = candidato_data
            break  # ano de 4 dígitos explícito é o mais confiável, já pode parar
    return melhor


def corrigir_datas_processo_existentes():
    """Varre TODOS os registros já salvos em sistema5_itens e sistema5_arquivos
    procurando data_processo que não esteja em formato ISO (AAAA-MM-DD) — geralmente
    porque foi digitada manualmente no formato brasileiro (DD/MM/AAAA) num upload
    anterior, antes da normalização automática existir. Corrige em massa.
    Retorna um relatório: {corrigidos: int, ja_estavam_ok: int, nao_reconhecidos: [...]}"""
    relatorio = {"corrigidos": 0, "ja_estavam_ok": 0, "nao_reconhecidos": []}

    for tabela in ["sistema5_itens", "sistema5_arquivos"]:
        linhas = cursor.execute(
            f"SELECT id, data_processo FROM {tabela} WHERE data_processo IS NOT NULL AND data_processo != ''"
        ).fetchall()

        for row_id, data_atual in linhas:
            data_normalizada, aviso = normalizar_data_processo_manual(data_atual)
            if aviso:
                relatorio["nao_reconhecidos"].append({
                    "tabela": tabela, "id": row_id, "valor_atual": data_atual
                })
            elif data_normalizada != data_atual:
                cursor.execute(
                    f"UPDATE {tabela} SET data_processo = ? WHERE id = ?",
                    (data_normalizada, row_id)
                )
                relatorio["corrigidos"] += 1
            else:
                relatorio["ja_estavam_ok"] += 1

    commit_seguro()
    return relatorio


def detectar_tipo_processo(nome):
    texto = clean(nome).upper()
    if "MANUT" in texto:
        return "MANUTENCAO"
    if "RECERT" in texto:
        return "RECERTIFICACAO"
    if "INICIAL" in texto:
        return "INICIAL"
    if "INCLUS" in texto:
        return "INCLUSAO"
    return "OUTROS"


def get_or_create_cliente_sistema5(categoria, cliente_base):
    categoria = normalizar_categoria_sistema5(categoria)
    cliente_base = clean(cliente_base).upper()

    cursor.execute("""
    INSERT OR IGNORE INTO sistema5_clientes (categoria, cliente_base, data_cadastro)
    VALUES (?, ?, ?)
    """, (categoria, cliente_base, datetime.now().strftime("%d/%m/%Y %H:%M:%S")))
    commit_seguro()

    return cursor.execute("""
    SELECT id FROM sistema5_clientes
    WHERE categoria = ? AND cliente_base = ?
    """, (categoria, cliente_base)).fetchone()[0]


def get_or_create_fabrica_sistema5(cliente_id, fabrica, ce_bri="", endereco_fabrica=""):
    fabrica = clean(fabrica).upper()
    ce_bri = clean(ce_bri).upper()
    endereco_fabrica = clean(endereco_fabrica)

    cursor.execute("""
    INSERT OR IGNORE INTO sistema5_fabricas (
        cliente_id, fabrica, ce_bri, endereco_fabrica, data_cadastro
    )
    VALUES (?, ?, ?, ?, ?)
    """, (
        cliente_id,
        fabrica,
        ce_bri,
        endereco_fabrica,
        datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    ))

    cursor.execute("""
    UPDATE sistema5_fabricas
    SET
        ce_bri = COALESCE(NULLIF(?, ''), ce_bri),
        endereco_fabrica = COALESCE(NULLIF(?, ''), endereco_fabrica)
    WHERE cliente_id = ? AND fabrica = ?
    """, (ce_bri, endereco_fabrica, cliente_id, fabrica))

    commit_seguro()

    return cursor.execute("""
    SELECT id FROM sistema5_fabricas
    WHERE cliente_id = ? AND fabrica = ?
    """, (cliente_id, fabrica)).fetchone()[0]


def normalizar_coluna_excel_s5(valor):
    txt = clean(valor).upper()

    # Remove acentos para padronizar
    troca = {
        "Á": "A", "À": "A", "Â": "A", "Ã": "A",
        "É": "E", "Ê": "E",
        "Í": "I",
        "Ó": "O", "Ô": "O", "Õ": "O",
        "Ú": "U",
        "Ç": "C"
    }

    for antigo, novo in troca.items():
        txt = txt.replace(antigo, novo)

    txt = re.sub(r"\s+", " ", txt).strip()

    # Ignora colunas auxiliares que citam "modelo", mas não são referência.
    if "APLICAVEL SOMENTE" in txt or "QUANTIDADE" in txt or "NCM" in txt:
        return txt

    # Item
    if txt == "ITEM" or txt.startswith("ITEM "):
        return "ITEM"

    # Códigos
    if (
        "CODIGO DE BARRAS" in txt
        or "COD DE BARRAS" in txt
        or "COD. DE BARRAS" in txt
        or txt in ["CODIGO", "COD.", "COD"]
        or "BARRAS" in txt
    ):
        return "CODIGO"

    # Modelo / Referência
    # IMPORTANTE:
    # Não pode reconhecer qualquer texto com "MODELO",
    # porque existe coluna "Quantidade aplicável somente para o modelo 1b".
    if (
        txt.startswith("MODELO")
        or txt.startswith("REFERENCIA")
        or "MODELO / REFERENCIA" in txt
        or "MODELO/REFERENCIA" in txt
        or "DESIGNACAO COMERCIAL" in txt
    ):
        return "MODELO"

    # Marca
    if (
        txt == "MARCA"
        or txt.startswith("MARCA ")
        or "MARCA COMERCIALIZADA" in txt
        or "FABRICANTE" in txt
    ):
        return "MARCA"

    # Descrição técnica
    if (
        "DESCRICAO TECNICA" in txt
        or "DESCRICAO TECNICA DO MODELO" in txt
        or txt.startswith("DESCRICAO")
        or txt == "NOME"
        or "PROCESSO PRODUTIVO" in txt
    ):
        return "NOME"

    return txt



def valor_valido_item_s5(valor):
    texto = clean(valor)

    if not texto:
        return False

    if texto.lower() in ["nan", "none", "null", "-", "--"]:
        return False

    return True


def codigo_barras_valido_s5(valor, number_format=None):
    return codigo_barras_para_texto(valor, number_format)


def familia_desconsiderada_s5(nome_aba):
    texto = clean(nome_aba).upper()
    texto = texto.replace("Á", "A").replace("À", "A").replace("Â", "A").replace("Ã", "A")
    texto = texto.replace("É", "E").replace("Ê", "E")
    texto = texto.replace("Í", "I")
    texto = texto.replace("Ó", "O").replace("Ô", "O").replace("Õ", "O")
    texto = texto.replace("Ú", "U")
    texto = texto.replace("Ç", "C")

    return "DESCONSIDERADO" in texto or "DESCONSIDERADA" in texto



def limpar_itens_desconsiderados_sistema5():
    """
    Remove itens antigos que já foram cadastrados no Sistema 5
    em famílias/abas marcadas como DESCONSIDERADO ou DESCONSIDERADA.
    """

    try:
        qtd_antes = cursor.execute("""
        SELECT COUNT(*)
        FROM sistema5_itens
        WHERE UPPER(familia) LIKE '%DESCONSIDERADO%'
        OR UPPER(familia) LIKE '%DESCONSIDERADA%'
        """).fetchone()[0]

        cursor.execute("""
        DELETE FROM sistema5_itens
        WHERE UPPER(familia) LIKE '%DESCONSIDERADO%'
        OR UPPER(familia) LIKE '%DESCONSIDERADA%'
        """)

        commit_seguro()

        return qtd_antes

    except Exception:
        return 0



def parece_codigo_barras_s5(valor):
    codigo = re.sub(r"\D", "", clean(valor))
    return bool(codigo and len(codigo) >= 8 and len(codigo) <= 14)


def parece_marca_s5(valor):
    texto = clean(valor)
    if not texto or texto.lower() in ["nan", "none", "null"]:
        return False
    # Marca normalmente tem letras; código de barras normalmente só números.
    return bool(re.search(r"[A-Za-zÀ-ÿ]", texto))


def corrigir_marca_codigo_invertidos_s5(marca, codigo_raw):
    """
    Alguns memoriais vêm com o cabeçalho:
    Marca Comercializada | Código de Barras
    mas os dados vêm invertidos:
    código na coluna da marca e marca na coluna do código.

    Se detectar isso, troca automaticamente.
    """
    marca_limpa = clean(marca)
    codigo_limpo = clean(codigo_raw)

    if parece_codigo_barras_s5(marca_limpa) and parece_marca_s5(codigo_limpo):
        return codigo_limpo, marca_limpa

    return marca_limpa, codigo_limpo


@st.cache_data(show_spinner=False)
def _ler_excel_sistema5_cached(file_bytes: bytes, file_name: str):
    """Wrapper cacheado em torno de ler_excel_inclusao_sistema5 para evitar re-leitura a cada rerun."""
    from io import BytesIO as _BytesIO_xls
    _buf = _BytesIO_xls(file_bytes)
    _buf.name = file_name
    return ler_excel_inclusao_sistema5(_buf)


def ler_excel_inclusao_sistema5(uploaded_file):
    """
    Leitor específico do Sistema 5 com preservação de código de barras.

    Principais cuidados:
    - Lê todas as abas.
    - Cada aba representa uma família.
    - Ignora abas DESCONSIDERADO/DESCONSIDERADA.
    - Preserva códigos de barras que começam com 0 usando o number_format do Excel.
    - Corrige casos em que MARCA e CÓDIGO vêm invertidos.
    - Ignora imagens corrompidas (.mpo e outros formatos não suportados).
    """

    try:
        uploaded_file.seek(0)
    except Exception:
        pass

    try:
        wb = load_workbook(uploaded_file, data_only=True)
    except Exception as e:
        erro_str = str(e).lower()
        if any(x in erro_str for x in ["mpo", "image", "picture", "drawing", "wmf", "emf"]):
            try:
                wb = load_workbook(_limpar_excel_imagens(uploaded_file), data_only=True)
            except Exception:
                return pd.DataFrame()
        else:
            return pd.DataFrame()

    todos_itens = []

    for ws in wb.worksheets:
        aba = ws.title

        if familia_desconsiderada_s5(aba):
            continue

        header_row_idx = None
        colunas = {}

        for row in ws.iter_rows():
            temp = {}

            for cell in row:
                nome = normalizar_coluna_excel_s5(cell.value)

                if nome == "ITEM":
                    temp["ITEM"] = cell.column
                elif nome == "MODELO":
                    temp["MODELO"] = cell.column
                elif nome == "MARCA":
                    temp["MARCA"] = cell.column
                elif nome == "CODIGO":
                    temp["CODIGO"] = cell.column
                elif nome == "NOME":
                    temp["NOME"] = cell.column

            if all(campo in temp for campo in ["MODELO", "MARCA", "CODIGO", "NOME"]):
                header_row_idx = row[0].row
                colunas = temp
                break

        if header_row_idx is None:
            continue

        for row_idx in range(header_row_idx + 1, ws.max_row + 1):
            def cell_col(nome_coluna):
                col = colunas.get(nome_coluna)
                if not col:
                    return None
                return ws.cell(row_idx, col)

            def valor_coluna(nome_coluna):
                cell = cell_col(nome_coluna)
                if cell is None:
                    return ""
                return clean(cell.value)

            item = valor_coluna("ITEM")
            modelo = valor_coluna("MODELO")
            marca = valor_coluna("MARCA")
            nome = valor_coluna("NOME")

            marca_cell = cell_col("MARCA")
            codigo_cell = cell_col("CODIGO")

            marca_raw = clean(marca_cell.value) if marca_cell else ""
            codigo_raw = clean(codigo_cell.value) if codigo_cell else ""

            # Caso normal: código está na coluna de código.
            codigo = codigo_barras_para_texto(
                codigo_cell.value if codigo_cell else codigo_raw,
                codigo_cell.number_format if codigo_cell else None
            )

            # Caso especial: código e marca vieram invertidos.
            if parece_codigo_barras_s5(marca_raw) and parece_marca_s5(codigo_raw):
                marca = codigo_raw
                codigo = codigo_barras_para_texto(
                    marca_cell.value if marca_cell else marca_raw,
                    marca_cell.number_format if marca_cell else None
                )
            else:
                marca = marca_raw

            linha_texto = " ".join([modelo, marca, codigo_raw, nome]).upper()

            palavras_ignorar = [
                "OBS",
                "OBSERVAÇÃO",
                "OBSERVACAO",
                "LOCAL E DATA",
                "PLACE AND DATE",
                "ASSINATURA",
                "SIGNATURE",
                "RESPONSÁVEL",
                "RESPONSAVEL",
                "APROVAÇÃO",
                "APROVACAO"
            ]

            if any(p in linha_texto for p in palavras_ignorar):
                continue

            if not valor_valido_item_s5(modelo):
                continue

            if not valor_valido_item_s5(marca):
                continue

            if not valor_valido_item_s5(nome):
                continue

            if not codigo:
                continue

            if marca.upper().strip() in ["DIRETA", "INDIRETA"]:
                continue

            if modelo.upper().strip() in ["DIRETA", "INDIRETA"]:
                continue

            if nome.upper().strip() in ["DIRETA", "INDIRETA"]:
                continue

            if normalizar_coluna_excel_s5(modelo) == "MODELO":
                continue

            if normalizar_coluna_excel_s5(marca) == "MARCA":
                continue

            todos_itens.append({
                "FAMILIA": normalizar_familia_aba_s5(aba),
                "ITEM": item,
                "MARCA": marca,
                "MODELO": modelo,
                "NOME": nome,
                "CODIGO": codigo
            })

    if not todos_itens:
        return pd.DataFrame()

    df_final = pd.DataFrame(todos_itens)

    df_final = df_final.drop_duplicates(
        subset=["FAMILIA", "MODELO", "CODIGO"],
        keep="first"
    )

    return df_final


@st.cache_data(ttl=15, show_spinner=False)
def listar_clientes_sistema5_banco(categoria=""):
    """
    Retorna clientes já salvos na tabela sistema5_clientes.
    Usado para popular dropdown em SISTEMA 5 PROPRIOS.
    """
    categoria = normalizar_categoria_sistema5(categoria) if categoria else ""

    if categoria:
        return pd.read_sql_query("""
        SELECT DISTINCT cliente_base
        FROM sistema5_clientes
        WHERE categoria = ?
        AND cliente_base IS NOT NULL AND cliente_base != ''
        ORDER BY cliente_base
        """, conn, params=(categoria,))

    return pd.read_sql_query("""
    SELECT DISTINCT cliente_base
    FROM sistema5_clientes
    WHERE cliente_base IS NOT NULL AND cliente_base != ''
    ORDER BY cliente_base
    """, conn)


@st.cache_data(ttl=15, show_spinner=False)
def listar_fabricas_sistema5_banco(cliente_base="", categoria=""):
    """
    Retorna fabricas de duas fontes: sistema5_fabricas + registros.
    Unifica para o selectbox de fabrica.
    Retorna vazio se cliente_base não for informado — nunca mistura clientes.
    """
    cliente_base = clean(cliente_base).upper()
    categoria = normalizar_categoria_sistema5(categoria) if categoria else ""

    # Sem cliente definido, não faz sentido listar fábricas
    if not cliente_base:
        return pd.DataFrame(columns=["fabrica", "ce_bri", "endereco_fabrica", "origem"])

    params_s5 = [cliente_base]
    where_s5_parts = ["UPPER(c.cliente_base) = UPPER(?)"]
    if categoria:
        where_s5_parts.append("c.categoria = ?")
        params_s5.append(categoria)
    where_s5 = "WHERE " + " AND ".join(where_s5_parts)

    df_s5 = pd.read_sql_query(f"""
    SELECT DISTINCT
        f.fabrica,
        f.ce_bri,
        f.endereco_fabrica,
        'Sistema 5' AS origem
    FROM sistema5_fabricas f
    INNER JOIN sistema5_clientes c ON c.id = f.cliente_id
    {where_s5}
    AND f.fabrica IS NOT NULL AND f.fabrica != ''
    ORDER BY f.fabrica
    """, conn, params=tuple(params_s5))

    df_reg = pd.read_sql_query("""
    SELECT DISTINCT
        fabrica,
        ce_bri,
        endereco_fabrica,
        'Registros' AS origem
    FROM registros
    WHERE UPPER(cliente_base) = UPPER(?)
    AND fabrica IS NOT NULL AND fabrica != ''
    ORDER BY fabrica
    """, conn, params=(cliente_base,))

    combinado = pd.concat([df_reg, df_s5], ignore_index=True)
    combinado = combinado.drop_duplicates(subset=["fabrica"], keep="first")
    return combinado.sort_values("fabrica").reset_index(drop=True)


@st.cache_data(ttl=30, show_spinner=False)
def buscar_fabricante_por_fabrica_s5(cliente_base, fabrica, ce_bri=""):
    """
    Para RECERTIFICACAO: busca a marca mais frequente nos itens
    ja salvos para esta fabrica (certificados ou sistema5_itens).
    """
    cliente_base = clean(cliente_base).upper()
    fabrica = clean(fabrica).upper()
    ce_bri = clean(ce_bri).upper()

    if ce_bri:
        resultado = pd.read_sql_query("""
        SELECT marca, COUNT(*) AS freq
        FROM itens
        WHERE certificado_id IN (
            SELECT id FROM certificados WHERE UPPER(ce_bri) = UPPER(?)
        )
        AND marca IS NOT NULL AND marca != ''
        GROUP BY UPPER(marca)
        ORDER BY freq DESC
        LIMIT 1
        """, conn, params=(ce_bri,))
        if not resultado.empty:
            return clean(resultado.iloc[0]["marca"])

    params = []
    where_parts = []
    if cliente_base:
        where_parts.append("UPPER(cliente_base) = UPPER(?)")
        params.append(cliente_base)
    if fabrica:
        where_parts.append("UPPER(fabrica) = UPPER(?)")
        params.append(fabrica)

    if not where_parts:
        return ""

    resultado = pd.read_sql_query(f"""
    SELECT marca, COUNT(*) AS freq
    FROM sistema5_itens
    WHERE {" AND ".join(where_parts)}
    AND marca IS NOT NULL AND marca != ''
    GROUP BY UPPER(marca)
    ORDER BY freq DESC
    LIMIT 1
    """, conn, params=tuple(params))

    return clean(resultado.iloc[0]["marca"]) if not resultado.empty else ""


@st.cache_data(ttl=30, show_spinner=False)
def ip_processo_ja_existe_sistema5(ip_processo, cliente_base="", fabrica=""):
    """
    Retorna os processos já salvos com o mesmo IP.
    Filtra por cliente_base e fabrica se informados.
    """
    ip = normalizar_ip_processo(clean(ip_processo).upper())

    where = ["UPPER(a.ip_processo) = ?"]
    params = [ip]

    if clean(cliente_base):
        where.append("UPPER(c.cliente_base) = UPPER(?)")
        params.append(clean(cliente_base))

    if clean(fabrica):
        where.append("UPPER(f.fabrica) = UPPER(?)")
        params.append(clean(fabrica))

    sql = f"""
    SELECT
        a.id AS arquivo_id,
        c.categoria,
        c.cliente_base,
        f.fabrica,
        a.tipo_processo,
        a.ip_processo,
        a.data_processo,
        a.arquivo_nome,
        COUNT(i.id) AS qtd_itens
    FROM sistema5_arquivos a
    INNER JOIN sistema5_clientes c ON c.id = a.cliente_id
    INNER JOIN sistema5_fabricas f ON f.id = a.fabrica_id
    LEFT JOIN sistema5_itens i ON i.arquivo_id = a.id
    WHERE {" AND ".join(where)}
    GROUP BY a.id
    ORDER BY a.id DESC
    """

    return pd.read_sql_query(sql, conn, params=tuple(params))


def deletar_processo_sistema5(arquivo_id):
    """
    Remove um processo do Sistema 5 e todos os seus itens.
    Retorna o número de itens deletados.
    """
    arquivo_id = int(arquivo_id)

    qtd = cursor.execute(
        "SELECT COUNT(*) FROM sistema5_itens WHERE arquivo_id = ?",
        (arquivo_id,)
    ).fetchone()[0]

    cursor.execute("DELETE FROM sistema5_itens WHERE arquivo_id = ?", (arquivo_id,))
    cursor.execute("DELETE FROM sistema5_arquivos WHERE id = ?", (arquivo_id,))
    commit_seguro()

    return qtd


def mover_processo_para_fabrica(arquivo_id, nova_fabrica_id):
    """
    Move um processo (arquivo) de uma fábrica para outra dentro do mesmo cliente.
    Atualiza sistema5_arquivos.fabrica_id e todos os itens em sistema5_itens
    (fabrica, ce_bri, endereco_fabrica) num único commit.
    """
    arquivo_id    = int(arquivo_id)
    nova_fabrica_id = int(nova_fabrica_id)

    destino = cursor.execute(
        "SELECT fabrica, ce_bri, endereco_fabrica, cliente_id FROM sistema5_fabricas WHERE id = ?",
        (nova_fabrica_id,)
    ).fetchone()
    if not destino:
        raise ValueError("Fábrica de destino não encontrada no banco.")

    nova_fab_nome, nova_ce_bri, nova_endereco, nova_cliente_id = destino
    nova_ce_bri  = nova_ce_bri  or ""
    nova_endereco = nova_endereco or ""

    cursor.execute(
        "UPDATE sistema5_arquivos SET fabrica_id = ?, cliente_id = ? WHERE id = ?",
        (nova_fabrica_id, nova_cliente_id, arquivo_id)
    )
    cursor.execute(
        """UPDATE sistema5_itens
           SET fabrica = ?, ce_bri = ?, endereco_fabrica = ?
           WHERE arquivo_id = ?""",
        (nova_fab_nome, nova_ce_bri, nova_endereco, arquivo_id)
    )
    commit_seguro()
    return nova_fab_nome


def buscar_processos_por_ip(ip_texto):
    """Busca processos no Sistema 5 cujo IP contenha o texto digitado."""
    termo = f"%{clean(ip_texto)}%"
    return pd.read_sql_query("""
    SELECT
        a.id AS arquivo_id,
        c.categoria,
        c.cliente_base,
        f.fabrica,
        f.ce_bri,
        a.ip_processo,
        a.tipo_processo,
        a.data_processo
    FROM sistema5_arquivos a
    INNER JOIN sistema5_clientes c ON c.id = a.cliente_id
    INNER JOIN sistema5_fabricas f ON f.id = a.fabrica_id
    WHERE UPPER(a.ip_processo) LIKE UPPER(?)
    ORDER BY c.cliente_base, f.fabrica, a.ip_processo
    """, conn, params=(termo,))


def verificar_itens_sem_medidas(cliente_base=""):
    """
    Retorna itens do Sistema 5 cujo NOME não contém padrão de medidas.
    Padrões reconhecidos: 25X15, 25 X 15, 30CM, 15MM, 2M, etc.
    """
    _pat = re.compile(
        r'\b\d+\s*[Xx×]\s*\d+'   # 25X15, 25 x 15, 25×15
        r'|\b\d+\s*CM\b'          # 30CM, 30 CM
        r'|\b\d+\s*MM\b'          # 15MM
        r'|\b\d+\s*M\b',          # 2M
        re.IGNORECASE
    )
    params = []
    where  = "WHERE nome IS NOT NULL AND TRIM(nome) != ''"
    if clean(cliente_base):
        where += " AND UPPER(cliente_base) = UPPER(?)"
        params.append(clean(cliente_base))

    df = pd.read_sql_query(f"""
    SELECT
        cliente_base AS CLIENTE,
        fabrica      AS FABRICA,
        ip_processo  AS IP,
        tipo_processo AS TIPO,
        data_processo AS DATA,
        marca  AS MARCA,
        modelo AS MODELO,
        nome   AS NOME
    FROM sistema5_itens
    {where}
    ORDER BY cliente_base, fabrica, ip_processo, modelo
    """, conn, params=params if params else None)

    if df.empty:
        return df

    return df[~df["NOME"].apply(lambda n: bool(_pat.search(str(n))))].copy()


@st.cache_data(ttl=60, show_spinner=False)
def listar_todas_fabricas_para_mover():
    """Lista todas as fábricas do Sistema 5 para usar como destino no mover em lote."""
    return pd.read_sql_query("""
    SELECT f.id, f.fabrica, f.ce_bri, c.cliente_base, c.categoria
    FROM sistema5_fabricas f
    INNER JOIN sistema5_clientes c ON c.id = f.cliente_id
    ORDER BY c.cliente_base, f.fabrica
    """, conn)


def salvar_inclusao_sistema5(categoria, cliente_base, fabrica, ce_bri, endereco_fabrica, tipo_processo, ip_processo, data_processo, arquivo_nome, df_itens):
    categoria = normalizar_categoria_sistema5(categoria)
    cliente_base = clean(cliente_base).upper()
    fabrica = clean(fabrica).upper()
    ce_bri = clean(ce_bri).upper()
    endereco_fabrica = clean(endereco_fabrica)
    tipo_processo = clean(tipo_processo).upper()
    ip_processo = normalizar_ip_processo(clean(ip_processo).upper())
    # Segurança extra (defesa em profundidade): garante que data_processo sempre
    # chega no banco em formato ISO (AAAA-MM-DD), mesmo que algum caminho não
    # normalize antes de chamar esta função. Formato errado quebra a ordenação
    # de "processo mais recente" em todo o sistema.
    data_processo, _ = normalizar_data_processo_manual(data_processo)

    cliente_id = get_or_create_cliente_sistema5(categoria, cliente_base)
    fabrica_id = get_or_create_fabrica_sistema5(cliente_id, fabrica, ce_bri, endereco_fabrica)

    cursor.execute("""
    INSERT INTO sistema5_arquivos (
        cliente_id, fabrica_id, tipo_processo, ip_processo, data_processo, arquivo_nome, data_upload
    )
    VALUES (?, ?, ?, ?, ?, ?, ?)
    """, (
        cliente_id,
        fabrica_id,
        tipo_processo,
        ip_processo,
        data_processo,
        arquivo_nome,
        datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    ))
    commit_seguro()
    arquivo_id = cursor.lastrowid

    total = 0

    for _, r in df_itens.iterrows():
        cursor.execute("""
        INSERT INTO sistema5_itens (
            arquivo_id, cliente_base, categoria, fabrica, ce_bri, endereco_fabrica,
            tipo_processo, ip_processo, data_processo, familia, item, marca, modelo, nome, codigo, modelo_ref_key,
            arquivo_nome, data_upload
        )
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            arquivo_id,
            cliente_base,
            categoria,
            fabrica,
            ce_bri,
            endereco_fabrica,
            tipo_processo,
            ip_processo,
            data_processo,
            clean(r.get("FAMILIA", "")),
            clean(r.get("ITEM", "")),
            clean(r.get("MARCA", "")),
            clean(r.get("MODELO", "")),
            clean(r.get("NOME", "")),
            clean(r.get("CODIGO", "")),
            referencia_inicial_chave_modelo(clean(r.get("MODELO", ""))),
            arquivo_nome,
            datetime.now().strftime("%d/%m/%Y %H:%M:%S")
        ))
        total += 1

    commit_seguro()
    return total


def buscar_item_sistema5_confirmacao(valor_ref, _debug_ref=None):
    """Envoltório: o resultado depende do 'Filtro rigoroso', então o valor do filtro
    entra na chave do cache (antes, ligar/desligar o filtro devolvia o resultado
    antigo guardado por até 60 s)."""
    return _buscar_item_sistema5_confirmacao_cache(
        valor_ref, _debug_ref, bool(st.session_state.get("filtro_referencia_rigoroso", False))
    )


# mantém o .clear() que o resto do app já usa nesta função
buscar_item_sistema5_confirmacao.clear = lambda: _buscar_item_sistema5_confirmacao_cache.clear()


@st.cache_data(ttl=60, show_spinner=False)
def _buscar_item_sistema5_confirmacao_cache(valor_ref, _debug_ref=None, filtro_rig=False):
    """_debug_ref: se igual a valor_ref (após limpeza), imprime diagnóstico
    detalhado de cada etapa da busca — usado para investigar por que uma
    referência específica está trazendo o processo errado."""
    ref = clean(valor_ref)
    if not ref:
        return None

    ref_key = referencia_chave_exata(ref)
    ref_sem_zero = ref.lstrip("0") or ref
    _mostrar_debug = _debug_ref and clean(_debug_ref) == ref

    if _mostrar_debug:
        st.info(f"🔎 **DIAGNÓSTICO para referência '{ref}'**")
        st.caption(f"ref_key calculada: {ref_key!r}")

        # Diagnóstico extra: mostra TODOS os registros que contêm essa referência
        # no MODELO, independente do modelo_ref_key salvo — revela se algum
        # processo tem modelo_ref_key diferente do esperado (o que faria ele
        # nunca ser encontrado pela busca exata do Passo 1).
        _todos_com_ref = pd.read_sql_query("""
        SELECT id AS ID_SISTEMA5, modelo AS MODELO, modelo_ref_key AS MODELO_REF_KEY,
               data_processo AS DATA_PROCESSO, arquivo_nome AS ARQUIVO_ORIGEM
        FROM sistema5_itens
        WHERE UPPER(modelo) LIKE UPPER(?)
        ORDER BY id DESC
        """, conn, params=(f"%{ref}%",))
        st.warning(f"🔎 **Diagnóstico extra** — TODOS os registros com '{ref}' no modelo (independente do modelo_ref_key salvo): {len(_todos_com_ref)} encontrado(s)")
        if not _todos_com_ref.empty:
            st.dataframe(_todos_com_ref, use_container_width=True)
            _chaves_distintas = _todos_com_ref["MODELO_REF_KEY"].unique()
            if len(_chaves_distintas) > 1:
                st.error(f"❌ ACHADO: existem {len(_chaves_distintas)} valores DIFERENTES de modelo_ref_key para a mesma referência: {list(_chaves_distintas)}. "
                        f"Isso faz a busca exata (Passo 1) só encontrar os que batem com '{ref_key}', ignorando os outros!")

    # 1. Busca por modelo_ref_key exato
    resultado = pd.read_sql_query("""
    SELECT
        marca AS MARCA,
        modelo AS MODELO,
        nome AS NOME,
        codigo AS CODIGO,
        ip_processo AS IP_PROCESSO,
        ce_bri AS CE_BRI,
        NULL AS REGISTRO,
        endereco_fabrica AS ENDERECO,
        fabrica AS FABRICA,
        tipo_processo AS TIPO_PROCESSO,
        data_processo AS DATA_PROCESSO,
        familia AS FAMILIA,
        arquivo_nome AS ARQUIVO_ORIGEM,
        modelo_ref_key AS MODELO_REF_KEY,
        data_upload AS DATA_UPLOAD_RAW,
        id AS ID_SISTEMA5
    FROM sistema5_itens
    WHERE modelo_ref_key = ?
      AND UPPER(COALESCE(familia,'')) NOT LIKE '%DESCONSIDER%'
    ORDER BY COALESCE(
        data_processo,
        substr(data_upload,7,4) || '-' || substr(data_upload,4,2) || '-' || substr(data_upload,1,2),
        '1900-01-01'
    ) DESC, id DESC
    LIMIT 10
    """, conn, params=(ref_key,))

    if _mostrar_debug:
        st.caption(f"Passo 1 — busca por modelo_ref_key = '{ref_key}': **{len(resultado)}** linha(s) encontrada(s)")
        if not resultado.empty:
            st.dataframe(resultado[["ID_SISTEMA5", "MODELO", "MODELO_REF_KEY", "DATA_PROCESSO", "DATA_UPLOAD_RAW", "ARQUIVO_ORIGEM"]], use_container_width=True)

    # CORRIGIDO: antes, se o Passo 1 achasse QUALQUER linha (mesmo 1 só), o sistema
    # parava e nunca tentava a busca mais ampla (LIKE) — então, se algum processo
    # tivesse modelo_ref_key salvo diferente (de uma versão antiga do sistema, ou
    # gravado errado), ele nunca entrava na disputa e o mais recente podia ficar de
    # fora silenciosamente. Agora SEMPRE roda os dois caminhos e junta os resultados,
    # garantindo que nenhum processo fique escondido por causa de modelo_ref_key
    # desatualizado.
    candidatos_like = pd.read_sql_query("""
    SELECT
        marca AS MARCA,
        modelo AS MODELO,
        nome AS NOME,
        codigo AS CODIGO,
        ip_processo AS IP_PROCESSO,
        ce_bri AS CE_BRI,
        NULL AS REGISTRO,
        endereco_fabrica AS ENDERECO,
        fabrica AS FABRICA,
        tipo_processo AS TIPO_PROCESSO,
        data_processo AS DATA_PROCESSO,
        familia AS FAMILIA,
        arquivo_nome AS ARQUIVO_ORIGEM,
        modelo_ref_key AS MODELO_REF_KEY,
        data_upload AS DATA_UPLOAD_RAW,
        id AS ID_SISTEMA5
    FROM sistema5_itens
    WHERE UPPER(modelo) LIKE UPPER(?)
      AND UPPER(COALESCE(familia,'')) NOT LIKE '%DESCONSIDER%'
    ORDER BY COALESCE(
        data_processo,
        substr(data_upload,7,4) || '-' || substr(data_upload,4,2) || '-' || substr(data_upload,1,2),
        '1900-01-01'
    ) DESC, id DESC
    LIMIT 100
    """, conn, params=(f"{ref}%",))

    if _mostrar_debug:
        st.caption(f"Passo 1b — busca ampla por LIKE '{ref}%' (roda sempre agora): **{len(candidatos_like)}** linha(s) encontrada(s)")
        if not candidatos_like.empty:
            st.dataframe(candidatos_like[["ID_SISTEMA5", "MODELO", "MODELO_REF_KEY", "DATA_PROCESSO"]], use_container_width=True)

    # Junta os dois conjuntos (exato + LIKE) e remove duplicatas por ID
    if not resultado.empty or not candidatos_like.empty:
        resultado = pd.concat([resultado, candidatos_like], ignore_index=True)
        resultado = resultado.drop_duplicates(subset=["ID_SISTEMA5"])
        # Reordena pelo critério de data (o concat pode ter embaralhado a ordem)
        resultado["_ord"] = resultado.apply(
            lambda r: r["DATA_PROCESSO"] if pd.notna(r["DATA_PROCESSO"]) and r["DATA_PROCESSO"]
            else (
                f"{r['DATA_UPLOAD_RAW'][6:10]}-{r['DATA_UPLOAD_RAW'][3:5]}-{r['DATA_UPLOAD_RAW'][0:2]}"
                if pd.notna(r["DATA_UPLOAD_RAW"]) and r["DATA_UPLOAD_RAW"] and len(str(r["DATA_UPLOAD_RAW"])) >= 10
                else "1900-01-01"
            ),
            axis=1
        )
        resultado = resultado.sort_values("_ord", ascending=False, kind="mergesort").drop(columns=["_ord"])

    # Valida que o modelo encontrado realmente corresponde à referência
    if not resultado.empty:
        resultado = filtrar_resultado_por_referencia_exata(resultado, ref)
        if _mostrar_debug:
            st.caption(f"Passo 2 — após juntar os dois caminhos + filtrar_resultado_por_referencia_exata: **{len(resultado)}** linha(s) restante(s)")
            if not resultado.empty:
                st.dataframe(resultado[["ID_SISTEMA5", "MODELO", "DATA_PROCESSO"]], use_container_width=True)
            else:
                st.warning("⚠️ O filtro de referência exata REMOVEU todos os candidatos! (isso indica que o MODELO salvo não bate com o padrão esperado da referência)")

    if resultado.empty:
        if _mostrar_debug:
            st.error("❌ Nenhum resultado em nenhuma das duas buscas — retornaria None.")
        return None

    item = resultado.iloc[0].to_dict()

    if _mostrar_debug:
        st.success(f"✅ ESCOLHIDO: MODELO='{item['MODELO']}' | DATA_PROCESSO={item['DATA_PROCESSO']} | ID={item['ID_SISTEMA5']}")

    ce_bri = clean(item.get("CE_BRI"))
    familia = clean(item.get("FAMILIA"))

    ip_bri_oficial = None
    if ce_bri and familia:
        oficial = pd.read_sql_query("""
        SELECT ip_bri
        FROM certificados
        WHERE UPPER(ce_bri) = UPPER(?)
        AND familia = ?
        ORDER BY rev DESC, id DESC
        LIMIT 1
        """, conn, params=(ce_bri, familia))
        if not oficial.empty:
            ip_bri_oficial = clean(oficial.iloc[0]["ip_bri"])

    if ip_bri_oficial:
        item["IP_BRI"] = ip_bri_oficial
    else:
        ip_bri_manual = buscar_ip_bri_manual_familia(ce_bri, familia) if "buscar_ip_bri_manual_familia" in globals() else ""
        item["IP_BRI"] = ip_bri_manual if ip_bri_manual else familia

    if ce_bri and familia:
        registro_complementar = pd.read_sql_query("""
        SELECT registro
        FROM registros
        WHERE UPPER(ce_bri) = UPPER(?)
        AND familia = ?
        ORDER BY id DESC
        LIMIT 1
        """, conn, params=(ce_bri, familia))
        if not registro_complementar.empty:
            item["REGISTRO"] = registro_complementar.iloc[0]["registro"]

    return item


@st.cache_data(ttl=20, show_spinner=False)
def listar_sistema5_resumo():
    return pd.read_sql_query("""
    SELECT
        c.categoria,
        c.cliente_base,
        f.fabrica,
        f.ce_bri,
        f.endereco_fabrica,
        a.tipo_processo,
        a.ip_processo,
        a.data_processo,
        a.arquivo_nome,
        COUNT(i.id) AS qtd_itens
    FROM sistema5_clientes c
    LEFT JOIN sistema5_fabricas f ON f.cliente_id = c.id
    LEFT JOIN sistema5_arquivos a ON a.fabrica_id = f.id
    LEFT JOIN sistema5_itens i ON i.arquivo_id = a.id
    GROUP BY c.categoria, c.cliente_base, f.fabrica, f.ce_bri, f.endereco_fabrica,
             a.tipo_processo, a.ip_processo, a.data_processo, a.arquivo_nome
    ORDER BY c.categoria, c.cliente_base, f.fabrica, a.data_processo DESC
    """, conn)


@st.cache_data(ttl=30, show_spinner=False)
def buscar_dados_fabrica_existente(cliente_base="", fabrica="", ce_bri=""):
    cliente_base = clean(cliente_base).upper()
    fabrica = clean(fabrica)
    ce_bri = clean(ce_bri).upper()

    where = []
    params = []

    if cliente_base:
        where.append("UPPER(cliente_base) = UPPER(?)")
        params.append(cliente_base)

    if fabrica:
        where.append("UPPER(fabrica) = UPPER(?)")
        params.append(fabrica)

    if ce_bri:
        where.append("UPPER(ce_bri) = UPPER(?)")
        params.append(ce_bri)

    if not where:
        return None

    sql = f"""
    SELECT
        cliente_base,
        fabrica,
        ce_bri,
        endereco_fabrica
    FROM registros
    WHERE {" AND ".join(where)}
    ORDER BY id DESC
    LIMIT 1
    """

    resultado = pd.read_sql_query(sql, conn, params=tuple(params))

    if resultado.empty:
        return None

    return resultado.iloc[0].to_dict()


@st.cache_data(ttl=30, show_spinner=False)
def listar_fabricas_existentes_para_sistema5(cliente_base=""):
    cliente_base = clean(cliente_base).upper()

    if cliente_base:
        return pd.read_sql_query("""
        SELECT DISTINCT
            fabrica,
            ce_bri,
            endereco_fabrica
        FROM registros
        WHERE UPPER(cliente_base) = UPPER(?)
        AND fabrica IS NOT NULL
        AND fabrica != ''
        ORDER BY fabrica
        """, conn, params=(cliente_base,))

    return pd.read_sql_query("""
    SELECT DISTINCT
        cliente_base,
        fabrica,
        ce_bri,
        endereco_fabrica
    FROM registros
    WHERE fabrica IS NOT NULL
    AND fabrica != ''
    ORDER BY cliente_base, fabrica
    """, conn)


def extrair_codigo_fabrica_nome(nome):
    texto = clean(nome).upper()

    # Remove a parte do IP do nome antes de procurar a fábrica
    # Ex: "INCLUSÃO 01-03-26 F01 IP-0707-26" → remove "IP-0707-26"
    texto_sem_ip = re.sub(r"\bIP[-\s]*[\d\-]+", "", texto)

    # Procura padrão de fábrica: F01, F02, F016, etc — exige espaço ou início antes do F
    match = re.search(r"(?<![A-Z\d])F\s*0*(\d{1,3})(?!\d)", texto_sem_ip)
    if match:
        numero = int(match.group(1))
        return f"F{numero:02d}"
    return ""


def normalizar_familia_aba_s5(nome_aba):
    texto = clean(nome_aba).upper()
    numeros = re.findall(r"\d+", texto)
    if numeros:
        return str(int(numeros[0]))
    return texto


@st.cache_data(ttl=30, show_spinner=False)
def buscar_fabrica_por_codigo_s5(cliente_base, codigo_fabrica):
    cliente_base = clean(cliente_base).upper()
    codigo_fabrica = clean(codigo_fabrica).upper()

    if not cliente_base or not codigo_fabrica:
        return None

    numero = re.sub(r"\D", "", codigo_fabrica)
    if numero:
        numero_int = str(int(numero))
        codigo_padrao = f"F{int(numero):02d}"
    else:
        numero_int = ""
        codigo_padrao = codigo_fabrica

    resultado = pd.read_sql_query("""
    SELECT
        cliente_base,
        fabrica,
        ce_bri,
        endereco_fabrica
    FROM registros
    WHERE UPPER(cliente_base) = UPPER(?)
    AND (
        UPPER(fabrica) LIKE ?
        OR UPPER(fabrica) LIKE ?
        OR UPPER(fabrica) LIKE ?
    )
    ORDER BY id DESC
    LIMIT 1
    """, conn, params=(
        cliente_base,
        f"%{codigo_padrao}%",
        f"%F{numero_int}%" if numero_int else f"%{codigo_fabrica}%",
        f"%FÁBRICA {numero_int}%" if numero_int else f"%{codigo_fabrica}%"
    ))

    if resultado.empty:
        return None

    return resultado.iloc[0].to_dict()


@st.cache_data(ttl=30, show_spinner=False)
def listar_processos_sistema5_cached():
    return pd.read_sql_query("""
    SELECT
        a.id AS arquivo_id,
        c.categoria,
        c.cliente_base,
        f.fabrica,
        f.ce_bri,
        f.endereco_fabrica,
        a.tipo_processo,
        a.ip_processo,
        a.data_processo,
        a.arquivo_nome,
        COUNT(i.id) AS qtd_itens
    FROM sistema5_arquivos a
    INNER JOIN sistema5_clientes c ON c.id = a.cliente_id
    INNER JOIN sistema5_fabricas f ON f.id = a.fabrica_id
    LEFT JOIN sistema5_itens i ON i.arquivo_id = a.id
    GROUP BY
        a.id, c.categoria, c.cliente_base, f.fabrica,
        f.ce_bri, f.endereco_fabrica, a.tipo_processo,
        a.ip_processo, a.data_processo, a.arquivo_nome
    ORDER BY c.categoria, c.cliente_base, f.fabrica, a.data_processo DESC, a.id DESC
    """, conn)


@st.cache_data(ttl=20, show_spinner=False)
def listar_processos_sistema5():
    return pd.read_sql_query("""
    SELECT
        a.id AS arquivo_id,
        c.categoria,
        c.cliente_base,
        f.fabrica,
        f.ce_bri,
        f.endereco_fabrica,
        a.tipo_processo,
        a.ip_processo,
        a.data_processo,
        a.arquivo_nome,
        COUNT(i.id) AS qtd_itens
    FROM sistema5_arquivos a
    INNER JOIN sistema5_clientes c
    ON c.id = a.cliente_id
    INNER JOIN sistema5_fabricas f
    ON f.id = a.fabrica_id
    LEFT JOIN sistema5_itens i
    ON i.arquivo_id = a.id
    GROUP BY
        a.id,
        c.categoria,
        c.cliente_base,
        f.fabrica,
        f.ce_bri,
        f.endereco_fabrica,
        a.tipo_processo,
        a.ip_processo,
        a.data_processo,
        a.arquivo_nome
    ORDER BY
        c.categoria,
        c.cliente_base,
        f.fabrica,
        a.data_processo DESC,
        a.id DESC
    """, conn)


@st.cache_data(ttl=30, show_spinner=False)
def buscar_itens_processo_sistema5(arquivo_id, termo=""):
    termo = clean(termo)

    if termo:
        return pd.read_sql_query("""
        SELECT
            familia,
            item,
            marca,
            modelo,
            nome,
            codigo,
            ce_bri,
            endereco_fabrica,
            tipo_processo,
            ip_processo,
            data_processo,
            arquivo_nome
        FROM sistema5_itens
        WHERE arquivo_id = ?
        AND (
            UPPER(modelo) LIKE UPPER(?)
            OR UPPER(marca) LIKE UPPER(?)
            OR UPPER(nome) LIKE UPPER(?)
            OR codigo LIKE ?
        )
        ORDER BY CAST(familia AS INTEGER), CAST(item AS INTEGER), modelo
        """, conn, params=(
            arquivo_id,
            f"{termo}%",
            f"%{termo}%",
            f"%{termo}%",
            f"%{termo}%"
        ))

    return pd.read_sql_query("""
    SELECT
        familia,
        item,
        marca,
        modelo,
        nome,
        codigo,
        ce_bri,
        endereco_fabrica,
        tipo_processo,
        ip_processo,
        data_processo,
        arquivo_nome
    FROM sistema5_itens
    WHERE arquivo_id = ?
    ORDER BY CAST(familia AS INTEGER), CAST(item AS INTEGER), modelo
    """, conn, params=(arquivo_id,))


# Limpeza automática de itens antigos do Sistema 5 marcados como DESCONSIDERADO
try:
    limpar_itens_desconsiderados_sistema5()
except Exception:
    pass


@st.cache_data(ttl=30, show_spinner=False)
def pesquisar_global_sistema5(termo):
    termo = clean(termo)

    if not termo:
        return pd.DataFrame()

    return pd.read_sql_query("""
    SELECT
        cliente_base,
        categoria,
        fabrica,
        ce_bri,
        endereco_fabrica,
        tipo_processo,
        ip_processo,
        data_processo,
        familia,
        item,
        marca,
        modelo,
        nome,
        codigo,
        arquivo_nome,
        data_upload
    FROM sistema5_itens
    WHERE
        UPPER(modelo) LIKE UPPER(?)
        OR codigo LIKE ?
        OR UPPER(marca) LIKE UPPER(?)
        OR UPPER(nome) LIKE UPPER(?)
        OR UPPER(ip_processo) LIKE UPPER(?)
        OR UPPER(ce_bri) LIKE UPPER(?)
        OR UPPER(fabrica) LIKE UPPER(?)
        OR UPPER(cliente_base) LIKE UPPER(?)
        OR UPPER(arquivo_nome) LIKE UPPER(?)
    ORDER BY
        COALESCE(
            data_processo,
            substr(data_upload,7,4) || '-' || substr(data_upload,4,2) || '-' || substr(data_upload,1,2),
            '1900-01-01'
        ) DESC,
        id DESC
    """, conn, params=(
        f"{termo}%",
        f"%{termo}%",
        f"%{termo}%",
        f"%{termo}%",
        f"%{termo}%",
        f"%{termo}%",
        f"%{termo}%",
        f"%{termo}%",
        f"%{termo}%"
    ))



# ==========================================
# PAINEL DE COBERTURA
# ==========================================

@st.cache_data(ttl=60, show_spinner=False)
def cobertura_resumo_geral():
    dados = {}

    try:
        dados["clientes_registros"] = cursor.execute("""
        SELECT COUNT(DISTINCT cliente_base)
        FROM registros
        WHERE cliente_base IS NOT NULL AND cliente_base != ''
        """).fetchone()[0]
    except Exception:
        dados["clientes_registros"] = 0

    try:
        dados["fabricas_registros"] = cursor.execute("""
        SELECT COUNT(DISTINCT cliente_base || '|' || fabrica)
        FROM registros
        WHERE fabrica IS NOT NULL AND fabrica != ''
        """).fetchone()[0]
    except Exception:
        dados["fabricas_registros"] = 0

    try:
        dados["familias_registros"] = cursor.execute("""
        SELECT COUNT(DISTINCT ce_bri || '|' || familia)
        FROM registros
        WHERE ce_bri IS NOT NULL AND ce_bri != ''
        AND familia IS NOT NULL AND familia != ''
        """).fetchone()[0]
    except Exception:
        dados["familias_registros"] = 0

    try:
        dados["familias_sistema5"] = cursor.execute("""
        SELECT COUNT(DISTINCT ce_bri || '|' || familia)
        FROM sistema5_itens
        WHERE ce_bri IS NOT NULL AND ce_bri != ''
        AND familia IS NOT NULL AND familia != ''
        """).fetchone()[0]
    except Exception:
        dados["familias_sistema5"] = 0

    try:
        dados["itens_sistema5"] = cursor.execute("""
        SELECT COUNT(*)
        FROM sistema5_itens
        """).fetchone()[0]
    except Exception:
        dados["itens_sistema5"] = 0

    try:
        dados["pendentes_ip_bri"] = len(listar_ip_bri_pendentes_sistema5())
    except Exception:
        dados["pendentes_ip_bri"] = 0

    return dados


@st.cache_data(ttl=60, show_spinner=False)
def cobertura_fabricas():
    return pd.read_sql_query("""
    WITH chaves AS (
        SELECT DISTINCT cliente_base, fabrica, ce_bri
        FROM registros
        WHERE fabrica IS NOT NULL AND fabrica != ''

        UNION

        SELECT DISTINCT cliente_base, fabrica, ce_bri
        FROM sistema5_itens
        WHERE fabrica IS NOT NULL AND fabrica != ''
    ),
    familias_reg AS (
        SELECT
            cliente_base,
            fabrica,
            ce_bri,
            COUNT(DISTINCT familia) AS familias_registros
        FROM registros
        WHERE fabrica IS NOT NULL AND fabrica != ''
        GROUP BY cliente_base, fabrica, ce_bri
    ),
    familias_s5 AS (
        SELECT
            cliente_base,
            fabrica,
            ce_bri,
            COUNT(DISTINCT familia) AS familias_sistema5,
            COUNT(*) AS itens_sistema5
        FROM sistema5_itens
        WHERE fabrica IS NOT NULL AND fabrica != ''
        GROUP BY cliente_base, fabrica, ce_bri
    ),
    pendentes AS (
        SELECT
            s.cliente_base,
            s.fabrica,
            s.ce_bri,
            COUNT(DISTINCT s.familia) AS familias_pendentes_ip_bri
        FROM sistema5_itens s
        LEFT JOIN certificados c
        ON UPPER(c.ce_bri) = UPPER(s.ce_bri)
        AND c.familia = s.familia
        LEFT JOIN ip_bri_familias m
        ON UPPER(m.ce_bri) = UPPER(s.ce_bri)
        AND m.familia = s.familia
        WHERE s.ce_bri IS NOT NULL
        AND s.ce_bri != ''
        AND s.familia IS NOT NULL
        AND s.familia != ''
        AND c.ip_bri IS NULL
        AND m.ip_bri IS NULL
        GROUP BY s.cliente_base, s.fabrica, s.ce_bri
    )
    SELECT
        chaves.cliente_base,
        chaves.fabrica,
        chaves.ce_bri,
        COALESCE(r.familias_registros, 0) AS familias_registros,
        COALESCE(s.familias_sistema5, 0) AS familias_sistema5,
        COALESCE(s.itens_sistema5, 0) AS itens_sistema5,
        COALESCE(p.familias_pendentes_ip_bri, 0) AS familias_pendentes_ip_bri
    FROM chaves
    LEFT JOIN familias_reg r
    ON UPPER(r.cliente_base) = UPPER(chaves.cliente_base)
    AND UPPER(r.fabrica) = UPPER(chaves.fabrica)
    AND UPPER(r.ce_bri) = UPPER(chaves.ce_bri)
    LEFT JOIN familias_s5 s
    ON UPPER(s.cliente_base) = UPPER(chaves.cliente_base)
    AND UPPER(s.fabrica) = UPPER(chaves.fabrica)
    AND UPPER(s.ce_bri) = UPPER(chaves.ce_bri)
    LEFT JOIN pendentes p
    ON UPPER(p.cliente_base) = UPPER(chaves.cliente_base)
    AND UPPER(p.fabrica) = UPPER(chaves.fabrica)
    AND UPPER(p.ce_bri) = UPPER(chaves.ce_bri)
    ORDER BY chaves.cliente_base, chaves.fabrica
    """, conn)

@st.cache_data(ttl=60, show_spinner=False)
def cobertura_familias_detalhada(cliente_base="", fabrica="", ce_bri=""):
    where = []
    params = []

    if clean(cliente_base):
        where.append("UPPER(base.cliente_base) = UPPER(?)")
        params.append(clean(cliente_base))

    if clean(fabrica):
        where.append("UPPER(base.fabrica) = UPPER(?)")
        params.append(clean(fabrica))

    if clean(ce_bri):
        where.append("UPPER(base.ce_bri) = UPPER(?)")
        params.append(clean(ce_bri))

    filtro = ""
    if where:
        filtro = "WHERE " + " AND ".join(where)

    sql = f"""
    WITH base AS (
        SELECT
            cliente_base,
            fabrica,
            ce_bri,
            familia
        FROM registros
        WHERE familia IS NOT NULL AND familia != ''

        UNION

        SELECT
            cliente_base,
            fabrica,
            ce_bri,
            familia
        FROM sistema5_itens
        WHERE familia IS NOT NULL AND familia != ''
    ),
    itens_s5 AS (
        SELECT
            cliente_base,
            fabrica,
            ce_bri,
            familia,
            COUNT(*) AS qtd_itens_sistema5,
            GROUP_CONCAT(DISTINCT ip_processo) AS ips_processos
        FROM sistema5_itens
        GROUP BY cliente_base, fabrica, ce_bri, familia
    ),
    regs AS (
        SELECT
            cliente_base,
            fabrica,
            ce_bri,
            familia,
            MAX(registro) AS registro
        FROM registros
        GROUP BY cliente_base, fabrica, ce_bri, familia
    ),
    certs AS (
        SELECT
            ce_bri,
            familia,
            MAX(ip_bri) AS ip_bri_oficial,
            MAX(rev) AS rev
        FROM certificados
        GROUP BY ce_bri, familia
    ),
    manuais AS (
        SELECT
            ce_bri,
            familia,
            MAX(ip_bri) AS ip_bri_manual
        FROM ip_bri_familias
        GROUP BY ce_bri, familia
    )
    SELECT
        base.cliente_base,
        base.fabrica,
        base.ce_bri,
        base.familia,
        COALESCE(itens_s5.qtd_itens_sistema5, 0) AS qtd_itens_sistema5,
        COALESCE(regs.registro, '') AS registro,
        COALESCE(certs.ip_bri_oficial, '') AS ip_bri_oficial,
        COALESCE(manuais.ip_bri_manual, '') AS ip_bri_manual,
        CASE
            WHEN certs.ip_bri_oficial IS NOT NULL AND certs.ip_bri_oficial != '' THEN 'OFICIAL'
            WHEN manuais.ip_bri_manual IS NOT NULL AND manuais.ip_bri_manual != '' THEN 'MANUAL'
            ELSE 'PENDENTE'
        END AS status_ip_bri,
        COALESCE(certs.rev, '') AS rev,
        COALESCE(itens_s5.ips_processos, '') AS ips_processos
    FROM base
    LEFT JOIN itens_s5
    ON UPPER(itens_s5.cliente_base) = UPPER(base.cliente_base)
    AND UPPER(itens_s5.fabrica) = UPPER(base.fabrica)
    AND UPPER(itens_s5.ce_bri) = UPPER(base.ce_bri)
    AND itens_s5.familia = base.familia
    LEFT JOIN regs
    ON UPPER(regs.cliente_base) = UPPER(base.cliente_base)
    AND UPPER(regs.fabrica) = UPPER(base.fabrica)
    AND UPPER(regs.ce_bri) = UPPER(base.ce_bri)
    AND regs.familia = base.familia
    LEFT JOIN certs
    ON UPPER(certs.ce_bri) = UPPER(base.ce_bri)
    AND certs.familia = base.familia
    LEFT JOIN manuais
    ON UPPER(manuais.ce_bri) = UPPER(base.ce_bri)
    AND manuais.familia = base.familia
    {filtro}
    ORDER BY base.cliente_base, base.fabrica, CAST(base.familia AS INTEGER)
    """

    return pd.read_sql_query(sql, conn, params=tuple(params))


def cobertura_itens_por_familia(cliente_base, fabrica, ce_bri, familia):
    return pd.read_sql_query("""
    SELECT
        familia,
        item,
        marca,
        modelo,
        nome,
        codigo,
        tipo_processo,
        ip_processo,
        data_processo,
        arquivo_nome
    FROM sistema5_itens
    WHERE UPPER(cliente_base) = UPPER(?)
    AND UPPER(fabrica) = UPPER(?)
    AND UPPER(ce_bri) = UPPER(?)
    AND familia = ?
    ORDER BY CAST(item AS INTEGER), modelo
    """, conn, params=(
        clean(cliente_base),
        clean(fabrica),
        clean(ce_bri),
        normalizar_familia(familia)
    ))


def diagnosticar_referencia_confirmacao(ref):
    ref = clean(ref)

    if not ref:
        return {
            "status": "vazio",
            "item_confirmacao": None,
            "candidatos_sistema5": pd.DataFrame()
        }

    item = buscar_item_confirmacao(ref)

    candidatos = pd.read_sql_query("""
    SELECT
        cliente_base,
        categoria,
        fabrica,
        ce_bri,
        endereco_fabrica,
        tipo_processo,
        ip_processo,
        data_processo,
        familia,
        item,
        marca,
        modelo,
        nome,
        codigo,
        arquivo_nome,
        data_upload
    FROM sistema5_itens
    WHERE
        UPPER(modelo) LIKE UPPER(?)
        OR UPPER(modelo) LIKE UPPER(?)
        OR UPPER(modelo) LIKE UPPER(?)
    ORDER BY COALESCE(
        data_processo,
        substr(data_upload,7,4) || '-' || substr(data_upload,4,2) || '-' || substr(data_upload,1,2),
        '1900-01-01'
    ) DESC, id DESC
    LIMIT 50
    """, conn, params=(
        f"{ref}%",
        f"%{ref}%",
        f"%{normalizar_hifens_ref(ref)}%"
    ))

    if item:
        status = "encontrado_pela_confirmacao"
    elif not candidatos.empty:
        status = "existe_no_sistema5_mas_filtro_confirmacao_nao_aceitou"
    else:
        status = "nao_encontrado"

    return {
        "status": status,
        "item_confirmacao": item,
        "candidatos_sistema5": candidatos
    }



# ==========================================
# AUDITORIA / CORREÇÃO DE CÓDIGOS DE BARRAS
# ==========================================

@st.cache_data(ttl=20, show_spinner=False)
def listar_codigos_suspeitos_sistema5():
    """
    Lista códigos do Sistema 5 que podem ter perdido zero à esquerda.
    Principal suspeita: códigos com menos de 13 dígitos.
    """
    return pd.read_sql_query("""
    SELECT
        id,
        cliente_base,
        fabrica,
        ce_bri,
        familia,
        item,
        marca,
        modelo,
        nome,
        codigo,
        LENGTH(codigo) AS tamanho_codigo,
        ip_processo,
        arquivo_nome,
        data_upload
    FROM sistema5_itens
    WHERE codigo IS NOT NULL
    AND codigo != ''
    AND (
        LENGTH(codigo) < 13
        OR codigo LIKE '%.0'
    )
    ORDER BY cliente_base, fabrica, CAST(familia AS INTEGER), modelo
    """, conn)


@st.cache_data(ttl=20, show_spinner=False)
def listar_codigos_suspeitos_certificados():
    """
    Lista códigos dos certificados oficiais que podem ter perdido zero à esquerda.
    """
    return pd.read_sql_query("""
    SELECT
        i.id,
        c.ip_bri,
        c.ce_bri,
        c.familia,
        i.ordem,
        i.marca,
        i.modelo,
        i.nome,
        i.codigo,
        LENGTH(i.codigo) AS tamanho_codigo,
        c.arquivo_pdf,
        c.data_cadastro
    FROM itens i
    INNER JOIN certificados c
    ON c.id = i.certificado_id
    WHERE i.codigo IS NOT NULL
    AND i.codigo != ''
    AND (
        LENGTH(i.codigo) < 13
        OR i.codigo LIKE '%.0'
    )
    ORDER BY c.ip_bri, i.ordem
    """, conn)


def atualizar_codigo_sistema5_por_id(item_id, novo_codigo):
    item_id = int(item_id)
    codigo = codigo_barras_para_texto(novo_codigo)

    if not codigo:
        return False, "Código inválido. Informe um código com 8 a 14 dígitos."

    cursor.execute("""
    UPDATE sistema5_itens
    SET codigo = ?
    WHERE id = ?
    """, (codigo, item_id))

    commit_seguro()
    return True, f"Código atualizado no Sistema 5: {codigo}"


def atualizar_codigo_certificado_por_id(item_id, novo_codigo):
    item_id = int(item_id)
    codigo = codigo_barras_para_texto(novo_codigo)

    if not codigo:
        return False, "Código inválido. Informe um código com 8 a 14 dígitos."

    cursor.execute("""
    UPDATE itens
    SET codigo = ?
    WHERE id = ?
    """, (codigo, item_id))

    commit_seguro()
    return True, f"Código atualizado no banco de certificados: {codigo}"


def aplicar_zero_esquerda_sistema5_por_id(item_id, tamanho_final=13):
    item_id = int(item_id)
    tamanho_final = int(tamanho_final)

    atual = cursor.execute("""
    SELECT codigo
    FROM sistema5_itens
    WHERE id = ?
    """, (item_id,)).fetchone()

    if not atual:
        return False, "Item não encontrado."

    codigo_atual = re.sub(r"\D", "", clean(atual[0]))

    if not codigo_atual:
        return False, "Código atual inválido."

    novo_codigo = codigo_atual.zfill(tamanho_final)

    cursor.execute("""
    UPDATE sistema5_itens
    SET codigo = ?
    WHERE id = ?
    """, (novo_codigo, item_id))

    commit_seguro()
    return True, f"Código corrigido: {codigo_atual} → {novo_codigo}"


def aplicar_zero_esquerda_certificado_por_id(item_id, tamanho_final=13):
    item_id = int(item_id)
    tamanho_final = int(tamanho_final)

    atual = cursor.execute("""
    SELECT codigo
    FROM itens
    WHERE id = ?
    """, (item_id,)).fetchone()

    if not atual:
        return False, "Item não encontrado."

    codigo_atual = re.sub(r"\D", "", clean(atual[0]))

    if not codigo_atual:
        return False, "Código atual inválido."

    novo_codigo = codigo_atual.zfill(tamanho_final)

    cursor.execute("""
    UPDATE itens
    SET codigo = ?
    WHERE id = ?
    """, (novo_codigo, item_id))

    commit_seguro()
    return True, f"Código corrigido: {codigo_atual} → {novo_codigo}"

# ==========================================
# TABS
# ==========================================

aviso_backup_diario()

# ==========================================
# NAVEGAÇÃO SIDEBAR
# ==========================================
def _nav_btn(label, pagina, icon=""):
    ativo = st.session_state.get("pagina_ativa") == pagina
    prefix = "▶ " if ativo else "   "
    if st.sidebar.button(f"{prefix}{icon} {label}".strip(), key=f"nav_{pagina}", use_container_width=True):
        st.session_state["pagina_ativa"] = pagina
        st.rerun()

st.sidebar.markdown("---")
st.sidebar.markdown("<div style='color:rgba(255,255,255,0.35);font-size:10px;font-weight:700;letter-spacing:0.1em;text-transform:uppercase;padding:0 4px;margin-bottom:4px'>Principal</div>", unsafe_allow_html=True)
_nav_btn("Início",          "inicio",       "🏠")
_nav_btn("PDF → XML",       "pdf_xml",      "📄")
_nav_btn("XML Rápido",      "xml_rapido",   "⚡")
_nav_btn("Certificados",    "certificados", "🗄️")
_nav_btn("Registros",       "registros",    "📋")

st.sidebar.markdown("<div style='color:rgba(255,255,255,0.35);font-size:10px;font-weight:700;letter-spacing:0.1em;text-transform:uppercase;padding:0 4px;margin:8px 0 4px'>Operações</div>", unsafe_allow_html=True)
_nav_btn("Confirmação",     "confirmacao",  "✅")
_nav_btn("Pesquisa",        "pesquisa",     "🔍")
_nav_btn("Sistema 5",       "sistema5",     "📦")
_nav_btn("Gerar Descrições", "gerar_descricoes", "✍️")

st.sidebar.markdown("<div style='color:rgba(255,255,255,0.35);font-size:10px;font-weight:700;letter-spacing:0.1em;text-transform:uppercase;padding:0 4px;margin:8px 0 4px'>Etiquetas</div>", unsafe_allow_html=True)
_nav_btn("Gerar Etiquetas",    "gerar_etiquetas",  "🎨")
_nav_btn("Gerar por Lote",     "gerar_lote",       "🗂️")
_nav_btn("Conferir Etiquetas",  "etiquetas",        "🏷️")
_nav_btn("Conferir em Lote",    "etiquetas_lote",   "📑")

st.sidebar.markdown("<div style='color:rgba(255,255,255,0.35);font-size:10px;font-weight:700;letter-spacing:0.1em;text-transform:uppercase;padding:0 4px;margin:8px 0 4px'>Análise</div>", unsafe_allow_html=True)
_nav_btn("IP-BRI Pendentes","pendentes",    "⏳")
_nav_btn("Cobertura",       "cobertura",    "📊")
_nav_btn("Correção Códigos","correcao",     "🔧")
_nav_btn("Qualidade Desc.", "qualidade_desc", "🔎")

st.sidebar.markdown("<div style='color:rgba(255,255,255,0.35);font-size:10px;font-weight:700;letter-spacing:0.1em;text-transform:uppercase;padding:0 4px;margin:8px 0 4px'>Ajuda</div>", unsafe_allow_html=True)
_nav_btn("Funcionalidades", "funcionalidades", "📘")
st.sidebar.markdown("---")


try:
    st.sidebar.header("Backup Geral")
    st.sidebar.caption("Backup centralizado: baixar e restaurar tudo pelo mesmo local.")

    if st.sidebar.button("⬇️ GERAR E BAIXAR BACKUP ZIP", key="btn_gerar_backup_sidebar"):
        st.session_state["backup_zip_bytes"] = gerar_backup_geral_zip()
    if st.session_state.get("backup_zip_bytes"):
        st.sidebar.download_button(
            "💾 Baixar backup gerado",
            st.session_state["backup_zip_bytes"],
            "backup_geral_c_xml_br_engine.zip",
            "application/zip",
            key="backup_geral_sidebar"
        )

    st.sidebar.divider()
    st.sidebar.subheader("Restaurar backup")

    backup_geral_upload = st.sidebar.file_uploader(
        "Enviar certificados.db",
        type=["db"],
        key="backup_geral_upload_sidebar"
    )

    if backup_geral_upload:
        st.sidebar.warning("⚠️ Isso irá **substituir completamente** o banco atual.")
        confirmar_sidebar = st.sidebar.checkbox(
            "Confirmo que quero substituir o banco",
            key="confirmar_restore_sidebar"
        )
        if confirmar_sidebar:
            with open(DB_PATH, "wb") as f:
                f.write(backup_geral_upload.read())

            # Reconecta imediatamente ao banco novo — sem depender do rerun
            try:
                conn.close()
            except Exception:
                pass
            conn = _abrir_conexao(DB_PATH)
            cursor = conn.cursor()

            st.session_state["db_version"] = st.session_state.get("db_version", 0) + 1
            st.cache_data.clear()
            st.cache_resource.clear()
            st.sidebar.success("✅ Backup restaurado! Recarregando...")
            st.rerun()

except Exception as e:
    st.sidebar.warning(f"Backup geral indisponível: {e}")

# Navegação por session_state
if "pagina_ativa" not in st.session_state:
    st.session_state["pagina_ativa"] = "inicio"

_pagina = st.session_state["pagina_ativa"]

class _FakePage:
    def __init__(self, nome): self.nome = nome
    def __enter__(self): return self
    def __exit__(self, *a): pass

def _is_active(nome):
    return _pagina == nome

aba0 = _FakePage("inicio")
aba1 = _FakePage("pdf_xml")
aba1b = _FakePage("xml_rapido")
aba2 = _FakePage("certificados")
aba3 = _FakePage("registros")
aba4 = _FakePage("confirmacao")
aba5 = _FakePage("pesquisa")
aba6 = _FakePage("sistema5")
aba7 = _FakePage("pendentes")
aba8 = _FakePage("cobertura")
aba9 = _FakePage("correcao")

# ==========================================
# ABA 0 - INÍCIO / COMO USAR
# ==========================================

if _is_active("inicio"):
    # Busca métricas
    try:
        _m = metricas_banco()
        total_certs_home = _m.get("total_certs", 0)
        total_itens_home = _m.get("total_itens", 0)
        total_regs_home  = _m.get("total_regs", 0)
        total_s5_home    = _m.get("total_s5", 0)
        banco_vazio = total_certs_home == 0
    except Exception:
        total_certs_home = total_itens_home = total_regs_home = total_s5_home = 0
        banco_vazio = True

    status_html = (
        '<div class="status-badge empty">⚠️ Banco ainda vazio — use os cards abaixo para começar</div>'
        if banco_vazio else
        '<div class="status-badge ok">✅ Banco com dados. Pronto para uso</div>'
    )

    import streamlit.components.v1 as components
    components.html(f"""
<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap" rel="stylesheet">
<style>
* {{ box-sizing: border-box; margin: 0; padding: 0; }}
body {{ font-family: 'Inter', sans-serif; background: #F8FAFC; color: #1E293B; padding: 0; }}

/* Header */
.header {{ margin-bottom: 28px; }}
.header h1 {{ font-size: 28px; font-weight: 700; color: #0F172A; letter-spacing: -0.5px; margin-bottom: 4px; display: flex; align-items: center; gap: 10px; }}
.header p {{ font-size: 13px; color: #94A3B8; font-weight: 400; }}
.logo-dot {{ width: 10px; height: 10px; background: #E94560; border-radius: 50%; display: inline-block; }}

/* Métricas */
.metrics {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 14px; margin-bottom: 14px; }}
.metric-card {{ background: #fff; border: 1px solid #E2E8F0; border-radius: 12px; padding: 20px 22px; box-shadow: 0 1px 4px rgba(0,0,0,0.04); transition: box-shadow 0.15s, transform 0.15s; }}
.metric-card:hover {{ box-shadow: 0 6px 18px rgba(0,0,0,0.08); transform: translateY(-2px); }}
.metric-label {{ font-size: 11px; font-weight: 600; color: #94A3B8; text-transform: uppercase; letter-spacing: 0.07em; margin-bottom: 8px; }}
.metric-value {{ font-size: 34px; font-weight: 700; color: #0F172A; letter-spacing: -1px; line-height: 1; }}
.metric-card.red .metric-value {{ color: #E94560; }}

/* Status badge */
.status-badge {{ display: inline-flex; align-items: center; gap: 8px; font-size: 13px; font-weight: 500; padding: 10px 16px; border-radius: 8px; margin-bottom: 28px; }}
.status-badge.ok {{ background: rgba(16,185,129,0.08); color: #059669; border: 1px solid rgba(16,185,129,0.2); }}
.status-badge.empty {{ background: rgba(245,158,11,0.08); color: #D97706; border: 1px solid rgba(245,158,11,0.2); }}

/* Seção */
.section-title {{ font-size: 13px; font-weight: 600; color: #64748B; text-transform: uppercase; letter-spacing: 0.08em; margin-bottom: 14px; display: flex; align-items: center; gap: 8px; }}
.section-title::after {{ content: ''; flex: 1; height: 1px; background: #E2E8F0; }}

/* Fluxo */
.flow {{ display: grid; grid-template-columns: 1fr 32px 1fr 32px 1fr 32px 1fr; gap: 0; align-items: start; margin-bottom: 28px; }}
.flow-card {{ background: #fff; border: 1px solid #E2E8F0; border-radius: 12px; padding: 18px; box-shadow: 0 1px 4px rgba(0,0,0,0.04); }}
.flow-step {{ font-size: 10px; font-weight: 700; color: #E94560; text-transform: uppercase; letter-spacing: 0.1em; margin-bottom: 10px; }}
.flow-icon {{ width: 36px; height: 36px; background: rgba(233,69,96,0.08); border-radius: 8px; display: flex; align-items: center; justify-content: center; font-size: 18px; margin-bottom: 10px; }}
.flow-name {{ font-size: 14px; font-weight: 600; color: #0F172A; margin-bottom: 6px; }}
.flow-desc {{ font-size: 12px; color: #64748B; line-height: 1.5; margin-bottom: 10px; }}
.flow-link {{ font-size: 12px; color: #E94560; font-weight: 500; display: flex; align-items: center; gap: 4px; }}
.flow-arrow {{ display: flex; align-items: center; justify-content: center; height: 100%; padding-top: 50px; color: #CBD5E1; font-size: 20px; }}

/* Grupos de módulos */
.group-title {{ font-size: 12px; font-weight: 700; color: #475569; margin: 4px 0 10px; letter-spacing: 0.02em; }}
.ref-grid {{ margin-bottom: 18px; }}

/* Referência rápida */
.ref-grid {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 12px; }}
.ref-card {{ background: #fff; border: 1px solid #E2E8F0; border-radius: 10px; padding: 16px; }}
.ref-card h4 {{ font-size: 13px; font-weight: 600; color: #0F172A; margin-bottom: 8px; display: flex; align-items: center; gap: 6px; }}
.ref-card ul {{ padding-left: 14px; }}
.ref-card ul li {{ font-size: 12px; color: #64748B; line-height: 1.6; }}
</style>

<body>

<div class="header">
  <h1><span class="logo-dot"></span> C XML BR Engine</h1>
  <p>Gestão de certificados IP-BRI, geração de XML, preenchimento de confirmações, descrições técnicas e etiquetas (gerar e conferir).</p>
</div>

<div class="section-title">Status do banco</div>

<div class="metrics">
  <div class="metric-card">
    <div class="metric-label">Certificados</div>
    <div class="metric-value">{total_certs_home:,}</div>
  </div>
  <div class="metric-card">
    <div class="metric-label">Itens</div>
    <div class="metric-value">{total_itens_home:,}</div>
  </div>
  <div class="metric-card">
    <div class="metric-label">Registros</div>
    <div class="metric-value">{total_regs_home:,}</div>
  </div>
  <div class="metric-card {'red' if total_s5_home > 0 else ''}">
    <div class="metric-label">Itens Sistema 5</div>
    <div class="metric-value">{total_s5_home:,}</div>
  </div>
</div>

{status_html}

</body>
</html>
""", height=300, scrolling=False)

    st.markdown("#### O que cada tela faz")
    st.caption("Clique em **Abrir** para ir direto à tela. O guia completo, com todas as regras, está em **Funcionalidades**.")

    _CARDS_INICIO = [
        ("Certificados e XML", [
            ("pdf_xml", "📄", "PDF → XML",
             "Pega o certificado IP-BRI em PDF e entrega o XML pronto para importar, já guardando o certificado no banco.",
             ["Lê os itens e os dados do certificado (IP-BRI, CE-BRI, REV)", "Gera 3 XMLs: vírgula, ponto e sem caractere",
              "Ao enviar o PDF, grava ou atualiza o banco, com histórico", "Ignora o PDF se a REV for menor ou igual à do banco"]),
            ("xml_rapido", "⚡", "XML Rápido",
             "Gera XML de certificados INNAC, vários PDFs de uma vez, sem mexer no banco.",
             ["Aceita um ou vários PDFs", "Confere itens extraídos × declarados no PDF",
              "Baixa um ZIP por PDF ou um ZIP com todos", "Não grava nada no banco"]),
            ("certificados", "🗄️", "Certificados",
             "Consulta e organiza o banco de certificados.",
             ["Busca item por referência ou código de barras", "Mostra itens repetidos e filtra por marca",
              "Histórico de alterações por IP-BRI", "Exporta CSV e faz backup do banco"]),
        ]),
        ("Cadastros, consulta e confirmação", [
            ("registros", "📋", "Registros",
             "Guarda o número de registro de cada fábrica e família (CE-BRI + Família).",
             ["Importa o Excel de registros: cada aba é uma fábrica", "Substituir tudo ou Mesclar só o que é novo",
              "Edita registro e endereço sem reenviar o Excel", "Sincroniza endereços com o Sistema 5"]),
            ("sistema5", "📦", "Sistema 5",
             "Guarda os processos que ainda não têm certificado oficial.",
             ["Envia Excels ou um ZIP com vários processos", "IP, tipo e data são lidos do nome do arquivo",
              "Tela de revisão antes de salvar", "A Confirmação consulta o Sistema 5 primeiro"]),
            ("pesquisa", "🔍", "Pesquisa",
             "Consulta rápida entre IP-BRI e número de registro.",
             ["IP-BRI → registro, fábrica e endereço", "Registro → IP-BRI e fabricante",
              "Busca por \"começa com\"", "Baixa o resultado em CSV"]),
            ("confirmacao", "✅", "Confirmação",
             "Preenche sozinho o Excel de confirmação, buscando os dados no banco.",
             ["Verde = referência, amarelo = campo a preencher, azul = cabeçalho", "Busca primeiro no Sistema 5, depois nos certificados",
              "Avisa referências não encontradas e códigos divergentes", "Baixa pelo navegador ou salva direto no PC"]),
        ]),
        ("Etiquetas e descrições", [
            ("gerar_descricoes", "✍️", "Gerar Descrições",
             "Cria a descrição técnica do produto no padrão do banco (até 200 caracteres).",
             ["Por foto (IA), template manual, lote sem IA ou planilha", "Sugere cliente, fábrica e família",
              "Aplica a ordem padrão dos campos e abrevia se passar de 200", "Produto não reconhecido fica marcado [REVISAR]"]),
            ("gerar_etiquetas", "🎨", "Gerar Etiquetas",
             "Monta as etiquetas em Word a partir do Excel.",
             ["Selo, código de barras e textos de cada produto", "Registro lido da coluna REGISTRO do Excel",
              "Opção Conta e ordem (aviso da IN SFR 1.861/2018)", "Cadastros na própria tela: clientes, selos, textos e imagens"]),
            ("gerar_lote", "🗂️", "Gerar por Lote",
             "Divide um Excel grande em um Word por lote.",
             ["Usa a coluna LOTE para separar os arquivos", "Coluna SELO escolhe o selo de cada etiqueta",
              "Baixa todos os Words em um ZIP", "O lote impresso na etiqueta é a data (ex.: 202612)"]),
            ("etiquetas", "🏷️", "Conferir Etiquetas",
             "Confere se o Word da etiqueta bate com o Excel antes de enviar ao cliente.",
             ["Marca, idade, chorão, pilha, código de barras, registro, data e peças", "Lê o código de barras e o registro direto da imagem",
              "✅ certo, ⚠️ conferir, ❌ erro, com prova real lado a lado", "Gera um Word corrigido quando possível"]),
            ("etiquetas_lote", "📑", "Conferir em Lote",
             "Confere vários Word de uma vez contra o Excel.",
             ["Mesmas regras da Conferir Etiquetas", "Com a coluna LOTE: cada Word tem as etiquetas do seu lote?",
              "Resumo por arquivo e relatório em Excel", "Reaproveita arquivos já conferidos"]),
        ]),
        ("Análise e correções", [
            ("pendentes", "⏳", "IP-BRI Pendentes",
             "Mostra as famílias do Sistema 5 que ainda não têm IP-BRI e deixa cadastrar.",
             ["Cadastro de IP-BRI por família ou direto", "Bloqueia IP-BRI repetido",
              "Edita e exclui cadastros manuais", "Baixa a lista em CSV"]),
            ("cobertura", "📊", "Cobertura",
             "Visão geral: quantos clientes, fábricas, famílias e pendências existem.",
             ["Resumo por fábrica", "Detalhe por família: OFICIAL, MANUAL ou PENDENTE",
              "Itens de cada família (Sistema 5)", "CSV de cada tabela"]),
            ("correcao", "🔧", "Correção Códigos",
             "Encontra códigos de barras que perderam o zero à esquerda.",
             ["Lista suspeitos: menos de 13 dígitos ou terminando em .0", "Corrige item a item (digitando ou completando com zero)",
              "Grava na hora, sem desfazer", "Roda no Sistema 5 e nos certificados"]),
            ("qualidade_desc", "🔎", "Qualidade Desc.",
             "Confere se as descrições do Sistema 5 estão na ordem padrão.",
             ["Aponta o que está fora de ordem ou faltando", "Resumo por tipo de erro",
              "Baixa relatório em Excel", "Somente leitura: não altera o banco"]),
        ]),
        ("Ajuda", [
            ("funcionalidades", "📘", "Funcionalidades",
             "O guia completo do sistema: o que cada tela faz e as regras que ela aplica.",
             ["Passo a passo de cada tela", "Regras de conferência (pilha, chorão, data, peças...)",
              "Como fazer e restaurar o backup", "Requisitos técnicos (LibreOffice e Tesseract)"]),
        ]),
    ]
    for _titulo_grupo, _cards in _CARDS_INICIO:
        st.markdown(f"**{_titulo_grupo}**")
        for _i0 in range(0, len(_cards), 3):
            _linha = _cards[_i0:_i0 + 3]
            _cols_c = st.columns(3)
            for _col_c, (_pg, _ic, _nome, _resumo, _funcs) in zip(_cols_c, _linha):
                with _col_c:
                    with st.container(border=True):
                        st.markdown(f'<div class="home-card-t">{_ic} {_nome}</div>', unsafe_allow_html=True)
                        st.markdown(f'<div class="home-card-d">{_resumo}</div>', unsafe_allow_html=True)
                        st.markdown('<ul class="home-card-ul">' + "".join(f"<li>{_f}</li>" for _f in _funcs) + "</ul>",
                                    unsafe_allow_html=True)
                        if st.button("Abrir ▸", key=f"home_abrir_{_pg}", use_container_width=True):
                            st.session_state["pagina_ativa"] = _pg
                            st.rerun()

    st.divider()

    st.subheader("💾 Backup")
    st.markdown("""
Os dados ficam no arquivo **`certificados.db`**, na pasta do sistema.

**Como fazer o backup:**
- Menu lateral → **⬇️ GERAR E BAIXAR BACKUP ZIP** → **💾 Baixar backup gerado**. O ZIP traz o banco (`.db`) e planilhas CSV (itens, registros, certificados e histórico).
- Guarde o arquivo em um local seguro, de preferência no fim de cada dia de trabalho.

**Como restaurar:** menu lateral → **Restaurar backup** → envie o arquivo `.db` (extraia do ZIP, pasta `backup_db`) e confirme.
""")
    st.info("ℹ️ Restaurar um backup **substitui o banco inteiro**. Use só quando precisar voltar a um ponto anterior.")


if _is_active("pdf_xml"):
    st.title("📄 PDF → XML")

    uploaded_file = st.file_uploader(
        "Envie o PDF",
        type="pdf",
        key="xml_pdf"
    )

    if uploaded_file:
        with tempfile.TemporaryDirectory() as tmpdir:
            pdf_path = Path(tmpdir) / uploaded_file.name
            pdf_path.write_bytes(uploaded_file.read())

            rows = parse_pdf(pdf_path)

            if not rows:
                st.error("Nenhum item encontrado")
                st.stop()

            dados_certificado = extrair_dados_certificado(pdf_path)

            df = pd.DataFrame(
                rows,
                columns=[
                    "ORDEM",
                    "MARCA",
                    "MODELO",
                    "NOME",
                    "CODIGO"
                ]
            )

            st.success("Itens extraídos")

            st.dataframe(
                df,
                use_container_width=True
            )

            st.info(
                f"""
IP-BRI: {dados_certificado['ip_bri']}

CE-BRI: {dados_certificado['ce_bri']}

FAMÍLIA: {dados_certificado.get('familia')}

REV: {dados_certificado['rev']}
"""
            )

            registro_vinculado = buscar_registro_por_certificado(
                dados_certificado.get("ce_bri"),
                dados_certificado.get("familia")
            )

            if registro_vinculado.empty:
                st.warning("Nenhum registro vinculado encontrado para este CE-BRI + FAMÍLIA.")
            else:
                st.success("Registro vinculado encontrado ✅")
                st.dataframe(normalizar_df_para_exibicao(registro_vinculado), use_container_width=True)

            duplicados = verificar_codigos_duplicados(df)

            if not duplicados.empty:
                st.warning("Foram encontrados códigos duplicados neste PDF.")
                st.dataframe(normalizar_df_para_exibicao(duplicados), use_container_width=True)

            if not dados_certificado["ip_bri"]:
                st.warning("⚠️ IP-BRI não encontrado neste PDF. O XML foi gerado, mas o certificado **não foi salvo no banco**.")

            status, mensagem = salvar_ou_atualizar_certificado(
                dados_certificado,
                rows,
                uploaded_file.name
            )

            if status == "novo":
                st.success(mensagem)
                st.cache_data.clear()
            elif status == "atualizado":
                st.warning(mensagem)
                st.cache_data.clear()
            elif status == "corrigido":
                st.success(mensagem)
                st.cache_data.clear()
            elif status == "ignorado":
                st.info(mensagem)
            else:
                st.error(mensagem)

            xml_comma = gerar_xml(df, ",")
            xml_dot = gerar_xml(df, ".")
            xml_sem_caractere = gerar_xml(df, "")

            zip_path = Path(tmpdir) / "resultado_xml.zip"

            with zipfile.ZipFile(zip_path, "w") as zipf:
                zipf.writestr(
                    "xml_virgula.xml",
                    xml_comma.encode(
                        "ISO-8859-1",
                        errors="replace"
                    )
                )

                zipf.writestr(
                    "xml_ponto.xml",
                    xml_dot.encode(
                        "ISO-8859-1",
                        errors="replace"
                    )
                )

                zipf.writestr(
                    "xml_sem_caractere.xml",
                    xml_sem_caractere.encode(
                        "ISO-8859-1",
                        errors="replace"
                    )
                )

            with open(zip_path, "rb") as f:
                st.download_button(
                    "Baixar XMLs",
                    f,
                    "resultado_xml.zip"
                )

# ==========================================
# ABA XML RÁPIDO — só gera XML, não salva nada
# ==========================================

if _is_active("xml_rapido"):
    st.title("⚡ XML Rápido")
    st.caption("Gera XML a partir de certificados INNAC. Nada é salvo no banco. Aceita um ou vários PDFs de uma vez.")

    _xr_files = st.file_uploader(
        "Envie um ou mais PDFs de certificados INNAC",
        type="pdf",
        accept_multiple_files=True,
        key="xr_pdf"
    )

    if _xr_files:
        with tempfile.TemporaryDirectory() as _xr_tmpdir:
            # Guarda os ZIPs de cada PDF para o botão "Baixar Todos"
            _xr_todos_bytes = {}   # {nome_zip: bytes}
            _xr_resumo = []        # para a tabela de resumo

            for _xr_file in _xr_files:
                _xr_pdf_stem = Path(_xr_file.name).stem   # nome sem extensão
                _xr_nome_zip = f"{_xr_pdf_stem}.zip"

                _xr_path = Path(_xr_tmpdir) / _xr_file.name
                _xr_path.write_bytes(_xr_file.read())

                with st.spinner(f"Processando {_xr_file.name}…"):
                    _xr_header = _extrair_header_innac(_xr_path)
                    _xr_rows   = _parse_pdf_innac(_xr_path)

                # --- Resultado por PDF em expander ---
                _xr_ok = bool(_xr_rows)
                _xr_qtd_decl = _xr_header.get('qtd_produtos') or 0
                _xr_qtd_ext  = len(_xr_rows)
                _xr_exp_label = (
                    f"{'✅' if _xr_ok and _xr_qtd_ext == _xr_qtd_decl else '⚠️'} "
                    f"{_xr_file.name}  —  "
                    f"{_xr_header['ip_bri'] or '?'}  |  "
                    f"{_xr_qtd_ext} item(s)"
                )

                with st.expander(_xr_exp_label, expanded=(len(_xr_files) == 1)):
                    if not _xr_rows:
                        st.error("Nenhum item encontrado. Verifique se é um certificado INNAC válido.")
                        _xr_resumo.append({
                            "Arquivo": _xr_file.name,
                            "IP-BRI": _xr_header['ip_bri'] or "—",
                            "Itens extraídos": 0,
                            "Declarados": _xr_qtd_decl or "—",
                            "Status": "❌ Erro"
                        })
                        continue

                    # Métricas
                    _xr_c1, _xr_c2, _xr_c3, _xr_c4 = st.columns(4)
                    _xr_c1.metric("IP-BRI",       _xr_header['ip_bri']       or "—")
                    _xr_c2.metric("CE-BRI",       _xr_header['ce_bri']       or "—")
                    _xr_c3.metric("Data Emissão", _xr_header['data_emissao'] or "—")
                    _xr_c4.metric("Revisão",      str(_xr_header['rev']) if _xr_header['rev'] is not None else "—")

                    if _xr_qtd_decl and _xr_qtd_ext != _xr_qtd_decl:
                        st.warning(
                            f"O PDF declara **{_xr_qtd_decl} produtos**, mas foram extraídos **{_xr_qtd_ext}**."
                        )

                    _xr_df = pd.DataFrame(
                        _xr_rows,
                        columns=["ORDEM", "MARCA", "MODELO", "NOME", "CODIGO"]
                    )

                    # Duplicatas
                    _xr_dup = _xr_df[_xr_df.duplicated(subset=["CODIGO"], keep=False)]
                    if not _xr_dup.empty:
                        st.warning("Códigos de barras duplicados:")
                        st.dataframe(normalizar_df_para_exibicao(_xr_dup), use_container_width=True)

                    # Aviso descrições longas
                    _xr_longas = _xr_df[_xr_df["NOME"].str.len() > 200]
                    if not _xr_longas.empty:
                        st.info(
                            f"{len(_xr_longas)} descrição(ões) >200 chars — serão abreviadas no XML "
                            "(REV.EXT., DET.BORD., F.IND., F.REST., CST.INV., CST.IND., FIX.COMP. …)."
                        )

                    st.dataframe(
                        _xr_df[["ORDEM", "MARCA", "MODELO", "NOME", "CODIGO"]],
                        use_container_width=True
                    )

                    # Gera os 3 XMLs
                    _xr_xml_v = _gerar_xml_innac(_xr_df, ",")
                    _xr_xml_p = _gerar_xml_innac(_xr_df, ".")
                    _xr_xml_s = _gerar_xml_innac(_xr_df, "")

                    # Cria ZIP com nome do PDF
                    _xr_zip_buf = Path(_xr_tmpdir) / _xr_nome_zip
                    with zipfile.ZipFile(_xr_zip_buf, "w") as _xr_zipf:
                        _xr_zipf.writestr("xml_virgula.xml",       _xr_xml_v.encode("ISO-8859-1", errors="replace"))
                        _xr_zipf.writestr("xml_ponto.xml",         _xr_xml_p.encode("ISO-8859-1", errors="replace"))
                        _xr_zipf.writestr("xml_sem_caractere.xml", _xr_xml_s.encode("ISO-8859-1", errors="replace"))

                    _xr_zip_bytes = _xr_zip_buf.read_bytes()
                    _xr_todos_bytes[_xr_nome_zip] = _xr_zip_bytes

                    # Botão de download individual
                    st.download_button(
                        label=f"⬇️ Baixar {_xr_nome_zip}",
                        data=_xr_zip_bytes,
                        file_name=_xr_nome_zip,
                        mime="application/zip",
                        key=f"dl_{_xr_pdf_stem}"
                    )

                    _xr_resumo.append({
                        "Arquivo": _xr_file.name,
                        "IP-BRI": _xr_header['ip_bri'] or "—",
                        "Itens extraídos": _xr_qtd_ext,
                        "Declarados": _xr_qtd_decl or "—",
                        "Status": "✅ OK" if _xr_qtd_ext == _xr_qtd_decl else "⚠️ Divergência"
                    })

            # --- Tabela de resumo (só aparece com 2+ PDFs) ---
            if len(_xr_files) > 1 and _xr_resumo:
                st.divider()
                st.subheader("Resumo do lote")
                st.dataframe(pd.DataFrame(_xr_resumo), use_container_width=True, hide_index=True)

                # Botão "Baixar Todos" — ZIP contendo todos os ZIPs individuais
                if _xr_todos_bytes:
                    _xr_master_path = Path(_xr_tmpdir) / "todos_xml_innac.zip"
                    with zipfile.ZipFile(_xr_master_path, "w") as _xr_mzf:
                        for _xr_zname, _xr_zbytes in _xr_todos_bytes.items():
                            _xr_mzf.writestr(_xr_zname, _xr_zbytes)
                    st.download_button(
                        label="⬇️ Baixar Todos (ZIP com todos os ZIPs)",
                        data=_xr_master_path.read_bytes(),
                        file_name="todos_xml_innac.zip",
                        mime="application/zip",
                        key="dl_todos_xr"
                    )

# ==========================================
# ABA 2 - BANCO
# ==========================================

if _is_active("certificados"):
    st.title("🗄️ Banco de Certificados")

    # --- Dashboard de métricas ---
    try:
        _m = metricas_banco()
        total_certs       = _m.get("total_certs", 0)
        total_itens_banco = _m.get("total_itens", 0)
        total_marcas      = _m.get("total_marcas", 0)
        ultimo_cert_str   = _m.get("ultimo_cert", "—")

        col_m1, col_m2, col_m3, col_m4 = st.columns(4)
        col_m1.metric("📄 Certificados", total_certs)
        col_m2.metric("📦 Itens", total_itens_banco)
        col_m3.metric("🏷️ Marcas distintas", total_marcas)
        col_m4.metric("🆕 Último cadastro", ultimo_cert_str)
        st.divider()
    except Exception:
        pass

    st.subheader("Backup do Banco")

    backup_upload = st.file_uploader(
        "Importar backup certificados.db",
        type=["db"],
        key="backup_db"
    )

    if backup_upload:
        st.warning("⚠️ Isso irá **substituir completamente** o banco atual. Esta ação não pode ser desfeita.")
        confirmar_backup_aba2 = st.checkbox("Confirmo que quero substituir o banco atual", key="confirmar_backup_aba2")
        if confirmar_backup_aba2:
            with open(DB_PATH, "wb") as f:
                f.write(backup_upload.read())
            try:
                conn.close()
            except Exception:
                pass
            conn = _abrir_conexao(DB_PATH)
            cursor = conn.cursor()
            st.session_state["db_version"] = st.session_state.get("db_version", 0) + 1
            st.cache_data.clear()
            st.cache_resource.clear()
            st.success("✅ Backup importado! Recarregando...")
            st.rerun()

    _db_bytes = _ler_db_bytes()
    if _db_bytes is not None:
        st.download_button(
            "Baixar backup atualizado",
            _db_bytes,
            "certificados.db",
            "application/octet-stream"
        )

    st.divider()

    st.subheader("Exportar banco completo")

    todos = exportar_todos_itens()

    if todos.empty:
        st.info("Nenhum item cadastrado ainda.")
    else:
        st.download_button(
            "Baixar banco completo",
            todos.to_csv(
                index=False,
                sep=";"
            ).encode(
                "ISO-8859-1",
                errors="replace"
            ),
            "banco_completo.csv",
            "text/csv"
        )

    st.divider()

    st.subheader("Enviar certificado para o banco")

    banco_file = st.file_uploader(
        "Envie um certificado PDF",
        type="pdf",
        key="banco_pdf"
    )

    if banco_file:
        with tempfile.TemporaryDirectory() as tmpdir:
            pdf_path = Path(tmpdir) / banco_file.name
            pdf_path.write_bytes(banco_file.read())

            dados_certificado = extrair_dados_certificado(pdf_path)
            rows = parse_pdf(pdf_path)

            col1, col2, col3, col4, col5, col6 = st.columns(6)

            col1.metric("IP-BRI", dados_certificado["ip_bri"] or "Não encontrado")
            col2.metric("CE-BRI", dados_certificado["ce_bri"] or "Não encontrado")
            col3.metric("FAM", dados_certificado.get("familia") or "Não encontrada")
            col4.metric("REV", dados_certificado["rev"])
            col5.metric("Produto", dados_certificado["produto"] or "Não encontrado")
            col6.metric("Emissão", dados_certificado["data_emissao"] or "Não encontrado")

            registro_vinculado = buscar_registro_por_certificado(
                dados_certificado.get("ce_bri"),
                dados_certificado.get("familia")
            )

            if registro_vinculado.empty:
                st.warning("Nenhum registro vinculado encontrado para este CE-BRI + FAMÍLIA.")
            else:
                st.success("Registro vinculado encontrado ✅")
                st.dataframe(normalizar_df_para_exibicao(registro_vinculado), use_container_width=True)

            if rows:
                df_preview = pd.DataFrame(
                    rows,
                    columns=[
                        "ORDEM",
                        "MARCA",
                        "MODELO",
                        "NOME",
                        "CODIGO"
                    ]
                )

                st.dataframe(normalizar_df_para_exibicao(df_preview), use_container_width=True)

                duplicados = verificar_codigos_duplicados(df_preview)

                if not duplicados.empty:
                    st.warning("Foram encontrados códigos duplicados.")
                    st.dataframe(normalizar_df_para_exibicao(duplicados), use_container_width=True)

                if st.button("Salvar / Atualizar banco"):
                    status, mensagem = salvar_ou_atualizar_certificado(
                        dados_certificado,
                        rows,
                        banco_file.name
                    )

                    if status in ["novo", "atualizado", "corrigido"]:
                        st.success(mensagem)
                        st.cache_data.clear()
                    elif status == "ignorado":
                        st.info(mensagem)
                    else:
                        st.error(mensagem)

    st.divider()

    st.subheader("Pesquisar item no banco")

    tipo_busca = st.selectbox(
        "Pesquisar por",
        ["Referência / Modelo", "Código de Barras"],
        key="tipo_busca"
    )

    termo_busca = st.text_input(
        "Digite a referência/modelo ou código",
        key="busca_item"
    )

    if termo_busca:
        campo = "i.modelo" if tipo_busca == "Referência / Modelo" else "i.codigo"

        resultado_item = pd.read_sql_query(f"""
        SELECT
            i.marca AS marca,
            i.modelo AS modelo,
            i.nome AS nome,
            i.codigo AS codigo,
            c.ip_bri AS ip_bri,
            c.ce_bri AS ce_bri,
            r.registro AS registro,
            c.familia AS fam,
            r.fabrica AS fabrica,
            c.rev AS rev,
            c.produto AS produto,
            c.data_emissao AS data_emissao,
            i.ordem AS ordem
        FROM itens i
        INNER JOIN certificados c
        ON c.id = i.certificado_id
        LEFT JOIN registros r
        ON UPPER(r.ce_bri) = UPPER(c.ce_bri)
        AND r.familia = c.familia
        WHERE {campo} LIKE ?
        ORDER BY i.marca, i.modelo, c.ip_bri, i.ordem
        """, conn, params=(f"%{termo_busca}%",))

        if resultado_item.empty:
            st.warning("Nenhum item encontrado.")
        else:
            st.success("Item encontrado ✅")
            st.dataframe(normalizar_df_para_exibicao(resultado_item), use_container_width=True)

            st.download_button(
                "Baixar resultado da pesquisa em CSV",
                resultado_item.to_csv(index=False, sep=";").encode(
                    "ISO-8859-1",
                    errors="replace"
                ),
                "resultado_pesquisa_item.csv",
                "text/csv"
            )

    st.divider()

    st.subheader("Itens Repetidos")

    if st.button("Ver itens repetidos"):
        itens_repetidos = pd.read_sql_query("""
        SELECT
            i.marca AS marca,
            i.modelo AS modelo,
            i.nome AS nome,
            i.codigo AS codigo,
            c.ip_bri AS ip_bri,
            c.ce_bri AS ce_bri,
            r.registro AS registro,
            c.familia AS fam,
            r.fabrica AS fabrica,
            c.rev AS rev,
            c.produto AS produto,
            c.data_emissao AS data_emissao,
            i.ordem AS ordem
        FROM itens i
        INNER JOIN certificados c
        ON c.id = i.certificado_id
        LEFT JOIN registros r
        ON UPPER(r.ce_bri) = UPPER(c.ce_bri)
        AND r.familia = c.familia
        WHERE i.codigo IN (
            SELECT codigo
            FROM itens
            WHERE codigo IS NOT NULL
            AND codigo != ''
            GROUP BY codigo
            HAVING COUNT(*) > 1
        )
        ORDER BY i.codigo, i.marca, i.modelo
        """, conn)

        if itens_repetidos.empty:
            st.success("Nenhum item repetido encontrado ✅")
        else:
            st.warning("Itens repetidos encontrados.")
            st.dataframe(normalizar_df_para_exibicao(itens_repetidos), use_container_width=True)

            st.download_button(
                "Baixar itens repetidos em CSV",
                itens_repetidos.to_csv(index=False, sep=";").encode(
                    "ISO-8859-1",
                    errors="replace"
                ),
                "itens_repetidos.csv",
                "text/csv"
            )

    st.divider()

    st.subheader("Filtro geral por Marca")

    marcas_banco = _listar_marcas_banco()

    if marcas_banco.empty:
        st.info("Nenhuma marca cadastrada.")
    else:
        marca_filtro = st.selectbox(
            "Selecione uma marca",
            marcas_banco["marca"].tolist(),
            key="marca_filtro"
        )

        resultado_marca = _itens_por_marca(marca_filtro)

        st.dataframe(normalizar_df_para_exibicao(resultado_marca), use_container_width=True)

        st.download_button(
            "Baixar CSV da marca",
            resultado_marca.to_csv(index=False, sep=";").encode(
                "ISO-8859-1",
                errors="replace"
            ),
            f"{marca_filtro}.csv",
            "text/csv"
        )

    st.divider()

    st.subheader("Histórico por IP-BRI")

    ip_historico = st.text_input(
        "Digite o IP-BRI",
        key="historico_ip"
    )

    if ip_historico:
        historico = pd.read_sql_query("""
        SELECT
            ip_bri,
            rev_antiga,
            rev_nova,
            modelo,
            codigo,
            tipo_alteracao,
            campo_alterado,
            valor_antigo,
            valor_novo,
            arquivo_pdf,
            data_hora
        FROM historico_alteracoes
        WHERE ip_bri LIKE ?
        ORDER BY id DESC
        """, conn, params=(f"%{ip_historico}%",))

        if historico.empty:
            st.warning("Nenhum histórico encontrado.")
        else:
            grupos = historico.groupby(
                [
                    "rev_antiga",
                    "rev_nova",
                    "arquivo_pdf",
                    "data_hora"
                ],
                dropna=False
            )

            for (rev_antiga, rev_nova, arquivo_pdf, data_hora), grupo in grupos:
                with st.expander(
                    f"REV {rev_antiga} → REV {rev_nova} | {data_hora} | {arquivo_pdf}"
                ):
                    col1, col2, col3 = st.columns(3)

                    col1.metric(
                        "Itens novos",
                        len(grupo[grupo["tipo_alteracao"] == "ITEM_NOVO"])
                    )

                    col2.metric(
                        "Itens removidos",
                        len(grupo[grupo["tipo_alteracao"] == "ITEM_REMOVIDO"])
                    )

                    col3.metric(
                        "Campos alterados",
                        len(grupo[grupo["tipo_alteracao"] == "CAMPO_ALTERADO"])
                    )

                    for _, row in grupo.iterrows():
                        tipo = row["tipo_alteracao"]

                        if tipo == "CERTIFICADO_NOVO":
                            st.info(f"📄 Certificado novo: {row['valor_novo']}")

                        elif tipo == "CERTIFICADO_ATUALIZADO":
                            st.success(f"🔄 Atualizado: {row['valor_antigo']} → {row['valor_novo']}")

                        elif tipo == "REV_IGNORADA":
                            st.warning(f"⚠️ Revisão ignorada: {row['valor_antigo']} | {row['valor_novo']}")

                        elif tipo == "ITEM_REMOVIDO":
                            st.error(
                                f"🗑️ ITEM REMOVIDO\n\n"
                                f"Modelo: {row['modelo']}\n\n"
                                f"Código: {row['codigo']}\n\n"
                                f"Antes: {row['valor_antigo']}"
                            )

                        elif tipo == "ITEM_NOVO":
                            st.success(
                                f"➕ ITEM NOVO\n\n"
                                f"Modelo: {row['modelo']}\n\n"
                                f"Código: {row['codigo']}\n\n"
                                f"Novo: {row['valor_novo']}"
                            )

                        elif tipo == "CAMPO_ALTERADO":
                            st.warning(
                                f"✏️ CAMPO ALTERADO\n\n"
                                f"Modelo: {row['modelo']}\n\n"
                                f"Código: {row['codigo']}\n\n"
                                f"Campo: {row['campo_alterado']}\n\n"
                                f"Antes: {row['valor_antigo']}\n\n"
                                f"Depois: {row['valor_novo']}"
                            )

            st.download_button(
                "Baixar histórico CSV",
                historico.to_csv(index=False, sep=";").encode(
                    "ISO-8859-1",
                    errors="replace"
                ),
                "historico.csv",
                "text/csv"
            )

    st.divider()

    st.subheader("🗑️ Remover Certificado do Banco")
    st.caption("Use com cuidado. Remove permanentemente o certificado e todos os seus itens do banco.")

    ip_deletar = st.text_input(
        "Digite o IP-BRI exato para remover",
        placeholder="Ex: IP-BRI-0533/2023-15",
        key="ip_deletar"
    )

    if ip_deletar:
        cert_para_deletar = cursor.execute(
            "SELECT id, ip_bri, rev, produto FROM certificados WHERE ip_bri = ?",
            (ip_deletar.strip(),)
        ).fetchone()

        if not cert_para_deletar:
            st.warning("Certificado não encontrado no banco.")
        else:
            qtd_itens_cert = cursor.execute(
                "SELECT COUNT(*) FROM itens WHERE certificado_id = ?",
                (cert_para_deletar[0],)
            ).fetchone()[0]

            st.error(
                f"**{cert_para_deletar[1]}** | REV {cert_para_deletar[2]} | "
                f"{cert_para_deletar[3] or '—'} | {qtd_itens_cert} itens vinculados"
            )

            confirmar_delete = st.checkbox(
                f"Confirmo que quero remover permanentemente este certificado e seus {qtd_itens_cert} itens",
                key="confirmar_delete_cert"
            )

            if confirmar_delete:
                if st.button("🗑️ Remover do banco", key="btn_deletar_cert"):
                    try:
                        cursor.execute("DELETE FROM itens WHERE certificado_id = ?", (cert_para_deletar[0],))
                        cursor.execute("DELETE FROM certificados WHERE id = ?", (cert_para_deletar[0],))
                        commit_seguro()
                        st.success(f"Certificado {cert_para_deletar[1]} e seus itens foram removidos com sucesso ✅")
                    except Exception as e:
                        st.error(f"Erro ao remover: {e}")

# ==========================================
# ABA 3 - REGISTROS
# ==========================================

if _is_active("registros"):
    st.title("📋 Registros")

    st.subheader("Enviar Excel de Registros")

    cliente_base = st.text_input(
        "Nome da Base / Cliente",
        value="",
        placeholder="Ex: BOLSA, MOHNISH, EMPRESA XYZ...",
        key="cliente_base_registros"
    )

    if not clean(cliente_base):
        st.warning("⚠️ Informe o nome da base/cliente antes de enviar o Excel.")
    else:
        st.info(f"Os registros serão salvos para a base: **{cliente_base.upper()}**")

    _modo_salvar_registros = st.radio(
        "Como salvar os registros deste Excel?",
        options=["substituir", "mesclar"],
        format_func=lambda v: {
            "substituir": "🗑️ Substituir tudo desta base (apaga tudo e recadastra do zero)",
            "mesclar": "🔄 Mesclar — manter fábricas já cadastradas, só adicionar registros novos",
        }[v],
        index=0,
        key="modo_salvar_registros_excel",
        help=(
            "Substituir: apaga TODOS os registros dessa base e recadastra com o "
            "que vier no Excel (comportamento de sempre). "
            "Mesclar: fábricas que ainda não existem são criadas normalmente; "
            "fábricas que JÁ existem mantêm o endereço que já está no sistema "
            "(ignora o endereço do upload pra elas) e só ganham os registros "
            "(família/CE-BRI) que ainda não estavam cadastrados — nada é apagado."
        )
    )

    with st.expander("ℹ️ Como funciona esta aba"):
        st.markdown("""
- Envie o Excel de registros do cliente
- Cada **aba do Excel** é tratada como uma fábrica separada
- Você pode renomear cada fábrica e informar o endereço antes de salvar
- Os registros vinculam o **CE-BRI** ao número de **registro** e à **fábrica**, permitindo que o Preenchimento de Confirmação preencha esses campos automaticamente
- No modo **Mesclar**, o nome da fábrica (depois de renomear, se você renomear) precisa bater exatamente com o nome já cadastrado pra ser reconhecida como existente — senão vira uma fábrica nova
""")

    registro_excel = st.file_uploader(
        "Envie o Excel de Registros",
        type=["xlsx", "xls"],
        key="excel_registros",
        disabled=not bool(clean(cliente_base))
    )

    if not clean(cliente_base) and registro_excel:
        st.error("Informe o nome da base antes de processar o Excel.")
        registro_excel = None

    if registro_excel:
        try:
            excel = pd.ExcelFile(registro_excel)
            abas = excel.sheet_names

            st.success(f"{len(abas)} abas encontradas ✅")

            st.subheader("Nomear Fábricas")
            st.caption("Se quiser, altere o nome de cada fábrica antes de salvar. Exemplo: F01 - MOHNISH / CE-BRI-XXXX")

            nomes_fabricas = {}
            enderecos_fabricas_por_aba = {}

            _fabricas_ja_cadastradas_cliente = set()
            if clean(cliente_base):
                _fabricas_ja_cadastradas_cliente = {
                    r[0] for r in cursor.execute(
                        "SELECT DISTINCT fabrica FROM registros WHERE UPPER(cliente_base) = UPPER(?)",
                        (cliente_base,)
                    ).fetchall()
                }

            for aba in abas:
                nome_sugerido = str(aba)

                nomes_fabricas[aba] = st.text_input(
                    f"Nome da fábrica para a aba: {aba}",
                    value=nome_sugerido,
                    key=f"nome_fabrica_{cliente_base}_{aba}"
                )

                _nome_atual_fabrica = clean(nomes_fabricas[aba])
                _fabrica_existe_no_modo_mesclar = (
                    _modo_salvar_registros == "mesclar"
                    and _nome_atual_fabrica in _fabricas_ja_cadastradas_cliente
                )

                if _fabrica_existe_no_modo_mesclar:
                    _end_existente_row = cursor.execute(
                        """SELECT endereco_fabrica FROM registros
                           WHERE UPPER(cliente_base) = UPPER(?) AND fabrica = ?
                           AND endereco_fabrica IS NOT NULL AND endereco_fabrica != '' LIMIT 1""",
                        (cliente_base, _nome_atual_fabrica)
                    ).fetchone()
                    _end_existente_txt = _end_existente_row[0] if _end_existente_row else "(sem endereço salvo)"
                    st.success(
                        f"✅ Fábrica **{_nome_atual_fabrica}** já cadastrada — endereço atual "
                        f"será mantido: _{_end_existente_txt}_ (só os registros novos serão adicionados)"
                    )
                    enderecos_fabricas_por_aba[aba] = ""  # ignorado no modo mesclar pra fábrica existente
                else:
                    if _modo_salvar_registros == "mesclar":
                        st.info(f"🆕 Fábrica **{_nome_atual_fabrica}** ainda não cadastrada — será criada.")
                    enderecos_fabricas_por_aba[aba] = st.text_area(
                        f"Endereço da fábrica para a aba: {aba}",
                        value="",
                        key=f"endereco_fabrica_{cliente_base}_{aba}",
                        height=80
                    )

            todas_fabricas = []

            for aba in abas:
                df_filtrado = ler_registros_aba(
                    registro_excel,
                    aba
                )

                if df_filtrado is None or df_filtrado.empty:
                    continue

                nome_final_fabrica = clean(nomes_fabricas.get(aba, aba)) or str(aba)
                endereco_final_fabrica = clean(enderecos_fabricas_por_aba.get(aba, ""))

                # Mantém o CE-BRI extraído da aba original, mas salva a fábrica com o nome escolhido.
                df_filtrado["FABRICA"] = nome_final_fabrica
                df_filtrado["ENDERECO_FABRICA"] = endereco_final_fabrica

                st.subheader(f"Prévia: {cliente_base} → {nome_final_fabrica}")

                st.dataframe(
                    df_filtrado,
                    use_container_width=True
                )

                todas_fabricas.append(df_filtrado)

            if todas_fabricas:
                banco_registros = pd.concat(
                    todas_fabricas,
                    ignore_index=True
                )

                st.divider()

                st.subheader("Banco Geral de Registros que será salvo")

                st.dataframe(
                    banco_registros,
                    use_container_width=True
                )

                _label_botao_salvar = (
                    "Salvar registros desta base"
                    if _modo_salvar_registros == "substituir"
                    else "🔄 Mesclar registros desta base"
                )
                if st.button(_label_botao_salvar, key="salvar_registros_base"):
                    enderecos_para_salvar = {}
                    if "ENDERECO_FABRICA" in banco_registros.columns:
                        for _, linha_endereco in banco_registros.drop_duplicates(subset=["FABRICA"]).iterrows():
                            enderecos_para_salvar[str(linha_endereco.get("FABRICA", ""))] = clean(linha_endereco.get("ENDERECO_FABRICA", ""))

                    if _modo_salvar_registros == "substituir":
                        total_salvo = salvar_registros_no_banco(
                            banco_registros,
                            registro_excel.name,
                            cliente_base,
                            enderecos_para_salvar
                        )
                        st.success(f"{total_salvo} registros salvos no banco para a base {cliente_base} ✅")
                    else:
                        _resumo_mesclagem = salvar_registros_mesclado(
                            banco_registros,
                            registro_excel.name,
                            cliente_base,
                            enderecos_para_salvar
                        )
                        _msg_resumo = (
                            f"✅ {_resumo_mesclagem['novos_registros']} registro(s) novo(s) adicionado(s), "
                            f"{_resumo_mesclagem['mantidos']} já existente(s) mantido(s) sem alteração."
                        )
                        if _resumo_mesclagem["fabricas_novas"]:
                            _msg_resumo += f"\n\n🆕 Fábrica(s) nova(s) criada(s): {', '.join(_resumo_mesclagem['fabricas_novas'])}"
                        if _resumo_mesclagem["fabricas_existentes"]:
                            _msg_resumo += f"\n\n✅ Fábrica(s) já cadastrada(s) (endereço mantido): {', '.join(_resumo_mesclagem['fabricas_existentes'])}"
                        st.success(_msg_resumo)
                    st.cache_data.clear()

                st.download_button(
                    "Baixar registros tratados CSV",
                    banco_registros.to_csv(
                        index=False,
                        sep=";"
                    ).encode(
                        "ISO-8859-1",
                        errors="replace"
                    ),
                    "registros_tratados.csv",
                    "text/csv"
                )

            else:
                st.warning("Nenhum registro válido encontrado no Excel.")

        except Exception as e:
            st.error(f"Erro ao ler Excel: {e}")

    st.divider()

    st.subheader("✏️ Editar registro de um item específico")
    st.caption("Selecione o cliente e a família pra ajustar só o número de registro, sem reenviar o Excel inteiro.")

    _clientes_disponiveis = _clientes_base_disponiveis_registros()

    if not _clientes_disponiveis:
        st.info("Nenhum registro cadastrado ainda.")
    else:
        _cliente_edicao = st.selectbox("Cliente", _clientes_disponiveis, key="editar_registro_cliente")

        _familias_disponiveis = _familias_por_cliente_reg(_cliente_edicao)

        if not _familias_disponiveis:
            st.info("Nenhuma família encontrada para esse cliente.")
        else:
            _familia_edicao = st.selectbox("Família", _familias_disponiveis, key="editar_registro_familia")

            _itens_para_editar = _itens_registros_cliente_familia(_cliente_edicao, _familia_edicao)

            if not _itens_para_editar:
                st.info("Nenhum registro encontrado para essa combinação.")
            else:
                if len(_itens_para_editar) > 1:
                    st.caption(
                        f"⚠️ {len(_itens_para_editar)} registro(s) encontrados para essa família "
                        f"(fábricas/CE-BRI diferentes). Ajuste cada um separadamente."
                    )

                for _item in _itens_para_editar:
                    _id_item, _cli, _fab, _ce, _fam, _reg_atual, _end = _item
                    with st.container(border=True):
                        col_e1, col_e2 = st.columns(2)
                        with col_e1:
                            st.text_input("Cliente", value=_cli or "", disabled=True, key=f"ro_cliente_{_id_item}")
                            st.text_input("Família", value=_fam or "", disabled=True, key=f"ro_familia_{_id_item}")
                            st.text_input("Fábrica / CE-BRI", value=f"{_fab or ''} | {_ce or ''}", disabled=True, key=f"ro_fabrica_{_id_item}")
                        with col_e2:
                            st.text_area("Endereço", value=_end or "", disabled=True, key=f"ro_endereco_{_id_item}", height=100)

                        _novo_registro = st.text_input(
                            "Registro (único campo editável)",
                            value=_reg_atual or "",
                            key=f"editar_registro_valor_{_id_item}"
                        )

                        if st.button("💾 Salvar novo registro", key=f"salvar_registro_{_id_item}"):
                            cursor.execute(
                                "UPDATE registros SET registro = ? WHERE id = ?",
                                (clean(_novo_registro), _id_item)
                            )
                            commit_seguro()
                            st.success(f"Registro atualizado para: {clean(_novo_registro)} ✅")
                            st.cache_data.clear()
                            st.rerun()

    st.divider()

    st.subheader("Backup dos Registros / Banco")

    backup_registro_upload = st.file_uploader(
        "Importar backup certificados.db",
        type=["db"],
        key="backup_db_registros"
    )

    if backup_registro_upload:
        st.warning("⚠️ Isso irá **substituir completamente** o banco atual. Esta ação não pode ser desfeita.")
        confirmar_backup_aba3 = st.checkbox("Confirmo que quero substituir o banco atual", key="confirmar_backup_aba3")
        if confirmar_backup_aba3:
            with open(DB_PATH, "wb") as f:
                f.write(backup_registro_upload.read())
            try:
                conn.close()
            except Exception:
                pass
            conn = _abrir_conexao(DB_PATH)
            cursor = conn.cursor()
            st.session_state["db_version"] = st.session_state.get("db_version", 0) + 1
            st.cache_data.clear()
            st.cache_resource.clear()
            st.success("✅ Backup importado! Recarregando...")
            st.rerun()

    _db_bytes_reg = _ler_db_bytes()
    if _db_bytes_reg is not None:
        st.download_button(
            "Baixar backup atualizado",
            _db_bytes_reg,
            "certificados.db",
            "application/octet-stream",
            key="download_backup_registros"
        )

    registros_salvos = exportar_registros_banco()

    if not registros_salvos.empty:
        st.download_button(
            "Baixar registros salvos CSV",
            registros_salvos.to_csv(index=False, sep=";").encode(
                "ISO-8859-1",
                errors="replace"
            ),
            "registros_salvos.csv",
            "text/csv",
            key="download_registros_salvos"
        )

    st.divider()

    st.subheader("Visualizar Bases")

    bases_existentes = _bases_existentes_registros()

    if bases_existentes.empty:
        st.info("Nenhuma base salva ainda.")
    else:
        base_selecionada = st.selectbox(
            "Selecione a base",
            bases_existentes["cliente_base"].tolist(),
            key="visualizar_base"
        )

        registros_base = _registros_por_base(base_selecionada)

        fabricas = registros_base["fabrica"].unique().tolist()

        for fabrica in fabricas:
            bloco = registros_base[
                registros_base["fabrica"] == fabrica
            ]

            with st.expander(f"{base_selecionada} → {fabrica}", expanded=False):
                st.dataframe(
                    bloco[[
                        "familia",
                        "registro",
                        "ce_bri",
                        "endereco_fabrica"
                    ]],
                    use_container_width=True
                )

                st.download_button(
                    f"Baixar CSV - {fabrica}",
                    bloco.to_csv(index=False, sep=";").encode(
                        "ISO-8859-1",
                        errors="replace"
                    ),
                    f"{base_selecionada}_{str(fabrica).replace('/', '-')}.csv",
                    "text/csv",
                    key=f"download_{base_selecionada}_{fabrica}"
                )


    st.divider()

    st.subheader("Editar endereço e CE-BRI de fábrica já salva")
    st.caption("As alterações são aplicadas em todos os registros da fábrica e também no Sistema 5 automaticamente.")

    bases_para_editar = _bases_e_fabricas_para_editar()

    if bases_para_editar.empty:
        st.info("Nenhuma base disponível para edição.")
    else:
        base_editar = st.selectbox(
            "Base / Cliente",
            bases_para_editar["cliente_base"].tolist(),
            key="editar_endereco_base"
        )

        fabricas_para_editar = _fabricas_por_base_registros(base_editar)

        if fabricas_para_editar.empty:
            st.info("Nenhuma fábrica encontrada nessa base.")
        else:
            opcoes_fabricas = fabricas_para_editar["fabrica"].tolist()

            fabrica_editar = st.selectbox(
                "Fábrica",
                opcoes_fabricas,
                key="editar_endereco_fabrica"
            )

            linha_fabrica = fabricas_para_editar[
                fabricas_para_editar["fabrica"] == fabrica_editar
            ].iloc[0]

            endereco_atual = linha_fabrica.get("endereco_fabrica", "") or ""
            ce_bri_atual   = linha_fabrica.get("ce_bri", "") or ""

            if pd.isna(endereco_atual): endereco_atual = ""
            if pd.isna(ce_bri_atual):   ce_bri_atual   = ""

            col_ed1, col_ed2 = st.columns(2)

            with col_ed1:
                st.text_input(
                    "CE-BRI da fábrica",
                    value=str(ce_bri_atual),
                    disabled=True,
                    help="O CE-BRI vem da aba do Excel de registros e não pode ser alterado.",
                    key="exibir_ce_bri_readonly"
                )

            with col_ed2:
                st.caption("Será atualizado em Registros e Sistema 5")

            novo_endereco = st.text_area(
                "Endereço da fábrica",
                value="" if not endereco_atual or pd.isna(endereco_atual) else str(endereco_atual),
                height=120,
                key="editar_endereco_texto"
            )

            if st.button("💾 Salvar endereço", key="salvar_endereco_fabrica_existente"):
                alteracoes = 0

                # 1. Atualiza APENAS o endereço nos Registros — CE-BRI não é alterado
                cursor.execute("""
                UPDATE registros
                SET endereco_fabrica = ?
                WHERE UPPER(cliente_base) = UPPER(?)
                AND fabrica = ?
                """, (
                    clean(novo_endereco),
                    clean(base_editar).upper(),
                    fabrica_editar
                ))
                alteracoes += cursor.rowcount
                commit_seguro()

                # 2. Atualiza APENAS o endereço no sistema5_fabricas
                cursor.execute("""
                UPDATE sistema5_fabricas
                SET endereco_fabrica = ?
                WHERE id IN (
                    SELECT f.id
                    FROM sistema5_fabricas f
                    INNER JOIN sistema5_clientes c ON c.id = f.cliente_id
                    WHERE UPPER(c.cliente_base) = UPPER(?)
                    AND UPPER(f.fabrica) = UPPER(?)
                )
                """, (
                    clean(novo_endereco),
                    clean(base_editar).upper(),
                    fabrica_editar
                ))
                s5_fabricas_alt = cursor.rowcount
                commit_seguro()

                # 3. Atualiza APENAS o endereço no sistema5_itens
                cursor.execute("""
                UPDATE sistema5_itens
                SET endereco_fabrica = ?
                WHERE UPPER(fabrica) = UPPER(?)
                AND UPPER(cliente_base) = UPPER(?)
                """, (
                    clean(novo_endereco),
                    fabrica_editar,
                    clean(base_editar).upper()
                ))
                s5_itens_alt = cursor.rowcount
                commit_seguro()

                st.cache_data.clear()

                st.success(
                    f"✅ Endereço atualizado para **{fabrica_editar}**:\n\n"
                    f"- Registros: {alteracoes}\n"
                    f"- Sistema 5 Fábricas: {s5_fabricas_alt}\n"
                    f"- Itens salvos: {s5_itens_alt}"
                )

    st.divider()

    st.subheader("🔄 Sincronizar endereços do Sistema 5 com Registros")
    st.caption("Varre todos os processos do Sistema 5 e atualiza o endereço com base nos Registros. Também restaura CE-BRIs que possam ter sido alterados indevidamente.")

    if st.button("🔄 Sincronizar todos os endereços agora", key="sincronizar_enderecos_s5", type="primary"):
        try:
            # Busca todos os registros com endereço preenchido
            registros_ref = pd.read_sql_query("""
            SELECT
                UPPER(cliente_base) AS cliente_base,
                UPPER(fabrica) AS fabrica,
                MAX(ce_bri) AS ce_bri,
                MAX(endereco_fabrica) AS endereco_fabrica
            FROM registros
            WHERE endereco_fabrica IS NOT NULL
            AND endereco_fabrica != ''
            GROUP BY UPPER(cliente_base), UPPER(fabrica)
            """, conn)

            if registros_ref.empty:
                st.warning("Nenhum registro com endereço encontrado para sincronizar.")
            else:
                total_arquivos = 0
                total_itens = 0
                total_fabricas = 0

                barra = st.progress(0, text="Sincronizando...")
                total = len(registros_ref)

                for i, row in registros_ref.iterrows():
                    cliente = clean(row["cliente_base"]).upper()
                    fabrica = clean(row["fabrica"]).upper()
                    ce_bri  = clean(row["ce_bri"]).upper() if row["ce_bri"] else ""
                    endereco = clean(row["endereco_fabrica"]) if row["endereco_fabrica"] else ""

                    if not endereco:
                        continue

                    # Restaura CE-BRI original e atualiza endereço no sistema5_fabricas
                    cursor.execute("""
                    UPDATE sistema5_fabricas
                    SET endereco_fabrica = ?, ce_bri = ?
                    WHERE UPPER(fabrica) = ?
                    AND id IN (
                        SELECT f.id FROM sistema5_fabricas f
                        INNER JOIN sistema5_clientes c ON c.id = f.cliente_id
                        WHERE UPPER(c.cliente_base) = ?
                    )
                    """, (endereco, ce_bri, fabrica, cliente))
                    total_fabricas += cursor.rowcount

                    # Restaura CE-BRI original e atualiza endereço no sistema5_itens
                    cursor.execute("""
                    UPDATE sistema5_itens
                    SET endereco_fabrica = ?, ce_bri = ?
                    WHERE UPPER(fabrica) = ?
                    AND UPPER(cliente_base) = ?
                    """, (endereco, ce_bri, fabrica, cliente))
                    total_itens += cursor.rowcount

                    barra.progress(int((i + 1) / total * 100), text=f"Sincronizando {fabrica}...")

                commit_seguro()
                st.cache_data.clear()
                barra.empty()

                st.success(
                    f"✅ Sincronização concluída!\n\n"
                    f"- Fábricas Sistema 5: {total_fabricas} atualizadas\n"
                    f"- Itens sincronizados: {total_itens}"
                )

        except Exception as e:
            st.error(f"Erro na sincronização: {e}")

    st.divider()

    st.subheader("🔧 Corrigir CE-BRIs inconsistentes")
    st.caption("Varre todos os registros e corrige CE-BRIs que não batem com o CE-BRI principal da fábrica (extraído do nome da aba do Excel).")

    if st.button("🔧 Corrigir todos os CE-BRIs agora", key="corrigir_cebri_registros", type="primary"):
        try:
            import re as _re

            # Busca todas as fábricas com CE-BRI no nome
            fabricas = pd.read_sql_query("""
            SELECT DISTINCT cliente_base, fabrica
            FROM registros
            WHERE fabrica LIKE '% - CE-BRI-%'
            """, conn)

            total_registros = 0
            total_s5_fabricas = 0
            total_s5_itens = 0
            correcoes = []

            for _, row in fabricas.iterrows():
                cliente = row["cliente_base"]
                fabrica = row["fabrica"]

                # Extrai CE-BRI correto do nome da fábrica
                m = _re.search(r'CE-BRI-[\w-]+', fabrica)
                if not m:
                    continue
                ce_bri_correto = m.group(0).upper().strip()

                # Corrige na tabela registros (onde CE-BRI diferente do correto)
                cursor.execute("""
                UPDATE registros SET ce_bri = ?
                WHERE UPPER(cliente_base) = UPPER(?)
                AND UPPER(fabrica) = UPPER(?)
                AND (UPPER(ce_bri) != ? OR ce_bri IS NULL OR ce_bri = '')
                """, (ce_bri_correto, cliente, fabrica, ce_bri_correto))
                n = cursor.rowcount
                total_registros += n

                # Corrige no sistema5_fabricas
                cursor.execute("""
                UPDATE sistema5_fabricas SET ce_bri = ?
                WHERE UPPER(fabrica) = UPPER(?)
                AND id IN (
                    SELECT f.id FROM sistema5_fabricas f
                    INNER JOIN sistema5_clientes c ON c.id = f.cliente_id
                    WHERE UPPER(c.cliente_base) = UPPER(?)
                )
                AND (UPPER(COALESCE(ce_bri,'')) != ? OR ce_bri IS NULL)
                """, (ce_bri_correto, fabrica, cliente, ce_bri_correto))
                n2 = cursor.rowcount
                total_s5_fabricas += n2

                # Corrige no sistema5_itens
                cursor.execute("""
                UPDATE sistema5_itens SET ce_bri = ?
                WHERE UPPER(fabrica) = UPPER(?)
                AND UPPER(cliente_base) = UPPER(?)
                AND (UPPER(COALESCE(ce_bri,'')) != ? OR ce_bri IS NULL)
                """, (ce_bri_correto, fabrica, cliente, ce_bri_correto))
                n3 = cursor.rowcount
                total_s5_itens += n3

                if n > 0 or n2 > 0 or n3 > 0:
                    correcoes.append(f"{cliente} / {fabrica}: {n}R + {n2}F + {n3}I")

            commit_seguro()
            st.cache_data.clear()

            total = total_registros + total_s5_fabricas + total_s5_itens
            if total > 0:
                st.success(
                    f"✅ CE-BRIs corrigidos! Total: {total} registros\n\n"
                    f"- Tabela Registros: {total_registros}\n"
                    f"- Sistema 5 Fábricas: {total_s5_fabricas}\n"
                    f"- Sistema 5 Itens: {total_s5_itens}"
                )
            else:
                st.info(f"✅ Verificadas {len(fabricas)} fábricas — nenhum CE-BRI inconsistente encontrado.")

        except Exception as e:
            st.error(f"Erro ao corrigir CE-BRIs: {e}")

    st.divider()

    st.subheader("🗑️ Excluir registros de um cliente")
    st.caption("Remove permanentemente todos os registros de uma base/cliente do banco. Não afeta certificados nem Sistema 5.")

    bases_para_excluir = _bases_para_excluir_registros()

    if bases_para_excluir.empty:
        st.info("Nenhuma base cadastrada para excluir.")
    else:
        base_excluir = st.selectbox(
            "Selecione o cliente para excluir",
            bases_para_excluir["cliente_base"].tolist(),
            key="excluir_registro_base"
        )

        linha_excluir = bases_para_excluir[bases_para_excluir["cliente_base"] == base_excluir].iloc[0]

        st.error(
            f"**{base_excluir}** — "
            f"{int(linha_excluir['total_registros'])} registro(s) em "
            f"{int(linha_excluir['total_fabricas'])} fábrica(s)"
        )

        confirmar_excluir_base = st.checkbox(
            f"Confirmo que quero excluir permanentemente todos os registros de {base_excluir}",
            key="confirmar_excluir_base"
        )

        if confirmar_excluir_base:
            if st.button("🗑️ Excluir registros deste cliente", key="btn_excluir_base"):
                try:
                    cursor.execute(
                        "DELETE FROM registros WHERE UPPER(cliente_base) = UPPER(?)",
                        (base_excluir,)
                    )
                    commit_seguro()
                    st.success(f"Todos os registros de **{base_excluir}** foram excluídos ✅")
                    st.rerun()
                except Exception as e:
                    st.error(f"Erro ao excluir: {e}")

if _is_active("confirmacao"):
    st.title("✅ Preenchimento de Confirmação")

    with st.expander("🔎 Testar referência antes de preencher"):
        ref_teste_confirmacao = st.text_input(
            "Digite a referência para testar",
            placeholder="Ex: BAL-17-FAN-PR",
            key="teste_ref_confirmacao"
        )

        if st.button("Testar referência", key="btn_teste_ref_confirmacao"):
            diag_ref = diagnosticar_referencia_confirmacao(ref_teste_confirmacao)

            st.write(f"Status: **{diag_ref.get('status')}**")

            if diag_ref.get("item_confirmacao"):
                st.success("A confirmação encontrou este item ✅")
                st.json(diag_ref.get("item_confirmacao"))
            else:
                st.warning("A confirmação não encontrou este item.")

            candidatos_diag = diag_ref.get("candidatos_sistema5")

            if candidatos_diag is not None and not candidatos_diag.empty:
                st.info("Candidatos encontrados no Sistema 5:")
                st.dataframe(normalizar_df_para_exibicao(candidatos_diag), use_container_width=True)

                # Aviso de divergência de código de barras
                if diag_ref.get("item_confirmacao"):
                    _cod_conf_diag = str(
                        diag_ref["item_confirmacao"].get("CODIGO", "") or ""
                    ).strip().replace(" ", "")
                    _cods_s5_diag = (
                        candidatos_diag["codigo"]
                        .dropna()
                        .astype(str)
                        .str.strip()
                        .str.replace(" ", "", regex=False)
                        .unique()
                        .tolist()
                    )
                    _cods_s5_diag = [c for c in _cods_s5_diag if c and c.lower() != "nan"]
                    if _cod_conf_diag and _cods_s5_diag and _cod_conf_diag not in _cods_s5_diag:
                        st.warning(
                            f"⚠️ **Código de barras divergente do Sistema 5**\n\n"
                            f"- Código usado na confirmação: `{_cod_conf_diag}`\n"
                            f"- Código(s) no Sistema 5: `{'`, `'.join(_cods_s5_diag[:5])}`\n\n"
                            "Verifique qual está impresso no produto físico — pode indicar que o "
                            "arquivo de inclusão foi atualizado com código novo após a certificação."
                        )
            else:
                st.error("Nenhum candidato encontrado no Sistema 5 pela busca bruta.")

    with st.expander("ℹ️ Como funciona esta aba"):
        st.markdown("""
- Envie o Excel de confirmação com células coloridas:
  - 🟢 **Verde** → referência do produto (MODELO). O sistema busca este valor no banco
  - 🟡 **Amarelo** → campo a ser preenchido (MARCA, NOME, CODIGO, REGISTRO, ENDERECO...)
  - 🔵 **Azul** → cabeçalho da coluna (define o que preencher nas amarelas abaixo)
- Não é necessário ter uma coluna chamada "REF" — qualquer célula verde é considerada referência
- A busca é feita primeiro no **Sistema 5**, depois nos **Certificados**
- **Pré-requisito:** o banco precisa ter certificados e registros cadastrados para o preenchimento funcionar
""")

    # Aviso de banco vazio — aba 4 não funciona sem dados
    try:
        _m = metricas_banco()
        _total_cert_aba4 = _m.get("total_certs", 0)
        _total_s5_aba4   = _m.get("total_s5", 0)
        _total_reg_aba4  = _m.get("total_regs", 0)

        if _total_cert_aba4 == 0 and _total_s5_aba4 == 0:
            st.error(
                "⛔ O banco não tem nenhum certificado cadastrado. "
                "O preenchimento não vai encontrar nenhuma referência.\n\n"
                "**O que fazer:** vá à aba **PDF → XML** e envie os certificados primeiro."
            )
        elif _total_reg_aba4 == 0:
            st.warning(
                "⚠️ O banco tem certificados, mas **nenhum registro de fábrica** cadastrado. "
                "Os campos REGISTRO e ENDERECO não serão preenchidos.\n\n"
                "**O que fazer:** vá à aba **Registros** e importe o Excel de registros do cliente."
            )
        else:
            st.success(
                f"Banco pronto: {_total_cert_aba4} certificado(s) + {_total_s5_aba4} item(ns) do Sistema 5 + {_total_reg_aba4} registro(s) de fábrica ✅"
            )
    except Exception:
        pass

    # Toggle de filtro rigoroso
    filtro_rigoroso = st.toggle(
        "🔍 Filtro rigoroso de referência",
        value=False,
        key="filtro_referencia_rigoroso",
        help="Quando ativado, referência '0122' não preenche '0122-18'. Use quando houver modelos com sufixo numérico no mesmo certificado."
    )
    if filtro_rigoroso:
        st.info("⚠️ Filtro rigoroso ativado — referências serão buscadas de forma exata. Modelos com sufixo numérico (ex: 0122-18) não serão aceitos para a referência 0122.")

    with st.expander("🔎 Diagnosticar uma referência específica (investigar por que trouxe o processo errado)"):
        _ref_diag = st.text_input("Referência pra diagnosticar (ex: SK-1892)", key="ref_diagnostico_conf")
        if st.button("Rodar diagnóstico", key="btn_diag_conf") and clean(_ref_diag):
            buscar_item_sistema5_confirmacao.clear()  # força reexecução (ignora cache)
            _resultado_diag = buscar_item_confirmacao(clean(_ref_diag), _debug_ref=clean(_ref_diag))
            if _resultado_diag:
                st.markdown("**Resumo do item que seria usado:**")
                st.json({k: v for k, v in _resultado_diag.items() if v is not None})

    with st.expander("🛠️ Corrigir datas de processos já cadastrados (rodar uma vez)"):
        st.caption(
            "Se algum processo foi salvo com a data digitada manualmente em formato "
            "brasileiro (ex: 09/04/2026) antes da correção automática existir, isso "
            "quebra a ordenação de 'processo mais recente'. Essa ferramenta varre TODOS "
            "os processos já cadastrados no Sistema 5 e corrige o formato — sem apagar "
            "nem alterar nenhum outro dado."
        )
        if st.button("🔍 Verificar e corrigir datas", key="btn_corrigir_datas_s5"):
            with st.spinner("Verificando todos os processos cadastrados..."):
                _relatorio = corrigir_datas_processo_existentes()
            st.success(f"✅ {_relatorio['corrigidos']} data(s) corrigida(s).")
            st.caption(f"{_relatorio['ja_estavam_ok']} já estavam no formato certo (não precisaram de ajuste).")
            if _relatorio["nao_reconhecidos"]:
                st.warning(
                    f"⚠️ {len(_relatorio['nao_reconhecidos'])} data(s) não reconhecida(s) "
                    f"(formato estranho, não é nem ISO nem brasileiro comum) — precisam ser "
                    f"corrigidas manualmente:"
                )
                st.dataframe(pd.DataFrame(_relatorio["nao_reconhecidos"]), use_container_width=True)
            buscar_item_sistema5_confirmacao.clear()  # limpa cache pra refletir a correção já

    arquivo_confirmacao = st.file_uploader(
        "Envie o Excel de confirmação",
        type=["xlsx", "xlsm"],
        key="excel_confirmacao"
    )

    if arquivo_confirmacao:
        try:
            # ============================================================
            # ETAPA 1: Detectar referências com múltiplos candidatos
            # ============================================================
            from openpyxl import load_workbook as _lwb

            try:
                arquivo_confirmacao.seek(0)
                _wb_scan = _lwb(arquivo_confirmacao, data_only=True)
            except Exception:
                arquivo_confirmacao.seek(0)
                _wb_scan = _lwb(_limpar_excel_imagens(arquivo_confirmacao), data_only=True)

            # Coleta todas as referências verdes do arquivo
            _refs_unicas = set()
            for _ws in _wb_scan.worksheets:
                for _row in _ws.iter_rows():
                    for _cell in _row:
                        if eh_verde(_cell) and clean(_cell.value):
                            _val = ler_valor_celula_preservando_zeros(_cell)
                            if _val:
                                _refs_unicas.add(_val)

            # Verifica quais têm múltiplos candidatos COM MARCAS DIFERENTES
            _conflitos = {}
            for _ref in _refs_unicas:
                _candidatos = buscar_candidatos_confirmacao(_ref)
                if len(_candidatos) > 1:
                    _marcas_distintas = {
                        str(c.get("MARCA", "")).strip().upper()
                        for c in _candidatos
                        if str(c.get("MARCA", "")).strip()
                    }
                    if len(_marcas_distintas) > 1:
                        _conflitos[_ref] = _candidatos

            # ============================================================
            # ETAPA 2: Se há conflitos, mostrar tela de revisão
            # ============================================================
            if _conflitos:
                _escolhas_key = f"escolhas_confirmacao_{arquivo_confirmacao.name}"

                if _escolhas_key not in st.session_state:
                    st.session_state[_escolhas_key] = {}

                st.warning(f"⚠️ {len(_conflitos)} referência(s) encontrada(s) em múltiplas marcas. Escolha a marca correta antes de gerar o arquivo.")

                _todas_resolvidas = True
                for _ref, _cands in _conflitos.items():
                    st.markdown(f"**Referência: `{_ref}`** — {len(_cands)} marca(s) diferentes encontradas")
                    _opcoes = [
                        f"{c.get('MARCA','?')}  |  {c.get('MODELO','?')}  |  {c.get('IP_BRI') or c.get('IP_PROCESSO') or '—'}"
                        for c in _cands
                    ]
                    _escolha = st.radio(
                        f"Qual a marca correta para `{_ref}`?",
                        _opcoes,
                        key=f"radio_conf_{_ref}",
                        index=0
                    )
                    _idx_escolha = _opcoes.index(_escolha)
                    st.session_state[_escolhas_key][_ref] = _cands[_idx_escolha]
                    st.divider()

                if not st.button("✅ Confirmar escolhas e gerar arquivo", type="primary", key="confirmar_escolhas_conf"):
                    st.stop()

                _escolhas_pre = st.session_state.get(_escolhas_key, {})
            else:
                _escolhas_pre = {}

            # ============================================================
            # ETAPA 3: Gerar arquivo com escolhas confirmadas
            # ============================================================
            arquivo_confirmacao.seek(0)
            saida_excel, total_preenchidos, nao_encontrados = preencher_excel_confirmacao(
                arquivo_confirmacao,
                escolhas_pre=_escolhas_pre
            )

            st.success(f"Preenchimento concluído ✅ {total_preenchidos} células preenchidas.")

            # Alerta: BLOCOS DE MONTAR sem quantidade de peças
            _alertas_bl = st.session_state.get("alertas_blocos_confirmacao", [])
            if _alertas_bl:
                st.warning(
                    f"⚠️ **{len(_alertas_bl)} item(ns) com BLOCOS DE MONTAR sem quantidade de peças (C/ X PÇS)** — "
                    f"preencha manualmente a quantidade antes de usar a etiqueta:"
                )
                for _ab in _alertas_bl:
                    st.error(f"🔴 Ref: **{_ab['ref']}** — `{_ab['nome']}`")

            # Verifica divergências de código de barras entre o que foi preenchido e o Sistema 5
            _divs_cod = []
            for _ref_dv in sorted(_refs_unicas):
                _item_dv = buscar_item_confirmacao(_ref_dv)
                if not _item_dv:
                    continue
                _cod_usado = str(_item_dv.get("CODIGO", "") or "").strip().replace(" ", "")
                if not _cod_usado or _cod_usado.lower() == "nan":
                    continue
                try:
                    _cands_dv = (
                        pd.read_sql_query(
                            "SELECT DISTINCT codigo FROM sistema5_itens "
                            "WHERE (UPPER(modelo) LIKE UPPER(?) OR UPPER(modelo) LIKE UPPER(?)) "
                            "AND codigo IS NOT NULL AND TRIM(codigo) != '' LIMIT 10",
                            conn, params=(f"{_ref_dv}%", f"%{_ref_dv}%")
                        )["codigo"]
                        .dropna().astype(str).str.strip().str.replace(" ", "", regex=False)
                        .tolist()
                    )
                    _cands_dv = [c for c in _cands_dv if c and c.lower() != "nan"]
                except Exception:
                    _cands_dv = []
                if _cands_dv and _cod_usado not in _cands_dv:
                    _divs_cod.append({
                        "Referência": _ref_dv,
                        "Código preenchido": _cod_usado,
                        "Código no Sistema 5": ", ".join(_cands_dv[:3]),
                    })

            if _divs_cod:
                st.warning(
                    f"⚠️ **{len(_divs_cod)} referência(s) com código de barras divergente do Sistema 5** — "
                    "o código preenchido veio de outra fonte (arquivo de inclusão anterior ou certificado). "
                    "Confira no produto físico qual está correto."
                )
                st.dataframe(
                    pd.DataFrame(_divs_cod),
                    use_container_width=True, hide_index=True
                )

            if nao_encontrados:
                st.warning("Algumas referências verdes não foram encontradas no banco.")
                st.dataframe(
                    pd.DataFrame({"referencia_nao_encontrada": sorted(set(nao_encontrados))}),
                    use_container_width=True
                )

            # Nome sugerido baseado no arquivo original
            nome_original = arquivo_confirmacao.name.rsplit(".", 1)[0]
            nome_sugerido = f"{nome_original}_preenchida.xlsx"

            col_dl1, col_dl2 = st.columns(2)

            with col_dl1:
                # Download padrão pelo navegador
                st.download_button(
                    "⬇️ Baixar pelo navegador",
                    saida_excel,
                    nome_sugerido,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="download_confirmacao_browser"
                )

            with col_dl2:
                # Salvar direto no PC via janela nativa do Windows
                if st.button("💾 Salvar direto no PC", key="salvar_confirmacao_pc", type="primary"):
                    try:
                        import tkinter as tk
                        from tkinter import filedialog

                        root = tk.Tk()
                        root.withdraw()
                        root.wm_attributes("-topmost", True)

                        caminho = filedialog.asksaveasfilename(
                            parent=root,
                            title="Salvar confirmação preenchida",
                            defaultextension=".xlsx",
                            initialfile=nome_sugerido,
                            filetypes=[("Excel", "*.xlsx"), ("Todos os arquivos", "*.*")]
                        )
                        root.destroy()

                        if caminho:
                            with open(caminho, "wb") as f:
                                f.write(saida_excel)
                            st.success(f"✅ Arquivo salvo em:\n{caminho}")
                        else:
                            st.info("Salvamento cancelado.")

                    except Exception as e_save:
                        st.error(f"Erro ao salvar: {e_save}")

        except Exception as e:
            st.error(f"Erro ao preencher Excel: {e}")


# ==========================================
# ABA 5 - PESQUISA AVANÇADA
# ==========================================

if _is_active("pesquisa"):
    st.title("🔍 Pesquisa Avançada")

    with st.expander("ℹ️ Como funciona esta aba"):
        st.markdown("""
- Pesquise em **duas direções**:
  - Dado um **IP-BRI** → descubra o registro, fábrica e endereço vinculados
  - Dado um **REGISTRO** → descubra o IP-BRI e o fabricante
- Útil para conferir rapidamente se um certificado está vinculado a um cliente antes do preenchimento
""")

    tipo_pesquisa_avancada = st.radio(
        "O que você quer pesquisar?",
        [
            "Quero saber o REGISTRO de um IP-BRI",
            "Quero saber o IP-BRI de um REGISTRO"
        ],
        key="tipo_pesquisa_avancada"
    )

    if tipo_pesquisa_avancada == "Quero saber o REGISTRO de um IP-BRI":
        ip_pesquisa = st.text_input(
            "Digite o IP-BRI",
            placeholder="Ex: IP-BRI-0533/2023-15 ou 0533/2023-15",
            key="pesquisa_avancada_ip"
        )

        if ip_pesquisa:
            resultado_ip = pesquisar_por_ip_bri(ip_pesquisa)

            if resultado_ip.empty:
                st.warning("Nenhum registro encontrado para este IP-BRI.")
            else:
                st.success(f"{len(resultado_ip)} resultado(s) encontrado(s) ✅")
                st.dataframe(normalizar_df_para_exibicao(resultado_ip), use_container_width=True)

                st.download_button(
                    "Baixar resultado em CSV",
                    resultado_ip.to_csv(index=False, sep=";").encode(
                        "ISO-8859-1",
                        errors="replace"
                    ),
                    "pesquisa_por_ip_bri.csv",
                    "text/csv",
                    key="download_pesquisa_ip_bri"
                )

    else:
        registro_pesquisa = st.text_input(
            "Digite o REGISTRO",
            placeholder="Ex: 003889/2023",
            key="pesquisa_avancada_registro"
        )

        if registro_pesquisa:
            resultado_registro = pesquisar_por_registro(registro_pesquisa)

            if resultado_registro.empty:
                st.warning("Nenhum IP-BRI encontrado para este registro.")
            else:
                st.success(f"{len(resultado_registro)} resultado(s) encontrado(s) ✅")
                st.dataframe(normalizar_df_para_exibicao(resultado_registro), use_container_width=True)

                st.download_button(
                    "Baixar resultado em CSV",
                    resultado_registro.to_csv(index=False, sep=";").encode(
                        "ISO-8859-1",
                        errors="replace"
                    ),
                    "pesquisa_por_registro.csv",
                    "text/csv",
                    key="download_pesquisa_registro"
                )

# ==========================================
# ABA 6 - SISTEMA 5
# ==========================================

if _is_active("sistema5"):
    st.title("📦 Sistema 5")

    if st.button("Limpar itens DESCONSIDERADOS já cadastrados", key="limpar_desconsiderados_s5"):
        removidos_desconsiderados = limpar_itens_desconsiderados_sistema5()
        st.success(f"{removidos_desconsiderados} item(ns) desconsiderado(s) removido(s) do Sistema 5 ✅")

    st.divider()

    # ---- Download lista de fábricas ----
    @st.cache_data(ttl=120, show_spinner=False)
    def _excel_fabricas_s5():
        _df = pd.read_sql_query("""
            SELECT
                c.cliente_base   AS CLIENTE,
                f.ce_bri         AS "CE-BRI",
                f.endereco_fabrica AS ENDEREÇO
            FROM sistema5_fabricas f
            INNER JOIN sistema5_clientes c ON c.id = f.cliente_id
            ORDER BY c.cliente_base, f.ce_bri
        """, conn)
        if _df.empty:
            return None
        _buf = BytesIO()
        with pd.ExcelWriter(_buf, engine='openpyxl') as _w:
            _df.to_excel(_w, index=False, sheet_name="Fábricas")
        return _buf.getvalue()

    _fab_dl_bytes = _excel_fabricas_s5()
    if _fab_dl_bytes:
        st.download_button(
            "📥 Baixar lista de fábricas (Excel)",
            _fab_dl_bytes,
            "fabricas_sistema5.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="download_fabricas_s5"
        )

    st.divider()
    st.subheader("🔎 Pesquisa Global Sistema 5")

    termo_pesquisa_s5 = st.text_input(
        "Pesquisar item no Sistema 5",
        placeholder="Digite modelo, código, marca, descrição, IP, CE-BRI, fábrica ou cliente",
        key="pesquisa_global_sistema5"
    )

    if st.button("Pesquisar no Sistema 5", key="botao_pesquisa_global_s5"):
        if not clean(termo_pesquisa_s5):
            st.warning("Digite algo para pesquisar.")
        else:
            resultado_global_s5 = pesquisar_global_sistema5(termo_pesquisa_s5)

            if resultado_global_s5.empty:
                st.warning("Nenhum item encontrado no Sistema 5.")
            else:
                st.success(f"{len(resultado_global_s5)} item(ns) encontrado(s) no Sistema 5 ✅")
                st.dataframe(normalizar_df_para_exibicao(resultado_global_s5), use_container_width=True)

                st.download_button(
                    "Baixar resultado Sistema 5 CSV",
                    resultado_global_s5.to_csv(index=False, sep=";").encode(
                        "ISO-8859-1",
                        errors="replace"
                    ),
                    "pesquisa_global_sistema5.csv",
                    "text/csv",
                    key="download_pesquisa_global_s5"
                )


    with st.expander("ℹ️ Como funciona esta aba"):
        st.markdown("""
- Módulo para processos que ainda não têm certificado IP-BRI oficial emitido
- Importa Excel de **inclusões, manutenções ou recertificações** — o tipo é detectado pelo nome do arquivo
- **O arquivo precisa ter IP no nome** (ex: `INCLUSÃO 06-01-26 F01 IP-0094-26.xlsx`)
- Cada aba do Excel é tratada como uma **família** pelo número presente no nome da aba
- Os itens salvos aqui também são consultados pelo **Preenchimento de Confirmação**
- Organizado por: categoria → cliente → fábrica → processo
""")

    categoria_s5 = st.radio(
        "Categoria",
        ["SISTEMA 5 NOVO PROJETO", "SISTEMA 5 PROPRIOS", "SISTEMA 5 FOCUS"],
        horizontal=True,
        key="s5_categoria"
    )

    # --- Seleção de cliente ---
    if categoria_s5 == "SISTEMA 5 NOVO PROJETO":
        cliente_s5 = st.text_input(
            "Cliente / Solicitante",
            value="BOLSA",
            key="s5_cliente_np"
        )
    elif categoria_s5 == "SISTEMA 5 FOCUS":
        cliente_s5 = st.text_input(
            "Cliente / Solicitante",
            value="FOCUS",
            key="s5_cliente_focus"
        )
    else:
        # SISTEMA 5 PROPRIOS — usa dropdown com clientes já cadastrados + opção de novo
        clientes_proprios_banco = listar_clientes_sistema5_banco(categoria_s5)
        opcoes_clientes_proprios = clientes_proprios_banco["cliente_base"].tolist() if not clientes_proprios_banco.empty else []
        opcoes_clientes_proprios = ["➕ Novo cliente..."] + opcoes_clientes_proprios

        escolha_cliente_proprios = st.selectbox(
            "Cliente",
            opcoes_clientes_proprios,
            key="s5_cliente_proprios_select"
        )

        if escolha_cliente_proprios == "➕ Novo cliente...":
            cliente_s5 = st.text_input(
                "Nome do novo cliente",
                placeholder="Ex: EMPRESA XYZ",
                key="s5_cliente_proprios_novo"
            ).upper()
            if cliente_s5:
                st.info(f"Novo cliente: **{cliente_s5}** — será criado ao salvar o primeiro processo.")
        else:
            cliente_s5 = escolha_cliente_proprios
            st.success(f"Cliente selecionado: **{cliente_s5}**")

    st.subheader("Fábrica")

    # Busca fábricas das duas fontes: registros + sistema5_fabricas
    fabricas_disponiveis_s5 = listar_fabricas_sistema5_banco(cliente_s5, categoria_s5)

    usar_fabrica_existente = False
    fabrica_padrao  = ""
    ce_padrao       = ""
    endereco_padrao = ""
    idx_seguro      = 0
    dados_fabrica_sugeridos = None

    if not fabricas_disponiveis_s5.empty:
        usar_fabrica_existente = st.checkbox(
            "Usar fábrica já cadastrada",
            value=True,
            key="s5_usar_fabrica_existente"
        )
    else:
        if clean(cliente_s5):
            st.info(f"ℹ️ Nenhuma fábrica cadastrada para **{cliente_s5}** ainda. Preencha os campos abaixo manualmente — a fábrica será criada ao salvar o primeiro processo.")

    if usar_fabrica_existente and not fabricas_disponiveis_s5.empty:
        opcoes_fabrica_s5 = []

        for _, linha_fab in fabricas_disponiveis_s5.iterrows():
            fab    = clean(linha_fab.get("fabrica", ""))
            ce     = clean(linha_fab.get("ce_bri", ""))
            origem = clean(linha_fab.get("origem", ""))
            opcoes_fabrica_s5.append(f"{fab} | {ce} ({origem})")

        idx_escolhido_fab = st.selectbox(
            "Selecione uma fábrica",
            range(len(opcoes_fabrica_s5)),
            format_func=lambda i: opcoes_fabrica_s5[i],
            key=f"s5_fabrica_existente_select_{cliente_s5}"
        )

        # Garante que o índice nunca ultrapasse o tamanho da lista atual
        idx_seguro = min(idx_escolhido_fab, len(fabricas_disponiveis_s5) - 1)

        # Pega os dados direto do DataFrame pelo índice — sem parse de string
        linha_selecionada = fabricas_disponiveis_s5.iloc[idx_seguro]
        fabrica_padrao  = clean(linha_selecionada.get("fabrica", ""))
        ce_padrao       = clean(linha_selecionada.get("ce_bri", ""))
        endereco_padrao = clean(linha_selecionada.get("endereco_fabrica", ""))

        dados_fabrica_sugeridos = {
            "fabrica":          fabrica_padrao,
            "ce_bri":           ce_padrao,
            "endereco_fabrica": endereco_padrao,
        }

        st.success("Dados da fábrica carregados ✅")

    # key inclui cliente + índice da fábrica → sempre reseta ao trocar qualquer um dos dois
    _key_fab = f"{cliente_s5}_{idx_seguro}"

    col_f1, col_f2 = st.columns(2)

    with col_f1:
        fabrica_s5 = st.text_input(
            "Fábrica",
            value=fabrica_padrao,
            placeholder="Ex: F01, F02, FÁBRICA 01...",
            key=f"s5_fabrica_{_key_fab}"
        )

        ce_bri_s5 = st.text_input(
            "CE-BRI da fábrica",
            value=ce_padrao,
            placeholder="Ex: CE-BRI-INNAC-02484-01A",
            key=f"s5_ce_bri_{_key_fab}"
        )

    with col_f2:
        endereco_s5 = st.text_area(
            "Endereço da fábrica",
            value="" if not endereco_padrao or pd.isna(endereco_padrao) else str(endereco_padrao),
            placeholder="Cole aqui o endereço completo da fábrica",
            height=120,
            key=f"s5_endereco_{_key_fab}"
        )

    # Fabricante automático — mostra se a fábrica selecionada tem histórico
    if clean(fabrica_s5):
        fabricante_sugerido = buscar_fabricante_por_fabrica_s5(cliente_s5, fabrica_s5, ce_bri_s5)
        if fabricante_sugerido:
            st.info(f"🏭 Fabricante identificado para esta fábrica: **{fabricante_sugerido}** "
                    f"— será usado automaticamente em processos de RECERTIFICAÇÃO se o Excel não informar a marca.")
            st.session_state["s5_fabricante_sugerido"] = fabricante_sugerido
        else:
            st.session_state["s5_fabricante_sugerido"] = ""

    if clean(ce_bri_s5) and not clean(endereco_s5):
        dados_por_ce = buscar_dados_fabrica_existente(
            cliente_s5,
            "",
            ce_bri_s5
        )

        if dados_por_ce and clean(dados_por_ce.get("endereco_fabrica", "")):
            st.info("Existe endereço salvo para este CE-BRI nos Registros. Você pode copiar/preencher acima.")
            st.code(dados_por_ce.get("endereco_fabrica", ""))

    st.divider()
    st.subheader("Enviar Excel(s) de processo")

    modo_upload = st.radio(
        "Modo de envio",
        ["📄 Excels individuais", "🗜️ ZIP com vários processos"],
        horizontal=True,
        key="s5_modo_upload"
    )

    if modo_upload == "🗜️ ZIP com vários processos":
        zip_upload = st.file_uploader(
            "Envie o ZIP contendo os Excels (com IP no nome)",
            type=["zip"],
            key="s5_zip_upload"
        )

        arquivos_s5 = []

        if zip_upload:
            try:
                import zipfile as zipfile_mod
                from io import BytesIO

                with zipfile_mod.ZipFile(zip_upload, "r") as zf:
                    nomes = [
                        n for n in zf.namelist()
                        if n.lower().endswith((".xlsx", ".xls"))
                        and not n.startswith("__MACOSX")
                        and not "/." in n
                    ]

                    if not nomes:
                        st.error("Nenhum arquivo Excel encontrado dentro do ZIP.")
                    else:
                        st.info(f"📦 {len(nomes)} Excel(s) encontrado(s) no ZIP.")
                        for nome in nomes:
                            dados = zf.read(nome)
                            nome_base = nome.split("/")[-1]  # remove subpastas
                            buf = BytesIO(dados)
                            buf.name = nome_base
                            buf.size = len(dados)
                            arquivos_s5.append(buf)

            except Exception as e:
                st.error(f"Erro ao abrir ZIP: {e}")
    else:
        arquivos_s5 = st.file_uploader(
            "Envie um ou mais Excels com IP no nome",
            type=["xlsx", "xls"],
            accept_multiple_files=True,
            key="s5_excel_multi"
        )

    if arquivos_s5:
        # Validação de tamanho total — Streamlit Cloud rejeita lotes muito grandes
        LIMITE_MB_POR_LOTE = 150
        tamanho_total_mb = sum(a.size for a in arquivos_s5) / (1024 * 1024)

        fila = []
        erros = []

        if tamanho_total_mb > LIMITE_MB_POR_LOTE:
            qtd_arquivos = len(arquivos_s5)
            tamanho_medio = tamanho_total_mb / qtd_arquivos
            lote_sugerido = max(1, int(LIMITE_MB_POR_LOTE / tamanho_medio))
            st.error(
                f"⛔ Tamanho total dos arquivos: **{tamanho_total_mb:.1f}MB** "
                f"— excede o limite de {LIMITE_MB_POR_LOTE}MB por envio.\n\n"
                f"Envie em lotes de até **{lote_sugerido} arquivo(s)** por vez."
            )
        else:
            if tamanho_total_mb > 80:
                st.warning(
                    f"⚠️ Lote grande: {tamanho_total_mb:.1f}MB — "
                    f"o processamento pode demorar um pouco mais."
                )

            st.markdown(f"**{len(arquivos_s5)} arquivo(s) — {tamanho_total_mb:.1f}MB total.** Revise abaixo e clique em **Salvar todos** no final.")

            # ---- Pré-processamento: lê todos os arquivos e monta fila ----
            for idx_arquivo, arquivo_s5 in enumerate(arquivos_s5):
                ip_extraido          = extrair_ip_processo(arquivo_s5.name)
                data_extraida        = extrair_data_processo(arquivo_s5.name)
                tipo_detectado       = detectar_tipo_processo(arquivo_s5.name)
                fabrica_detectada_nm = extrair_codigo_fabrica_nome(arquivo_s5.name)
                dados_fab_arq        = buscar_fabrica_por_codigo_s5(cliente_s5, fabrica_detectada_nm) if fabrica_detectada_nm else None

                if not ip_extraido:
                    erros.append({"arquivo": arquivo_s5.name, "motivo": "IP não encontrado no nome do arquivo"})
                    continue

                # Fábrica selecionada manualmente SEMPRE tem prioridade.
                # A detecção automática pelo nome do arquivo só preenche CE-BRI e endereço
                # se o usuário não tiver informado — nunca sobrescreve a fábrica escolhida.
                fab_final = fabrica_s5
                ce_final  = ce_bri_s5
                end_final = endereco_s5

                # Se o usuário não preencheu fábrica manualmente, tenta puxar dos registros
                if not clean(fab_final) and dados_fab_arq:
                    fab_final = dados_fab_arq.get("fabrica", "")
                    ce_final  = dados_fab_arq.get("ce_bri", "")
                    end_final = dados_fab_arq.get("endereco_fabrica", "")
                elif dados_fab_arq:
                    # Fábrica manual definida — completa só CE-BRI e endereço se estiverem vazios
                    if not clean(ce_final):
                        ce_final  = dados_fab_arq.get("ce_bri", ce_final)
                    if not clean(end_final):
                        end_final = dados_fab_arq.get("endereco_fabrica", end_final)

                dup = ip_processo_ja_existe_sistema5(ip_extraido, cliente_s5, fab_final)

                try:
                    arquivo_s5.seek(0)
                    df_arq = _ler_excel_sistema5_cached(arquivo_s5.read(), arquivo_s5.name)
                except Exception as e:
                    erros.append({"arquivo": arquivo_s5.name, "motivo": str(e)})
                    continue

                if df_arq.empty:
                    erros.append({"arquivo": arquivo_s5.name, "motivo": "Nenhum item encontrado no Excel"})
                    continue

                fabricante_sessao = st.session_state.get("s5_fabricante_sugerido", "")
                if tipo_detectado == "RECERTIFICACAO" and fabricante_sessao:
                    mask = df_arq["MARCA"].isna() | (df_arq["MARCA"].str.strip() == "")
                    df_arq.loc[mask, "MARCA"] = fabricante_sessao

                fila.append({
                    "idx":       idx_arquivo,
                    "arquivo":   arquivo_s5,
                    "nome":      arquivo_s5.name,
                    "ip":        ip_extraido,
                    "tipo":      tipo_detectado,
                    "data":      data_extraida or "",
                    "fabrica":   fab_final,
                    "ce_bri":    ce_final,
                    "endereco":  end_final,
                    "df":        df_arq,
                    "duplicado": dup,
                    "auto_fab":  dados_fab_arq is not None,
                })

        if erros:
            st.error(f"⛔ {len(erros)} arquivo(s) com problema — serão ignorados no salvamento:")
            for err in erros:
                st.caption(f"• **{err['arquivo']}** — {err['motivo']}")

        if fila:
            st.divider()
            st.markdown(f"### Revisão — {len(fila)} processo(s) prontos")

            with st.expander("⚙️ Ajustes globais (aplicar a todos)", expanded=False):
                col_g1, col_g2 = st.columns(2)
                with col_g1:
                    tipos_global = ["— manter individual —", "INCLUSAO", "MANUTENCAO", "RECERTIFICACAO", "INICIAL", "OUTROS"]
                    tipo_global = st.selectbox("Forçar tipo para todos", tipos_global, key="s5_tipo_global")
                with col_g2:
                    data_global = st.text_input("Forçar data para todos (opcional)", placeholder="AAAA-MM-DD", key="s5_data_global")

            indices_selecionados = []

            for item in fila:
                tem_dup = not item["duplicado"].empty
                status_icon = "⚠️" if tem_dup else "✅"
                label_exp = (
                    f"{status_icon} {item['nome']} | "
                    f"IP: {item['ip']} | "
                    f"Tipo: {item['tipo']} | "
                    f"Fábrica: {item['fabrica']} | "
                    f"{len(item['df'])} itens"
                )

                with st.expander(label_exp, expanded=tem_dup):
                    col_r1, col_r2, col_r3 = st.columns(3)
                    col_r1.metric("IP", item["ip"])
                    col_r2.metric("Itens", len(item["df"]))
                    col_r3.metric("Fábrica", item["fabrica"])

                    if item["auto_fab"]:
                        st.success("Fábrica vinculada automaticamente pelos Registros ✅")

                    col_t1, col_t2 = st.columns(2)
                    with col_t1:
                        tipos = ["INCLUSAO", "MANUTENCAO", "RECERTIFICACAO", "INICIAL", "OUTROS"]
                        tipo_arq = st.selectbox(
                            "Tipo",
                            tipos,
                            index=tipos.index(item["tipo"]) if item["tipo"] in tipos else 0,
                            key=f"s5_tipo_rev_{item['idx']}_{item['nome']}"
                        )
                        item["tipo"] = tipo_arq

                    with col_t2:
                        data_arq = st.text_input(
                            "Data",
                            value=item["data"],
                            key=f"s5_data_rev_{item['idx']}_{item['nome']}",
                            help="Formato AAAA-MM-DD (ex: 2026-04-09). Outros formatos comuns "
                                 "(DD-MM-AAAA, DD/MM/AAAA) são convertidos automaticamente."
                        )
                        data_normalizada, _aviso_data = normalizar_data_processo_manual(data_arq)
                        item["data"] = data_normalizada
                        if _aviso_data:
                            st.warning(_aviso_data)
                        elif data_normalizada != clean(data_arq) and clean(data_arq):
                            st.caption(f"✏️ Convertida automaticamente para {data_normalizada}")

                    if tem_dup:
                        st.warning("⚠️ Já existe processo com este IP para esta fábrica:")
                        st.dataframe(normalizar_df_para_exibicao(item["duplicado"]), use_container_width=True)
                        item["substituir"] = st.checkbox(
                            "Substituir processo existente ao salvar",
                            value=False,
                            key=f"s5_sub_{item['idx']}_{item['nome']}"
                        )
                    else:
                        item["substituir"] = False

                    _df_preview = item["df"].head(10) if item["df"] is not None and not item["df"].empty else None
                    st.dataframe(normalizar_df_para_exibicao(_df_preview), use_container_width=True)
                    if len(item["df"]) > 10:
                        st.caption(f"... e mais {len(item['df']) - 10} item(ns)")

                    incluir = st.checkbox(
                        "Incluir este processo no salvamento",
                        value=not tem_dup,
                        key=f"s5_incluir_{item['idx']}_{item['nome']}"
                    )
                    if incluir:
                        indices_selecionados.append(item["idx"])

            # Aplicar ajustes globais
            for item in fila:
                if tipo_global != "— manter individual —":
                    item["tipo"] = tipo_global
                if clean(data_global):
                    data_global_norm, _aviso_data_global = normalizar_data_processo_manual(data_global)
                    item["data"] = data_global_norm
                    if _aviso_data_global:
                        st.warning(_aviso_data_global)

            st.divider()
            fila_final = [i for i in fila if i["idx"] in indices_selecionados]
            st.markdown(
                f"**{len(fila_final)} processo(s) selecionado(s)** "
                f"| {sum(len(i['df']) for i in fila_final)} itens no total"
            )

            if not clean(cliente_s5):
                st.error("⛔ Informe o cliente antes de salvar.")
            elif not fila_final:
                st.warning("Nenhum processo selecionado.")
            else:
                if st.button(
                    f"💾 Salvar {len(fila_final)} processo(s) no Sistema 5",
                    key="s5_salvar_todos",
                    type="primary"
                ):
                    salvos   = 0
                    falhos   = []
                    progress = st.progress(0, text="Salvando...")

                    for i_prog, item in enumerate(fila_final):
                        try:
                            if item["substituir"] and not item["duplicado"].empty:
                                for _, proc_dup in item["duplicado"].iterrows():
                                    deletar_processo_sistema5(proc_dup["arquivo_id"])

                            total_itens = salvar_inclusao_sistema5(
                                categoria_s5,
                                cliente_s5,
                                item["fabrica"],
                                item["ce_bri"],
                                item["endereco"],
                                item["tipo"],
                                item["ip"],
                                item["data"],
                                item["nome"],
                                item["df"]
                            )
                            salvos += 1
                            progress.progress(
                                (i_prog + 1) / len(fila_final),
                                text=f"Salvando {item['ip']}... ({i_prog+1}/{len(fila_final)})"
                            )
                        except Exception as e:
                            falhos.append({"arquivo": item["nome"], "erro": str(e)})

                    progress.empty()
                    st.cache_data.clear()

                    if salvos:
                        st.success(f"✅ {salvos} processo(s) salvos com sucesso!")
                    if falhos:
                        st.error(f"⛔ {len(falhos)} processo(s) com erro:")
                        for f in falhos:
                            st.caption(f"• **{f['arquivo']}** — {f['erro']}")
                    if salvos:
                        st.rerun()

    st.divider()

    with st.expander("🔍 Verificador de descrições sem medidas"):
        st.caption(
            "Varre todos os itens e mostra os que não têm medidas no NOME. "
            "A ordem correta é: medidas primeiro (ex: 25X15X10CM), depois o mecanismo."
        )

        _clientes_med = listar_clientes_sistema5_banco("SISTEMA 5 PROPRIOS")
        _opcoes_clientes_med = ["Todos os clientes"] + (
            _clientes_med["cliente_base"].tolist() if not _clientes_med.empty else []
        )
        _filtro_cliente_med = st.selectbox(
            "Filtrar por cliente",
            _opcoes_clientes_med,
            key="verif_med_cliente"
        )
        _cliente_filtro_med = (
            "" if _filtro_cliente_med == "Todos os clientes" else _filtro_cliente_med
        )

        if st.button("🔍 Verificar agora", key="btn_verificar_medidas"):
            with st.spinner("Verificando descrições..."):
                _df_sem_med = verificar_itens_sem_medidas(_cliente_filtro_med)
            st.session_state["resultado_sem_medidas"] = _df_sem_med

        _df_result_med = st.session_state.get("resultado_sem_medidas")
        if _df_result_med is not None:
            if _df_result_med.empty:
                st.success("Todos os itens têm medidas na descrição ✅")
            else:
                st.warning(f"{len(_df_result_med)} item(ns) sem medidas no NOME.")
                st.dataframe(normalizar_df_para_exibicao(_df_result_med), use_container_width=True)
                st.download_button(
                    "⬇️ Baixar lista CSV",
                    _df_result_med.to_csv(index=False, sep=";").encode("ISO-8859-1", errors="replace"),
                    "itens_sem_medidas.csv",
                    "text/csv",
                    key="download_sem_medidas"
                )

    with st.expander("🔁 Mover processos em lote para outra fábrica"):
        if "s5_mover_selecao" not in st.session_state:
            st.session_state["s5_mover_selecao"] = []

        st.caption("Digite o IP de um processo, adicione à fila, repita quantas vezes quiser e mova tudo de uma vez.")

        _col_ip1, _col_ip2 = st.columns([4, 1])
        with _col_ip1:
            _ip_busca_mv = st.text_input(
                "Número do processo (IP)",
                placeholder="Ex: IP-0094-26",
                key="s5_mover_ip_input"
            )
        with _col_ip2:
            st.write("")
            _btn_buscar_mv = st.button("Buscar", key="s5_mover_btn_buscar")

        if _btn_buscar_mv and clean(_ip_busca_mv):
            _res_busca_mv = buscar_processos_por_ip(_ip_busca_mv)
            st.session_state["s5_mover_resultados"] = (
                _res_busca_mv.to_dict("records") if not _res_busca_mv.empty else []
            )

        _resultados_mv = st.session_state.get("s5_mover_resultados", [])
        if _resultados_mv:
            st.markdown(f"**{len(_resultados_mv)} resultado(s):**")
            for _r in _resultados_mv:
                _aid = int(_r["arquivo_id"])
                _ja_sel = any(s["arquivo_id"] == _aid for s in st.session_state["s5_mover_selecao"])
                _cr1, _cr2 = st.columns([5, 1])
                _cr1.caption(
                    f"`{_r['ip_processo']}` · {_r['tipo_processo'] or ''} · "
                    f"{_r['fabrica']} · {_r['cliente_base']}"
                )
                if _ja_sel:
                    _cr2.success("✓ Na fila")
                else:
                    if _cr2.button("+ Adicionar", key=f"s5_add_mv_{_aid}"):
                        st.session_state["s5_mover_selecao"].append({
                            "arquivo_id": _aid,
                            "ip_processo": _r["ip_processo"],
                            "fabrica_atual": _r["fabrica"],
                            "cliente_base":  _r["cliente_base"],
                        })
                        st.rerun()

        _selecao_mv = st.session_state["s5_mover_selecao"]
        if _selecao_mv:
            st.divider()
            st.markdown(f"**Fila — {len(_selecao_mv)} processo(s) para mover:**")
            for _s in list(_selecao_mv):
                _cs1, _cs2 = st.columns([5, 1])
                _cs1.write(f"`{_s['ip_processo']}` · {_s['fabrica_atual']} · {_s['cliente_base']}")
                if _cs2.button("✕", key=f"s5_rem_mv_{_s['arquivo_id']}"):
                    st.session_state["s5_mover_selecao"] = [
                        x for x in _selecao_mv if x["arquivo_id"] != _s["arquivo_id"]
                    ]
                    st.rerun()

            if st.button("Limpar fila", key="s5_limpar_selecao_mv"):
                st.session_state["s5_mover_selecao"] = []
                st.session_state.pop("s5_mover_resultados", None)
                st.rerun()

            st.divider()
            _todas_fabs_mv = listar_todas_fabricas_para_mover()
            if _todas_fabs_mv.empty:
                st.warning("Nenhuma fábrica cadastrada no Sistema 5.")
            else:
                _opcoes_fab_mv = [
                    (int(r["id"]), f"{r['fabrica']} | {r.get('ce_bri','') or ''} ({r['cliente_base']})")
                    for _, r in _todas_fabs_mv.iterrows()
                ]
                _sel_fab_mv = st.selectbox(
                    "Mover todos para qual fábrica?",
                    options=range(len(_opcoes_fab_mv)),
                    format_func=lambda i: _opcoes_fab_mv[i][1],
                    key="s5_destino_fab_mv"
                )
                _destino_fab_id_mv   = _opcoes_fab_mv[_sel_fab_mv][0]
                _destino_fab_nome_mv = _opcoes_fab_mv[_sel_fab_mv][1].split(" | ")[0]

                _confirmar_lote_mv = st.checkbox(
                    f"Confirmo: mover {len(_selecao_mv)} processo(s) para **{_destino_fab_nome_mv}**",
                    key="s5_confirmar_lote_mv"
                )
                if _confirmar_lote_mv:
                    if st.button(
                        f"🔁 Mover {len(_selecao_mv)} processo(s) para {_destino_fab_nome_mv}",
                        key="s5_btn_mover_lote",
                        type="primary"
                    ):
                        _erros_mv = []
                        _ok_mv    = 0
                        for _s in _selecao_mv:
                            try:
                                mover_processo_para_fabrica(_s["arquivo_id"], _destino_fab_id_mv)
                                _ok_mv += 1
                            except Exception as _emv:
                                _erros_mv.append(f"{_s['ip_processo']}: {_emv}")

                        if _ok_mv:
                            st.success(f"✅ {_ok_mv} processo(s) movido(s) para **{_destino_fab_nome_mv}**")
                        for _emsg in _erros_mv:
                            st.error(_emsg)

                        st.session_state["s5_mover_selecao"] = []
                        st.session_state.pop("s5_mover_resultados", None)
                        st.cache_data.clear()
                        st.rerun()

    st.divider()

    # ---- Exclusão em lote por IP ----
    with st.expander("🗑️ Excluir processos em lote por IP", expanded=False):
        if "s5_excluir_fila" not in st.session_state:
            st.session_state["s5_excluir_fila"] = []

        _col_ex1, _col_ex2 = st.columns([3, 1])
        with _col_ex1:
            _ip_excluir = st.text_input(
                "Número do IP",
                placeholder="Ex: IP-0001-25",
                key="s5_excluir_ip_input"
            )
        with _col_ex2:
            st.markdown("<br>", unsafe_allow_html=True)
            _btn_buscar_ex = st.button("🔍 Buscar", key="s5_excluir_buscar")

        if _btn_buscar_ex and _ip_excluir.strip():
            _res_ex = buscar_processos_por_ip(_ip_excluir.strip())
            if _res_ex.empty:
                st.warning(f"Nenhum processo encontrado para '{_ip_excluir}'.")
            else:
                _fila_ids = {p["arquivo_id"] for p in st.session_state["s5_excluir_fila"]}
                _adicionados = 0
                for _, _row_ex in _res_ex.iterrows():
                    _aid = int(_row_ex["arquivo_id"])
                    if _aid not in _fila_ids:
                        st.session_state["s5_excluir_fila"].append({
                            "arquivo_id":   _aid,
                            "ip_processo":  _row_ex.get("ip_processo", ""),
                            "fabrica":      _row_ex.get("fabrica", ""),
                            "tipo":         _row_ex.get("tipo_processo", ""),
                            "data":         _row_ex.get("data_processo", ""),
                            "cliente_base": _row_ex.get("cliente_base", ""),
                        })
                        _adicionados += 1
                if _adicionados:
                    st.success(f"✅ {_adicionados} processo(s) adicionado(s) à fila.")
                else:
                    st.info("Processo(s) já estava(m) na fila.")

        # Exibe fila atual
        if st.session_state["s5_excluir_fila"]:
            st.markdown(f"**Fila de exclusão — {len(st.session_state['s5_excluir_fila'])} processo(s):**")
            for _idx_ex, _item_ex in enumerate(st.session_state["s5_excluir_fila"]):
                _c1, _c2 = st.columns([5, 1])
                with _c1:
                    st.caption(
                        f"• {_item_ex['ip_processo']}  |  "
                        f"{_item_ex['cliente_base']}  |  "
                        f"{_item_ex['fabrica']}  |  "
                        f"{_item_ex['tipo']}  |  "
                        f"{_item_ex['data']}"
                    )
                with _c2:
                    if st.button("✕", key=f"s5_ex_rem_{_idx_ex}_{_item_ex['arquivo_id']}"):
                        st.session_state["s5_excluir_fila"].pop(_idx_ex)
                        st.rerun()

            st.divider()
            _confirmar_excluir_lote = st.checkbox(
                f"Confirmo que quero excluir permanentemente os {len(st.session_state['s5_excluir_fila'])} processo(s) acima",
                key="s5_excluir_confirmar"
            )
            if _confirmar_excluir_lote:
                if st.button(
                    f"🗑️ Excluir {len(st.session_state['s5_excluir_fila'])} processo(s)",
                    key="s5_excluir_btn_confirmar",
                    type="primary"
                ):
                    _ids_excluir = [p["arquivo_id"] for p in st.session_state["s5_excluir_fila"]]
                    _ph = ",".join("?" * len(_ids_excluir))
                    _total_itens_ex = cursor.execute(
                        f"SELECT COUNT(*) FROM sistema5_itens WHERE arquivo_id IN ({_ph})",
                        _ids_excluir
                    ).fetchone()[0]
                    cursor.execute(
                        f"DELETE FROM sistema5_itens WHERE arquivo_id IN ({_ph})",
                        _ids_excluir
                    )
                    cursor.execute(
                        f"DELETE FROM sistema5_arquivos WHERE id IN ({_ph})",
                        _ids_excluir
                    )
                    commit_seguro()
                    st.success(
                        f"✅ {len(_ids_excluir)} processo(s) excluído(s) — {_total_itens_ex} itens removidos."
                    )
                    st.session_state["s5_excluir_fila"] = []
                    st.cache_data.clear()
                    st.rerun()
        else:
            st.info("Nenhum processo na fila. Busque por IP para adicionar.")

    st.divider()
    st.subheader("Estrutura salva no Sistema 5")

    processos_s5 = listar_processos_sistema5_cached()

    if processos_s5.empty:
        st.info("Nenhum processo salvo ainda.")
    else:
        # ---- Navegação em duas camadas: lista → detalhe de um cliente ----
        # Usar session_state para evitar renderizar todos os processos de todos os
        # clientes ao mesmo tempo (causa o travamento reportado).
        _s5_nav = st.session_state.get("s5_nav_cliente")  # None = visão geral

        if _s5_nav:
            # ========== VISÃO DETALHE: processos de um único cliente ==========
            if st.button("← Voltar para todos os clientes", key="s5_nav_voltar"):
                del st.session_state["s5_nav_cliente"]
                st.rerun()

            _bloco_nav = processos_s5[processos_s5["cliente_base"] == _s5_nav]
            _fab_nav_list = _bloco_nav["fabrica"].dropna().unique().tolist()

            st.markdown(
                f"### 👤 {_s5_nav} — "
                f"{len(_fab_nav_list)} fábrica(s) | "
                f"{len(_bloco_nav)} processo(s) | "
                f"{int(_bloco_nav['qtd_itens'].fillna(0).sum())} itens"
            )

            for _fab_nav in _fab_nav_list:
                _bloco_fab_nav = _bloco_nav[_bloco_nav["fabrica"] == _fab_nav]
                _tot_proc_nav = len(_bloco_fab_nav)
                _tot_itens_nav = int(_bloco_fab_nav["qtd_itens"].fillna(0).sum())

                with st.expander(
                    f"🏭 {_fab_nav} — {_tot_proc_nav} processo(s) | {_tot_itens_nav} itens",
                    expanded=False
                ):
                    # Tabela resumo dos processos — sem text_input por processo
                    _colunas_resumo = ["ip_processo", "tipo_processo", "data_processo", "qtd_itens", "arquivo_nome"]
                    _colunas_existentes = [c for c in _colunas_resumo if c in _bloco_fab_nav.columns]
                    st.dataframe(
                        normalizar_df_para_exibicao(_bloco_fab_nav[_colunas_existentes].reset_index(drop=True)),
                        use_container_width=True
                    )

                    # Um único selectbox para escolher qual processo inspecionar
                    _opcoes_proc_nav = [
                        f"{r.get('ip_processo','')} | {r.get('tipo_processo','')} | "
                        f"{r.get('data_processo','')} ({int(r.get('qtd_itens', 0) or 0)} itens)"
                        for _, r in _bloco_fab_nav.iterrows()
                    ]
                    _proc_sel_idx = st.selectbox(
                        "Inspecionar processo",
                        range(len(_opcoes_proc_nav)),
                        format_func=lambda i: _opcoes_proc_nav[i],
                        key=f"s5_proc_sel_{_fab_nav}_{_s5_nav}"
                    )

                    _proc_row_nav = _bloco_fab_nav.iloc[_proc_sel_idx]
                    _arquivo_id_nav = int(_proc_row_nav["arquivo_id"])

                    _termo_nav = st.text_input(
                        "Pesquisar item dentro deste processo",
                        placeholder="modelo, marca, descrição ou código",
                        key=f"s5_item_busca_{_arquivo_id_nav}"
                    )

                    _itens_nav = buscar_itens_processo_sistema5(_arquivo_id_nav, _termo_nav)

                    if _itens_nav.empty:
                        st.warning("Nenhum item encontrado dentro deste processo.")
                    else:
                        st.success(f"{len(_itens_nav)} item(ns) encontrado(s) ✅")
                        st.dataframe(normalizar_df_para_exibicao(_itens_nav), use_container_width=True)
                        st.download_button(
                            "Baixar itens deste processo CSV",
                            _itens_nav.to_csv(index=False, sep=";").encode("ISO-8859-1", errors="replace"),
                            f"sistema5_processo_{_arquivo_id_nav}.csv",
                            "text/csv",
                            key=f"download_itens_nav_{_arquivo_id_nav}"
                        )

                    # --- Deletar processo individual ---
                    st.divider()
                    _confirmar_del_nav = st.checkbox(
                        f"Confirmo que quero remover permanentemente este processo e seus "
                        f"{int(_proc_row_nav.get('qtd_itens', 0) or 0)} itens",
                        key=f"confirmar_del_nav_{_arquivo_id_nav}"
                    )
                    if _confirmar_del_nav:
                        if st.button("🗑️ Deletar processo", key=f"btn_del_nav_{_arquivo_id_nav}"):
                            try:
                                qtd_del = deletar_processo_sistema5(_arquivo_id_nav)
                                st.success(
                                    f"Processo {_proc_row_nav.get('ip_processo', '')} removido. "
                                    f"{qtd_del} itens deletados ✅"
                                )
                                st.cache_data.clear()
                                st.rerun()
                            except Exception as e:
                                st.error(f"Erro ao deletar: {e}")

                    # --- Excluir todos os processos desta fábrica ---
                    st.divider()
                    _key_fab_del_nav = f"{_s5_nav}_{_fab_nav}".replace(" ", "_")
                    _confirmar_del_fab_nav = st.checkbox(
                        f"Confirmo que quero excluir todos os {_tot_proc_nav} processo(s) "
                        f"e {_tot_itens_nav} itens de {_fab_nav}",
                        key=f"confirmar_del_fab_nav_{_key_fab_del_nav}"
                    )
                    if _confirmar_del_fab_nav:
                        if st.button(
                            f"🗑️ Excluir todos os processos de {_fab_nav}",
                            key=f"btn_del_fab_nav_{_key_fab_del_nav}"
                        ):
                            try:
                                ids_fab_nav = [int(aid) for aid in _bloco_fab_nav["arquivo_id"].tolist()]
                                _ph_nav = ",".join("?" * len(ids_fab_nav))
                                _total_del_nav = cursor.execute(
                                    f"SELECT COUNT(*) FROM sistema5_itens WHERE arquivo_id IN ({_ph_nav})",
                                    ids_fab_nav
                                ).fetchone()[0]
                                cursor.execute(
                                    f"DELETE FROM sistema5_itens WHERE arquivo_id IN ({_ph_nav})",
                                    ids_fab_nav
                                )
                                cursor.execute(
                                    f"DELETE FROM sistema5_arquivos WHERE id IN ({_ph_nav})",
                                    ids_fab_nav
                                )
                                commit_seguro()
                                st.success(
                                    f"✅ {len(ids_fab_nav)} processo(s) e {_total_del_nav} itens de "
                                    f"**{_fab_nav}** excluídos com sucesso."
                                )
                                st.cache_data.clear()
                                st.rerun()
                            except Exception as e:
                                st.error(f"Erro ao excluir: {e}")

            st.download_button(
                f"Baixar resumo de {_s5_nav} CSV",
                _bloco_nav.to_csv(index=False, sep=";").encode("ISO-8859-1", errors="replace"),
                f"sistema5_{_s5_nav}.csv",
                "text/csv",
                key="download_sistema5_detalhe_csv"
            )

        else:
            # ========== VISÃO GERAL: lista de clientes por categoria ==========
            # Apenas resumos — nenhum text_input ou SQL por processo nesta view.
            categorias = processos_s5["categoria"].dropna().unique().tolist()

            for _cat in categorias:
                with st.expander(f"📁 {_cat}", expanded=True):
                    _bloco_cat = processos_s5[processos_s5["categoria"] == _cat]
                    _clientes_cat = _bloco_cat["cliente_base"].dropna().unique().tolist()

                    for _cli in _clientes_cat:
                        _bloco_cli = _bloco_cat[_bloco_cat["cliente_base"] == _cli]
                        _tot_proc_cli = len(_bloco_cli)
                        _tot_itens_cli = int(_bloco_cli["qtd_itens"].fillna(0).sum())
                        _fabs_cli = _bloco_cli["fabrica"].dropna().unique().tolist()

                        _col_cli1, _col_cli2 = st.columns([6, 1])
                        _col_cli1.markdown(
                            f"**👤 {_cli}** — {len(_fabs_cli)} fábrica(s) | "
                            f"{_tot_proc_cli} processo(s) | {_tot_itens_cli} itens"
                        )
                        if _col_cli2.button("Ver →", key=f"s5_nav_btn_{_cat}_{_cli}"):
                            st.session_state["s5_nav_cliente"] = _cli
                            st.rerun()

            st.download_button(
                "Baixar resumo Sistema 5 CSV",
                processos_s5.to_csv(index=False, sep=";").encode("ISO-8859-1", errors="replace"),
                "sistema5_resumo.csv",
                "text/csv",
                key="download_sistema5_resumo"
            )



# ==========================================
# ABA 7 - IP-BRI PENDENTES
# ==========================================

if _is_active("pendentes"):
    st.title("⏳ IP-BRI Pendentes")

    st.info(
        "Use esta aba para cadastrar manualmente o IP-BRI de famílias agrupadas do Sistema 5, "
        "mas ainda não possuem certificado oficial emitido/cadastrado."
    )

    st.subheader("Famílias pendentes encontradas no Sistema 5")

    pendentes_ip_bri = listar_ip_bri_pendentes_sistema5()

    if pendentes_ip_bri.empty:
        st.success("Nenhuma família pendente de IP-BRI encontrada ✅")
    else:
        st.warning(f"{len(pendentes_ip_bri)} família(s) pendente(s) de IP-BRI.")
        st.dataframe(normalizar_df_para_exibicao(pendentes_ip_bri), use_container_width=True)

        st.download_button(
            "Baixar pendentes CSV",
            pendentes_ip_bri.to_csv(index=False, sep=";").encode("ISO-8859-1", errors="replace"),
            "ip_bri_pendentes.csv",
            "text/csv",
            key="download_ip_bri_pendentes"
        )

        st.divider()
        st.subheader("Cadastrar IP-BRI de uma família pendente")

        opcoes_pendentes = []
        for _, linha in pendentes_ip_bri.iterrows():
            label = (
                f"{linha.get('cliente_base', '')} | "
                f"{linha.get('fabrica', '')} | "
                f"{linha.get('ce_bri', '')} | "
                f"FAM {linha.get('familia', '')} | "
                f"{int(linha.get('qtd_processos', 0) or 0)} processo(s)"
            )
            opcoes_pendentes.append(label)

        escolha_pendente = st.selectbox(
            "Selecione a família pendente",
            opcoes_pendentes,
            key="select_ip_bri_pendente"
        )

        idx_escolhido = opcoes_pendentes.index(escolha_pendente)
        linha_escolhida = pendentes_ip_bri.iloc[idx_escolhido]

        col_ip1, col_ip2 = st.columns(2)

        with col_ip1:
            st.text_input("CE-BRI", value=clean(linha_escolhida.get("ce_bri", "")), disabled=True, key="ip_pendente_ce_bri")
            st.text_input("Família", value=clean(linha_escolhida.get("familia", "")), disabled=True, key="ip_pendente_familia")

            registro_copiavel = clean(linha_escolhida.get("registro", ""))

            if registro_copiavel:
                st.code(registro_copiavel)

            st.code(clean(linha_escolhida.get("ips_processos", "")))

            st.write(f"{int(linha_escolhida.get('qtd_processos', 0) or 0)} processo(s) | {int(linha_escolhida.get('qtd_itens', 0) or 0)} item(ns)")

        with col_ip2:
            novo_ip_bri_manual = st.text_input("IP-BRI a cadastrar", placeholder="Ex: IP-BRI-1550-26 ou 1550-26", key="novo_ip_bri_manual")
            obs_ip_bri_manual = st.text_input("Observação", placeholder="Opcional", key="obs_ip_bri_manual")

        if st.button("Salvar IP-BRI desta família", key="salvar_ip_bri_pendente"):
            ok, mensagem = salvar_ip_bri_familia(
                linha_escolhida.get("ce_bri", ""),
                linha_escolhida.get("familia", ""),
                novo_ip_bri_manual,
                obs_ip_bri_manual
            )

            if ok:
                st.success(mensagem)
            else:
                st.error(mensagem)

    st.divider()
    st.subheader("Cadastro manual direto")

    col_manual1, col_manual2, col_manual3 = st.columns(3)

    with col_manual1:
        ce_manual = st.text_input("CE-BRI", placeholder="CE-BRI-INNAC-02484-01A", key="manual_ce_bri_ip")

    with col_manual2:
        fam_manual = st.text_input("Família", placeholder="Ex: 12", key="manual_familia_ip")

    with col_manual3:
        ip_manual = st.text_input("IP-BRI", placeholder="Ex: IP-BRI-1550-26", key="manual_ip_bri")

    obs_manual = st.text_input("Observação manual", placeholder="Opcional", key="manual_obs_ip_bri")

    if st.button("Salvar cadastro manual", key="salvar_ip_bri_manual_direto"):
        ok, mensagem = salvar_ip_bri_familia(ce_manual, fam_manual, ip_manual, obs_manual)

        if ok:
            st.success(mensagem)
        else:
            st.error(mensagem)

    st.divider()
    st.subheader("IP-BRI manuais já cadastrados")

    manuais = listar_ip_bri_manuais()

    if manuais.empty:
        st.info("Nenhum IP-BRI manual cadastrado ainda.")
    else:
        st.dataframe(normalizar_df_para_exibicao(manuais), use_container_width=True)

        st.download_button(
            "Baixar IP-BRI manuais CSV",
            manuais.to_csv(index=False, sep=";").encode("ISO-8859-1", errors="replace"),
            "ip_bri_manuais.csv",
            "text/csv",
            key="download_ip_bri_manuais"
        )

        st.divider()
        st.subheader("Editar ou excluir IP-BRI manual")

        opcoes_manuais = []

        for _, linha in manuais.iterrows():
            label = (
                f"ID {linha.get('id', '')} | "
                f"{linha.get('ce_bri', '')} | "
                f"FAM {linha.get('familia', '')} | "
                f"{linha.get('ip_bri', '')}"
            )
            opcoes_manuais.append(label)

        escolha_manual = st.selectbox(
            "Selecione o cadastro para editar/excluir",
            opcoes_manuais,
            key="select_editar_ip_bri_manual"
        )

        idx_manual = opcoes_manuais.index(escolha_manual)
        linha_manual = manuais.iloc[idx_manual]

        registro_manual_id = int(linha_manual.get("id"))

        col_edit1, col_edit2, col_edit3 = st.columns(3)

        with col_edit1:
            st.caption("CE-BRI vinculado")
            st.code(clean(linha_manual.get("ce_bri", "")))

        with col_edit2:
            st.caption("Família vinculada")
            st.code(clean(linha_manual.get("familia", "")))

        with col_edit3:
            novo_ip_editado = st.text_input(
                "Novo IP-BRI",
                value=clean(linha_manual.get("ip_bri", "")),
                key=f"edit_ip_bri_novo_{registro_manual_id}"
            )

        nova_obs_editada = st.text_input(
            "Observação",
            value=clean(linha_manual.get("observacao", "")),
            key=f"edit_ip_obs_nova_{registro_manual_id}"
        )

        col_btn1, col_btn2 = st.columns(2)

        with col_btn1:
            if st.button("Salvar alteração do IP-BRI", key="btn_salvar_edit_ip_manual"):
                ok, mensagem = atualizar_ip_bri_manual_por_id(
                    registro_manual_id,
                    novo_ip_editado,
                    nova_obs_editada
                )

                if ok:
                    st.success(mensagem)
                else:
                    st.error(mensagem)

        with col_btn2:
            confirmar_exclusao_ip = st.checkbox(
                "Confirmo que quero excluir este cadastro",
                key="confirmar_excluir_ip_manual"
            )

            if st.button("Excluir cadastro selecionado", key="btn_excluir_ip_manual"):
                if not confirmar_exclusao_ip:
                    st.warning("Marque a confirmação antes de excluir.")
                else:
                    ok, mensagem = excluir_ip_bri_manual_por_id(registro_manual_id)

                    if ok:
                        st.success(mensagem)
                    else:
                        st.error(mensagem)



# ==========================================
# ABA 8 - PAINEL DE COBERTURA
# ==========================================

if _is_active("cobertura"):
    st.title("📊 Painel de Cobertura")

    st.info(
        "Visão geral por cliente, fábrica, CE-BRI, família e quantidade de itens. "
        "Use para saber quantas fábricas existem, quantas famílias cada fábrica possui "
        "e quantos itens existem em cada família."
    )

    resumo = cobertura_resumo_geral()

    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("Clientes", resumo.get("clientes_registros", 0))
    c2.metric("Fábricas", resumo.get("fabricas_registros", 0))
    c3.metric("Famílias Registros", resumo.get("familias_registros", 0))
    c4.metric("Famílias Sistema 5", resumo.get("familias_sistema5", 0))
    c5.metric("Pendentes IP-BRI", resumo.get("pendentes_ip_bri", 0))

    st.divider()

    st.subheader("Resumo por fábrica")

    df_fabricas = cobertura_fabricas()

    if df_fabricas.empty:
        st.info("Nenhuma fábrica encontrada.")
    else:
        st.dataframe(normalizar_df_para_exibicao(df_fabricas), use_container_width=True)

        st.download_button(
            "Baixar resumo por fábrica CSV",
            df_fabricas.to_csv(index=False, sep=";").encode("ISO-8859-1", errors="replace"),
            "painel_cobertura_fabricas.csv",
            "text/csv",
            key="download_cobertura_fabricas"
        )

    st.divider()

    st.subheader("Detalhamento por família")

    if df_fabricas.empty:
        st.info("Cadastre registros ou processos no Sistema 5 para visualizar o detalhamento.")
    else:
        clientes_opcoes = ["TODOS"] + sorted(df_fabricas["cliente_base"].dropna().astype(str).unique().tolist())
        cliente_filtro = st.selectbox("Cliente", clientes_opcoes, key="cobertura_cliente")

        df_base_filtro = df_fabricas.copy()
        if cliente_filtro != "TODOS":
            df_base_filtro = df_base_filtro[df_base_filtro["cliente_base"].astype(str) == cliente_filtro]

        fabricas_opcoes = ["TODAS"] + sorted(df_base_filtro["fabrica"].dropna().astype(str).unique().tolist())
        fabrica_filtro = st.selectbox("Fábrica", fabricas_opcoes, key="cobertura_fabrica")

        ce_opcoes_base = df_base_filtro.copy()
        if fabrica_filtro != "TODAS":
            ce_opcoes_base = ce_opcoes_base[ce_opcoes_base["fabrica"].astype(str) == fabrica_filtro]

        ce_opcoes = ["TODOS"] + sorted(ce_opcoes_base["ce_bri"].dropna().astype(str).unique().tolist())
        ce_filtro = st.selectbox("CE-BRI", ce_opcoes, key="cobertura_ce_bri")

        df_familias = cobertura_familias_detalhada(
            "" if cliente_filtro == "TODOS" else cliente_filtro,
            "" if fabrica_filtro == "TODAS" else fabrica_filtro,
            "" if ce_filtro == "TODOS" else ce_filtro
        )

        if df_familias.empty:
            st.warning("Nenhuma família encontrada para os filtros selecionados.")
        else:
            st.dataframe(normalizar_df_para_exibicao(df_familias), use_container_width=True)

            st.download_button(
                "Baixar detalhamento por família CSV",
                df_familias.to_csv(index=False, sep=";").encode("ISO-8859-1", errors="replace"),
                "painel_cobertura_familias.csv",
                "text/csv",
                key="download_cobertura_familias"
            )

            st.divider()
            st.subheader("Itens de uma família específica")

            opcoes_familia = []
            for _, linha in df_familias.iterrows():
                label = (
                    f"{linha.get('cliente_base', '')} | "
                    f"{linha.get('fabrica', '')} | "
                    f"{linha.get('ce_bri', '')} | "
                    f"FAM {linha.get('familia', '')} | "
                    f"{linha.get('qtd_itens_sistema5', 0)} itens"
                )
                opcoes_familia.append(label)

            escolha_fam = st.selectbox(
                "Selecione uma família para ver os itens",
                opcoes_familia,
                key="select_cobertura_familia_itens"
            )

            idx_fam = opcoes_familia.index(escolha_fam)
            linha_fam = df_familias.iloc[idx_fam]

            df_itens_fam = cobertura_itens_por_familia(
                linha_fam.get("cliente_base", ""),
                linha_fam.get("fabrica", ""),
                linha_fam.get("ce_bri", ""),
                linha_fam.get("familia", "")
            )

            if df_itens_fam.empty:
                st.info("Essa família não possui itens no Sistema 5.")
            else:
                st.success(f"{len(df_itens_fam)} item(ns) encontrado(s) nesta família.")
                st.dataframe(normalizar_df_para_exibicao(df_itens_fam), use_container_width=True)

                st.download_button(
                    "Baixar itens da família CSV",
                    df_itens_fam.to_csv(index=False, sep=";").encode("ISO-8859-1", errors="replace"),
                    "painel_cobertura_itens_familia.csv",
                    "text/csv",
                    key="download_cobertura_itens_familia"
                )



# ==========================================
# ABA 9 - CORREÇÃO DE CÓDIGOS DE BARRAS
# ==========================================

if _is_active("correcao"):
    st.title("🔧 Correção de Códigos de Barras")

    st.warning(
        "Use esta aba para auditar códigos que podem ter perdido zero à esquerda. "
        "O sistema NÃO corrige tudo sozinho sem confirmação, para evitar alterar códigos válidos por engano."
    )

    st.subheader("Códigos suspeitos no Sistema 5")

    suspeitos_s5 = listar_codigos_suspeitos_sistema5()

    if suspeitos_s5.empty:
        st.success("Nenhum código suspeito encontrado no Sistema 5 ✅")
    else:
        st.warning(f"{len(suspeitos_s5)} código(s) suspeito(s) no Sistema 5.")
        st.dataframe(normalizar_df_para_exibicao(suspeitos_s5), use_container_width=True)

        st.download_button(
            "Baixar suspeitos Sistema 5 CSV",
            suspeitos_s5.to_csv(index=False, sep=";").encode("ISO-8859-1", errors="replace"),
            "codigos_suspeitos_sistema5.csv",
            "text/csv",
            key="download_suspeitos_s5"
        )

        st.divider()
        st.subheader("Corrigir item do Sistema 5")

        opcoes_s5 = []
        for _, linha in suspeitos_s5.iterrows():
            label = (
                f"ID {linha.get('id')} | "
                f"{linha.get('modelo', '')} | "
                f"{linha.get('codigo', '')} | "
                f"{linha.get('arquivo_nome', '')}"
            )
            opcoes_s5.append(label)

        escolha_s5 = st.selectbox(
            "Selecione o item suspeito do Sistema 5",
            opcoes_s5,
            key="select_codigo_suspeito_s5"
        )

        idx_s5 = opcoes_s5.index(escolha_s5)
        linha_s5 = suspeitos_s5.iloc[idx_s5]

        st.code(
            f"Modelo: {linha_s5.get('modelo', '')}\n"
            f"Código atual: {linha_s5.get('codigo', '')}\n"
            f"Família: {linha_s5.get('familia', '')}\n"
            f"Arquivo: {linha_s5.get('arquivo_nome', '')}"
        )

        novo_codigo_s5 = st.text_input(
            "Novo código correto",
            value=str(linha_s5.get("codigo", "")),
            key="novo_codigo_s5"
        )

        col_s5_a, col_s5_b = st.columns(2)

        with col_s5_a:
            if st.button("Salvar código manual no Sistema 5", key="salvar_codigo_manual_s5"):
                ok, mensagem = atualizar_codigo_sistema5_por_id(
                    linha_s5.get("id"),
                    novo_codigo_s5
                )
                if ok:
                    st.success(mensagem)
                else:
                    st.error(mensagem)

        with col_s5_b:
            tamanho_final_s5 = st.selectbox(
                "Completar com zero à esquerda até",
                [13, 14, 12],
                key="tamanho_zero_s5"
            )

            if st.button("Aplicar zero à esquerda no Sistema 5", key="aplicar_zero_s5"):
                ok, mensagem = aplicar_zero_esquerda_sistema5_por_id(
                    linha_s5.get("id"),
                    tamanho_final_s5
                )
                if ok:
                    st.success(mensagem)
                else:
                    st.error(mensagem)

    st.divider()

    st.subheader("Códigos suspeitos nos Certificados Oficiais")

    suspeitos_cert = listar_codigos_suspeitos_certificados()

    if suspeitos_cert.empty:
        st.success("Nenhum código suspeito encontrado nos certificados oficiais ✅")
    else:
        st.warning(f"{len(suspeitos_cert)} código(s) suspeito(s) nos certificados oficiais.")
        st.dataframe(normalizar_df_para_exibicao(suspeitos_cert), use_container_width=True)

        st.download_button(
            "Baixar suspeitos Certificados CSV",
            suspeitos_cert.to_csv(index=False, sep=";").encode("ISO-8859-1", errors="replace"),
            "codigos_suspeitos_certificados.csv",
            "text/csv",
            key="download_suspeitos_certificados"
        )

        st.divider()
        st.subheader("Corrigir item dos Certificados")

        opcoes_cert = []
        for _, linha in suspeitos_cert.iterrows():
            label = (
                f"ID {linha.get('id')} | "
                f"{linha.get('ip_bri', '')} | "
                f"{linha.get('modelo', '')} | "
                f"{linha.get('codigo', '')}"
            )
            opcoes_cert.append(label)

        escolha_cert = st.selectbox(
            "Selecione o item suspeito dos certificados",
            opcoes_cert,
            key="select_codigo_suspeito_cert"
        )

        idx_cert = opcoes_cert.index(escolha_cert)
        linha_cert = suspeitos_cert.iloc[idx_cert]

        st.code(
            f"IP-BRI: {linha_cert.get('ip_bri', '')}\n"
            f"Modelo: {linha_cert.get('modelo', '')}\n"
            f"Código atual: {linha_cert.get('codigo', '')}\n"
            f"Família: {linha_cert.get('familia', '')}"
        )

        novo_codigo_cert = st.text_input(
            "Novo código correto",
            value=str(linha_cert.get("codigo", "")),
            key="novo_codigo_cert"
        )

        col_cert_a, col_cert_b = st.columns(2)

        with col_cert_a:
            if st.button("Salvar código manual nos Certificados", key="salvar_codigo_manual_cert"):
                ok, mensagem = atualizar_codigo_certificado_por_id(
                    linha_cert.get("id"),
                    novo_codigo_cert
                )
                if ok:
                    st.success(mensagem)
                else:
                    st.error(mensagem)

        with col_cert_b:
            tamanho_final_cert = st.selectbox(
                "Completar com zero à esquerda até",
                [13, 14, 12],
                key="tamanho_zero_cert"
            )

            if st.button("Aplicar zero à esquerda nos Certificados", key="aplicar_zero_cert"):
                ok, mensagem = aplicar_zero_esquerda_certificado_por_id(
                    linha_cert.get("id"),
                    tamanho_final_cert
                )
                if ok:
                    st.success(mensagem)
                else:
                    st.error(mensagem)


# ==========================================
# ABA QUALIDADE DAS DESCRIÇÕES
# ==========================================

if _is_active("qualidade_desc"):
    st.title("🔎 Qualidade das Descrições")
    st.caption(
        "Confere a **ordem** das descrições (campo `nome`) do Sistema 5: "
        "**PRODUZIDO POR → MEDIDAS → MECANISMO → INDICATIVO → RESTRITIVO / SEM RESTRIÇÃO**, "
        "com VARIADOS / SORTIDOS depois de PRODUZIDO POR. Aponta o que está fora de ordem ou faltando. Não altera nada no banco."
    )

    import re as _re_qd

    # ---- Filtros ----
    _qd_col1, _qd_col2, _qd_col3 = st.columns(3)
    with _qd_col1:
        try:
            _qd_clientes = ['— todos —'] + sorted([
                r[0] for r in conn.execute(
                    "SELECT DISTINCT UPPER(TRIM(cliente_base)) FROM sistema5_itens "
                    "WHERE cliente_base IS NOT NULL AND TRIM(cliente_base)!='' "
                    "ORDER BY 1").fetchall()
            ])
        except Exception:
            _qd_clientes = ['— todos —']
        _qd_cli = st.selectbox("Cliente", _qd_clientes, key="qd_cliente")
    with _qd_col2:
        try:
            _qd_fams_raw = conn.execute(
                "SELECT DISTINCT familia FROM sistema5_itens "
                "WHERE familia IS NOT NULL AND TRIM(familia)!='' ORDER BY familia"
            ).fetchall()
            _qd_familias = ['— todas —'] + [r[0] for r in _qd_fams_raw]
        except Exception:
            _qd_familias = ['— todas —']
        _qd_fam = st.selectbox("Família", _qd_familias, key="qd_familia")
    with _qd_col3:
        _qd_limite = st.number_input("Máx. registros a verificar", 500, 50000, 10000, 500,
                                     key="qd_limite")

    if st.button("🔍 Verificar agora", key="qd_btn_verificar", type="primary"):
        _qd_where = "WHERE nome IS NOT NULL AND TRIM(nome) != ''"
        if _qd_cli != '— todos —':
            _qd_where += f" AND UPPER(TRIM(cliente_base)) = '{_qd_cli}'"
        if _qd_fam != '— todas —':
            _qd_where += f" AND familia = '{_qd_fam.replace(chr(39), chr(39)*2)}'"

        with st.spinner("Carregando descrições..."):
            try:
                _df_qd = pd.read_sql_query(
                    f"SELECT id, modelo, nome, familia, fabrica, cliente_base "
                    f"FROM sistema5_itens {_qd_where} "
                    f"LIMIT {int(_qd_limite)}",
                    conn
                )
            except Exception as _eq:
                st.error(f"Erro ao consultar banco: {_eq}")
                _df_qd = pd.DataFrame()

        if _df_qd.empty:
            st.info("Nenhum registro encontrado com os filtros selecionados.")
        else:
            st.info(f"Verificando {len(_df_qd):,} descrições...")

            # ---- Regras de verificação ----
            # Retorna True se a descrição tem erro nessa regra
            def _pos(texto, palavra):
                """Posição da palavra no texto (0 = não encontrada)."""
                idx = texto.upper().find(palavra.upper())
                return idx if idx >= 0 else None

            _erros_qd = []

            for _, _r in _df_qd.iterrows():
                _nome = str(_r.get('nome') or '')
                _nu = _nome.upper()
                _erros_item = []

                _p_prod  = _pos(_nu, 'PRODUZIDO')
                _p_med   = _pos(_nu, 'MEDIDAS')
                _p_mec   = _pos(_nu, 'MECANISMO')
                _p_ind   = _pos(_nu, 'INDICATIVO')
                _p_var   = _pos(_nu, 'VARIADOS')
                _p_sort  = _pos(_nu, 'SORTIDO')   # captura SORTIDO e SORTIDOS
                _p_rest  = _pos(_nu, 'RESTRITIVO')
                _p_semr  = _pos(_nu, 'SEM RESTRIÇÃO')

                # 1) VARIADOS depois de PRODUZIDO (errado)
                if _p_var is not None and _p_prod is not None and _p_var > _p_prod:
                    _erros_item.append("VARIADOS depois de PRODUZIDO POR")

                # 2) SORTIDO(S) depois de PRODUZIDO (errado)
                if _p_sort is not None and _p_prod is not None and _p_sort > _p_prod:
                    _erros_item.append("SORTIDO(S) depois de PRODUZIDO POR")

                # 3) MEDIDAS antes de PRODUZIDO (errado)
                if _p_med is not None and _p_prod is not None and _p_med < _p_prod:
                    _erros_item.append("MEDIDAS antes de PRODUZIDO POR")

                # 4) MECANISMO antes de MEDIDAS (errado)
                if _p_mec is not None and _p_med is not None and _p_mec < _p_med:
                    _erros_item.append("MECANISMO antes de MEDIDAS")

                # 5) INDICATIVO antes de MECANISMO (errado)
                if _p_ind is not None and _p_mec is not None and _p_ind < _p_mec:
                    _erros_item.append("INDICATIVO antes de MECANISMO")

                # 6) Sem PRODUZIDO
                if _p_prod is None:
                    _erros_item.append("Sem PRODUZIDO POR")

                # 7) Sem MEDIDAS
                if _p_med is None:
                    _erros_item.append("Sem MEDIDAS")

                # 8) Sem MECANISMO
                if _p_mec is None:
                    _erros_item.append("Sem MECANISMO")

                # 9) Sem INDICATIVO
                if _p_ind is None:
                    _erros_item.append("Sem INDICATIVO")

                # 10) Sem RESTRITIVO nem SEM RESTRIÇÃO
                if _p_rest is None and _p_semr is None:
                    _erros_item.append("Sem RESTRITIVO/SEM RESTRIÇÃO")

                if _erros_item:
                    _erros_qd.append({
                        'Modelo': _r.get('modelo', ''),
                        'Família': _r.get('familia', ''),
                        'Fábrica': _r.get('fabrica', ''),
                        'Cliente': _r.get('cliente_base', ''),
                        'Erros': ' | '.join(_erros_item),
                        'Descrição': _nome,
                    })

            if not _erros_qd:
                st.success(f"✅ Nenhum erro de ordem encontrado nos {len(_df_qd):,} registros verificados!")
            else:
                _df_err = pd.DataFrame(_erros_qd)
                st.error(f"⚠️ **{len(_df_err):,} descrições com problemas** em {len(_df_qd):,} verificadas "
                         f"({100*len(_df_err)/len(_df_qd):.1f}%)")

                # Resumo por tipo de erro
                st.subheader("Resumo por tipo de erro")
                _contagem_erros = {}
                for _e in _erros_qd:
                    for _tp in _e['Erros'].split(' | '):
                        _contagem_erros[_tp] = _contagem_erros.get(_tp, 0) + 1
                _df_res = pd.DataFrame(
                    sorted(_contagem_erros.items(), key=lambda x: -x[1]),
                    columns=['Tipo de erro', 'Qtd']
                )
                st.dataframe(_df_res, use_container_width=True, hide_index=True)

                # Filtro por tipo de erro
                st.subheader("Detalhamento")
                _tipos_disp = ['— todos —'] + list(_df_res['Tipo de erro'])
                _qd_filtro_err = st.selectbox("Filtrar por tipo de erro", _tipos_disp,
                                              key="qd_filtro_err")
                if _qd_filtro_err != '— todos —':
                    _df_show = _df_err[_df_err['Erros'].str.contains(
                        _re_qd.escape(_qd_filtro_err), case=False, na=False)]
                else:
                    _df_show = _df_err

                st.dataframe(_df_show[['Modelo','Cliente','Família','Erros','Descrição']],
                             use_container_width=True, hide_index=True)

                # Download
                _buf_qd = __import__('io').BytesIO()
                with pd.ExcelWriter(_buf_qd, engine='openpyxl') as _wqd:
                    _df_err.to_excel(_wqd, index=False, sheet_name='Erros')
                    _df_res.to_excel(_wqd, index=False, sheet_name='Resumo')
                _buf_qd.seek(0)
                st.download_button(
                    "⬇️ Baixar relatório (.xlsx)", data=_buf_qd,
                    file_name="qualidade_descricoes.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="qd_download"
                )


# ==========================================
# ABA CONFERÊNCIA DE ETIQUETAS
# ==========================================

if _is_active("etiquetas") or _is_active("etiquetas_lote"):
    def _conferencia_core(excel_etiqueta, word_etiqueta, debug_manual, modo_lote=False,
                          itens_excel_pre=None, gerar_corrigido=False):
        """Conferência de UM Word contra o Excel — usada pela aba Etiquetas e pela aba Etiquetas em Lote.
        modo_lote=True: não desenha a tela de resultados, devolve um dict com os resultados.
        excel_etiqueta pode ser um arquivo ou uma lista de arquivos."""
        import hashlib as _hl_k
        _ksuf = _hl_k.md5(str(getattr(word_etiqueta, "name", "")).encode()).hexdigest()[:8] if modo_lote else ""
        try:
            import re as _re
            try:
                from docx import Document as _Document
            except ImportError:
                st.error(
                    "⛔ Biblioteca **python-docx** não está instalada.\n\n"
                    "Execute no terminal e reinicie o app:\n"
                    "```\npip install python-docx\n```"
                )
                st.stop()
            from lxml import etree as _ET
            from openpyxl import load_workbook as _lwb

            _ns = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}

            def _remover_desenhos_do_xlsx(_bytes_xlsx):
                """Remove os desenhos/imagens incorporados (xl/drawings/* e as
                imagens que eles referenciam) de dentro do .xlsx, ANTES de abrir
                com openpyxl. Bug conhecido: algumas imagens coladas em células
                (fotos de produto, comum em planilhas de packing list) têm um
                efeito/preenchimento no XML do desenho que o openpyxl não aceita
                (ValueError 'Min value is -1000000' ao processar
                SpreadsheetDrawing) — e isso quebra a leitura da planilha
                INTEIRA, mesmo só precisando dos valores das células. Não
                depende de qual extensão de imagem é (aqui eram .png/.jpeg, não
                os formatos que o _limpar_excel_imagens já tratava). Não afeta
                cor de preenchimento de CÉLULA (fica em xl/styles.xml, parte
                totalmente separada do arquivo — a detecção do cabeçalho por
                cor continua funcionando normalmente)."""
                import zipfile as _zfX, re as _reX
                from io import BytesIO as _BioX

                try:
                    with _zfX.ZipFile(_BioX(_bytes_xlsx)) as _zin:
                        _nomes = _zin.namelist()
                        if not any(n.startswith("xl/drawings/") for n in _nomes):
                            return _bytes_xlsx  # nada a remover, evita reescrever à toa

                        _saida = _BioX()
                        with _zfX.ZipFile(_saida, "w", _zfX.ZIP_DEFLATED) as _zout:
                            for _item in _zin.infolist():
                                _nome = _item.filename
                                if _nome.startswith("xl/drawings/") or _nome.startswith("xl/media/"):
                                    continue
                                _dados = _zin.read(_nome)
                                if _nome.startswith("xl/worksheets/sheet") and _nome.endswith(".xml"):
                                    _dados = _reX.sub(rb'<drawing[^>]*/>', b'', _dados)
                                elif _nome.startswith("xl/worksheets/_rels/") and _nome.endswith(".rels"):
                                    _dados = _reX.sub(
                                        rb'<Relationship[^>]*Type="[^"]*?/drawing"[^>]*/>', b'', _dados
                                    )
                                elif _nome == "[Content_Types].xml":
                                    _dados = _reX.sub(rb'<Override[^>]*PartName="/xl/drawings/[^"]*"[^>]*/>', b'', _dados)
                                    _dados = _reX.sub(rb'<Override[^>]*PartName="/xl/media/[^"]*"[^>]*/>', b'', _dados)
                                _zout.writestr(_item, _dados)
                        return _saida.getvalue()
                except Exception:
                    return _bytes_xlsx  # qualquer problema aqui -> segue com o original

            # ---- Parser do Excel ----
            def _abrir_xls_via_xlrd(file, erro_original):
                """Lê .xls legado direto com xlrd (sem LibreOffice) e devolve um
                workbook openpyxl em memória, compatível com o resto do código.
                Não lê cor de célula (xlrd não expõe isso de forma simples), então
                a detecção de cabeçalho cai pro método de texto 'REFERENCIA'."""
                try:
                    import xlrd as _xlrd
                except ImportError:
                    return None
                try:
                    from openpyxl import Workbook as _WB
                    file.seek(0)
                    _dados = file.read()
                    file.seek(0)
                    _wbx = _xlrd.open_workbook(file_contents=_dados)
                    _wsx = _wbx.sheet_by_index(0)
                    _wb_novo = _WB()
                    _ws_novo = _wb_novo.active
                    for _r in range(_wsx.nrows):
                        for _c in range(_wsx.ncols):
                            _val = _wsx.cell_value(_r, _c)
                            if _val != "":
                                _ws_novo.cell(row=_r+1, column=_c+1, value=_val)
                    return _wb_novo
                except Exception:
                    return None

            def _abrir_excel_com_fallback_libreoffice(file, erro_original):
                """Se o Excel não abrir com openpyxl (comum em .xls legado/binário),
                tenta primeiro ler com xlrd (rápido, sem LibreOffice); se não der,
                converte pra .xlsx via LibreOffice e tenta de novo."""
                # 1) Tenta xlrd (não depende do LibreOffice, evita o código 81)
                _wb_xlrd = _abrir_xls_via_xlrd(file, erro_original)
                if _wb_xlrd is not None:
                    if debug_manual:
                        st.caption("🔎 Excel .xls lido direto com xlrd (sem LibreOffice).")
                    return _wb_xlrd

                # 2) Fallback: converte via LibreOffice (com env isolado + nolockcheck)
                if not _soffice_path or _soffice_path == "soffice":
                    raise erro_original

                import tempfile as _tmpX
                import subprocess as _spX
                import os as _osX

                _dir_temp = _tmpX.mkdtemp(prefix="xls_conv_")
                try:
                    _nome_original = getattr(file, "name", "arquivo.xls")
                    _ext_original = _nome_original.rsplit(".", 1)[-1].lower() if "." in _nome_original else "xls"
                    _caminho_entrada = _osX.path.join(_dir_temp, f"entrada.{_ext_original}")

                    file.seek(0)
                    with open(_caminho_entrada, "wb") as _f:
                        _f.write(file.read())
                    file.seek(0)

                    _profile_dir = _tmpX.mkdtemp(prefix="lo_profile_xls_")
                    _profile_uri = _montar_uri_perfil(_profile_dir)

                    _env_xls = dict(_osX.environ)
                    _env_xls["HOME"] = _dir_temp
                    _env_xls["TMPDIR"] = _dir_temp
                    _env_xls["TMP"] = _dir_temp
                    _env_xls["TEMP"] = _dir_temp

                    _spX.run(
                        [_soffice_path, "--headless", "--norestore", "--invisible", "--nologo",
                         "--nofirststartwizard", "--nodefault", "--nolockcheck",
                         f"-env:UserInstallation={_profile_uri}",
                         "--convert-to", "xlsx",
                         _caminho_entrada, "--outdir", _dir_temp],
                        capture_output=True, timeout=180, env=_env_xls
                    )

                    _caminho_saida = _osX.path.join(_dir_temp, "entrada.xlsx")
                    if not _osX.path.exists(_caminho_saida):
                        raise erro_original

                    if debug_manual:
                        st.caption("🔎 Excel convertido de .xls (legado) para .xlsx via LibreOffice antes de abrir.")

                    return _lwb(_caminho_saida, data_only=True)
                finally:
                    import shutil as _shX
                    _shX.rmtree(_dir_temp, ignore_errors=True)

            def _parse_excel_order(file):
                # Remove desenhos/imagens ANTES de tentar abrir — proativo, não
                # só em resposta a exceção, porque planilhas de packing list
                # costumam ter fotos de produto coladas nas células, e é isso
                # que quebra o openpyxl (ver _remover_desenhos_do_xlsx). Não
                # precisamos das imagens aqui, só dos valores das células.
                try:
                    file.seek(0)
                    _bytes_sem_desenhos = _remover_desenhos_do_xlsx(file.read())
                    file.seek(0)
                except Exception:
                    _bytes_sem_desenhos = None

                try:
                    if _bytes_sem_desenhos is not None:
                        import io as _io_order
                        wb = _lwb(_io_order.BytesIO(_bytes_sem_desenhos), data_only=True)
                    else:
                        wb = _lwb(file, data_only=True)
                except Exception as _e_wb:
                    try:
                        file.seek(0)
                    except Exception:
                        pass
                    wb = _abrir_excel_com_fallback_libreoffice(file, _e_wb)
                ws = wb.active
                rows = list(ws.iter_rows(values_only=True))
                if not rows:
                    return {}

                # Procura a linha real do cabeçalho. Método principal: cor de
                # preenchimento azul que a fábrica usa nessas planilhas de fatura
                # pra marcar o cabeçalho (dados vêm em amarelo #FFFF00).
                # Aceita os dois azuis mais comuns: #00CCFF (neon) e #00B0F0 (celeste).
                # Fallback: procura o texto "REFERENCIA" caso a cor não seja encontrada.
                _CORES_CABECALHO = ("00CCFF", "00B0F0")
                _idx_cabecalho = None

                # Percorre todas as linhas azuis (podem ser 2: uma de info, outra com REFERENCIA)
                # e fica com a última que contenha "REFERENCIA" entre seus valores.
                # Isso suporta tanto o formato antigo (1 linha azul) quanto planilhas com
                # cabeçalho duplo (linha de metadados em azul + linha real com REFERENCIA).
                try:
                    _ultimo_azul_com_ref = None
                    _ultimo_azul_sem_ref = None
                    for _i, _linha_celulas in enumerate(ws.iter_rows(min_row=1, max_row=min(30, ws.max_row))):
                        _tem_azul = any(
                            (c in str(getattr(getattr(cel.fill, "fgColor", None), "rgb", "") or "").upper())
                            for cel in _linha_celulas
                            for c in _CORES_CABECALHO
                        )
                        if _tem_azul:
                            _vals_linha = [str(cel.value).strip().upper() if cel.value else "" for cel in _linha_celulas]
                            if any("REFERENCIA" in v for v in _vals_linha):
                                _ultimo_azul_com_ref = _i
                            else:
                                _ultimo_azul_sem_ref = _i
                    _idx_cabecalho = _ultimo_azul_com_ref if _ultimo_azul_com_ref is not None else _ultimo_azul_sem_ref
                except Exception:
                    _idx_cabecalho = None

                if debug_manual and _idx_cabecalho is not None:
                    st.caption(f"🔎 Cabeçalho do Excel encontrado pela cor azul na linha {_idx_cabecalho + 1}.")

                # Fallback por texto, caso a cor não seja encontrada
                if _idx_cabecalho is None:
                    for _i, _row in enumerate(rows[:30]):
                        _valores_linha = [str(v).strip().upper() if v else "" for v in _row]
                        if any(v == "REFERENCIA" or v.startswith("REFERENCIA") for v in _valores_linha):
                            _idx_cabecalho = _i
                            if debug_manual:
                                st.caption(f"🔎 Cabeçalho do Excel encontrado por texto (REFERENCIA) na linha {_i + 1} — cor azul não encontrada.")
                            break

                if _idx_cabecalho is None:
                    if debug_manual:
                        st.warning("⚠️ Não encontrei o cabeçalho nem pela cor azul nem pelo texto 'REFERENCIA' nas primeiras 30 linhas do Excel.")
                    return {}

                headers = [str(h).strip().upper() if h else "" for h in rows[_idx_cabecalho]]

                def col(row, name):
                    try:
                        i = next(i for i, h in enumerate(headers) if name in h)
                        v = row[i]
                        return str(v).strip() if v else ""
                    except StopIteration:
                        return ""

                itens = {}
                for row in rows[_idx_cabecalho + 1:]:
                    ref = col(row, "REFERENCIA")
                    if not ref or ref.upper() == "REFERENCIA":
                        continue
                    itens[ref] = {
                        'referencia': ref,
                        'marca':      col(row, "MARCA"),
                        'codigo':     col(row, "CÓDIGO DE BARRAS").replace(" ", ""),
                        'nome':       col(row, "NOME"),
                        'fabrica':    col(row, "FABRICA"),
                        'familia':    col(row, "FAMILIA"),
                        'registro':   col(row, "REGISTRO"),
                        'quantidade': col(row, "QUANTIDADE") or col(row, "PEÇAS") or col(row, "PECAS") or col(row, "QTD"),
                        'lote':       col(row, "LOTE"),
                    }
                return itens

            # ---- Localizar executável do LibreOffice (soffice) ----
            _soffice_path = _localizar_soffice()
            if debug_manual:
                st.caption(f"🔎 Executável do LibreOffice localizado em: {_soffice_path}")
                if _soffice_path == "soffice":
                    st.warning("⚠️ Não encontrei o soffice nos caminhos padrão. Verifique se o LibreOffice está instalado.")

            # ---- Localizar executável do Tesseract OCR ----
            def _localizar_tesseract():
                import shutil as _sh1
                import os as _os1
                try:
                    _pasta_app = _os1.path.dirname(_os1.path.abspath(__file__))
                except Exception:
                    _pasta_app = ""

                candidatos = [
                    _sh1.which("tesseract"),
                    _sh1.which("tesseract.exe"),
                    # Pasta ao lado do app.py -> torna o pacote portátil
                    _os1.path.join(_pasta_app, "Tesseract-OCR", "tesseract.exe"),
                    _os1.path.expandvars(r"%LOCALAPPDATA%\Programs\Tesseract-OCR\tesseract.exe"),
                    r"C:\Program Files\Tesseract-OCR\tesseract.exe",
                    r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
                ]
                for c in candidatos:
                    if c and _os1.path.exists(c):
                        return c
                return None

            _tesseract_path = _localizar_tesseract()
            _ocr_disponivel = False
            if _tesseract_path:
                try:
                    import pytesseract as _pytess
                    _pytess.pytesseract.tesseract_cmd = _tesseract_path
                    _ocr_disponivel = True
                except ImportError:
                    _ocr_disponivel = False
            if debug_manual:
                if _tesseract_path:
                    st.caption(f"🔎 Tesseract OCR localizado em: {_tesseract_path} | pytesseract disponível: {_ocr_disponivel}")
                else:
                    st.warning("⚠️ Não encontrei o tesseract.exe. OCR do registro ficará desativado (regex em texto ainda será tentado).")

            # ---- Parser do Word (etiquetas) ----
            word_etiqueta.seek(0)
            _docx_bytes_global = word_etiqueta.read()
            word_etiqueta.seek(0)

            # ---- OTIMIZAÇÃO 1: converter TODOS os EMFs em UMA única chamada do LibreOffice ----
            # (em vez de abrir um processo novo do soffice pra cada etiqueta, o que é o maior custo)
            def _converter_emfs_em_lote(_docx_bytes, _soffice_exe):
                import zipfile as _zfL
                import tempfile as _tmpL
                import os as _osL
                import subprocess as _spL
                from io import BytesIO as _BioL

                _cache = {}
                if not _soffice_exe or _soffice_exe == "soffice":
                    return _cache

                _lote_dir = _tmpL.mkdtemp(prefix="emf_lote_")
                _mapa_arquivo_para_tgt = {}
                _diag_lote = {"erro": None, "retcode": None, "stderr": "", "soffice": _soffice_exe, "n_emf": 0, "n_png": 0}

                try:
                    with _zfL.ZipFile(_BioL(_docx_bytes)) as _zz:
                        _emf_tgts = [n[5:] for n in _zz.namelist() if n.startswith("word/media/") and n.lower().endswith(".emf")]
                        if not _emf_tgts:
                            return _cache

                        for _i, _tgt in enumerate(_emf_tgts):
                            _dados = _zz.read(f"word/{_tgt}")
                            _nome_local = f"item_{_i}.emf"
                            _caminho_local = _osL.path.join(_lote_dir, _nome_local)
                            with open(_caminho_local, "wb") as _f:
                                _f.write(_dados)
                            _mapa_arquivo_para_tgt[_nome_local] = _tgt

                    _diag_lote["n_emf"] = len(_mapa_arquivo_para_tgt)
                    _profile_dir = _tmpL.mkdtemp(prefix="lo_profile_lote_")
                    _profile_uri = _montar_uri_perfil(_profile_dir)

                    _arquivos_emf = [_osL.path.join(_lote_dir, n) for n in _mapa_arquivo_para_tgt]

                    # Ambiente isolado + --nolockcheck: evita o erro código 81 do LibreOffice
                    # (mesma correção aplicada na conversão do selo).
                    _env_lote = dict(_osL.environ)
                    _env_lote["HOME"] = _lote_dir
                    _env_lote["TMPDIR"] = _lote_dir
                    _env_lote["TMP"] = _lote_dir
                    _env_lote["TEMP"] = _lote_dir

                    _res_lote = _spL.run(
                        [_soffice_exe, "--headless", "--norestore", "--invisible", "--nologo",
                         "--nofirststartwizard", "--nodefault", "--nolockcheck",
                         f"-env:UserInstallation={_profile_uri}",
                         "--convert-to", "png",
                         *_arquivos_emf, "--outdir", _lote_dir],
                        capture_output=True, timeout=180, env=_env_lote
                    )
                    _diag_lote["retcode"] = _res_lote.returncode
                    _diag_lote["stderr"] = (_res_lote.stderr.decode('utf-8','ignore')[:300] if _res_lote.stderr else "")

                    for _nome_local, _tgt in _mapa_arquivo_para_tgt.items():
                        _png_path = _osL.path.join(_lote_dir, _nome_local.replace(".emf", ".png"))
                        if _osL.path.exists(_png_path):
                            with open(_png_path, "rb") as _f:
                                _cache[_tgt] = _f.read()
                    _diag_lote["n_png"] = len(_cache)

                    import shutil as _shL
                    _shL.rmtree(_profile_dir, ignore_errors=True)
                except Exception as _e_lote:
                    _diag_lote["erro"] = f"{type(_e_lote).__name__}: {_e_lote}"
                finally:
                    import shutil as _shL2
                    _shL2.rmtree(_lote_dir, ignore_errors=True)

                _cache["__diag__"] = _diag_lote
                return _cache

            def _converter_emfs_individual(_docx_bytes, _soffice_exe, _progress=None):
                """Fallback: converte as EMFs em blocos pequenos (5 por vez), cada bloco
                com processo e perfil isolados. Mais lento que o lote único, mas contorna
                o código 81 do LibreOffice (conflito de instância) que acontece em alguns PCs."""
                import zipfile as _zfI, tempfile as _tmpI, os as _osI
                import subprocess as _spI, glob as _globI, uuid as _uuidI
                from io import BytesIO as _BioI

                _cache = {}
                if not _soffice_exe or _soffice_exe == "soffice":
                    return _cache

                with _zfI.ZipFile(_BioI(_docx_bytes)) as _zz:
                    _emf_tgts = [n[5:] for n in _zz.namelist()
                                 if n.startswith("word/media/") and n.lower().endswith(".emf")]
                    _dados_por_tgt = {_t: _zz.read(f"word/{_t}") for _t in _emf_tgts}

                _total = len(_emf_tgts)
                _BLOCO = 5
                _feitos = 0
                for _ini in range(0, _total, _BLOCO):
                    _bloco = _emf_tgts[_ini:_ini + _BLOCO]
                    _base = _osI.path.join(_tmpI.gettempdir(),
                                           f"emf_ind_{_osI.getpid()}_{_uuidI.uuid4().hex}")
                    _osI.makedirs(_base, exist_ok=True)
                    _mapa = {}
                    for _j, _tgt in enumerate(_bloco):
                        _nl = f"bc_{_j}.emf"
                        with open(_osI.path.join(_base, _nl), "wb") as _f:
                            _f.write(_dados_por_tgt[_tgt])
                        _mapa[_nl] = _tgt
                    _perfil = _montar_uri_perfil(_osI.path.join(_base, "prof"))
                    _env = dict(_osI.environ)
                    _env["HOME"] = _base; _env["TMPDIR"] = _base
                    _env["TMP"] = _base; _env["TEMP"] = _base
                    try:
                        _spI.run(
                            [_soffice_exe, "--headless", "--norestore", "--invisible", "--nologo",
                             "--nofirststartwizard", "--nodefault", "--nolockcheck",
                             f"-env:UserInstallation={_perfil}",
                             "--convert-to", "png",
                             *[_osI.path.join(_base, n) for n in _mapa],
                             "--outdir", _base],
                            capture_output=True, timeout=90, env=_env
                        )
                        for _nl, _tgt in _mapa.items():
                            _pp = _osI.path.join(_base, _nl.replace(".emf", ".png"))
                            if _osI.path.exists(_pp):
                                with open(_pp, "rb") as _f:
                                    _cache[_tgt] = _f.read()
                    except Exception:
                        pass
                    finally:
                        import shutil as _shI
                        _shI.rmtree(_base, ignore_errors=True)
                    _feitos += len(_bloco)
                    if _progress:
                        _progress(_feitos, _total)
                return _cache

            def _converter_emfs_via_listener(_docx_bytes, _soffice_exe, _log_conf=None):
                """MÉTODO PRINCIPAL: converte todos os códigos de barras (EMF) do
                Word usando o listener persistente do LibreOffice — sem abrir
                uma instância nova pra cada um, o que evita o código 81. Retorna
                o mesmo formato que os métodos antigos: {arquivo_media: bytes_png}.
                _log_conf: lista opcional que recebe o log detalhado passo a passo
                de cada conversão (pra auditoria completa do que aconteceu)."""
                import zipfile as _zfU, tempfile as _tmpU, os as _osU
                from io import BytesIO as _BioU

                _cache = {}
                _suporte = _verificar_suporte_uno(_soffice_exe)
                if _log_conf is not None:
                    _log_conf.append(f"Suporte UNO: {_suporte}")
                if not _suporte["suportado"]:
                    return None  # sinaliza pra quem chamou tentar outro método

                if not _iniciar_listener_libreoffice(_soffice_exe):
                    if _log_conf is not None:
                        _log_conf.append("Falha ao iniciar o listener persistente.")
                    return None

                with _zfU.ZipFile(_BioU(_docx_bytes)) as _zz:
                    _emf_tgts = [n[5:] for n in _zz.namelist()
                                 if n.startswith("word/media/") and n.lower().endswith(".emf")]
                    _dados_por_tgt = {_t: _zz.read(f"word/{_t}") for _t in _emf_tgts}

                if _log_conf is not None:
                    _log_conf.append(f"Total de códigos de barras (EMF) a converter: {len(_dados_por_tgt)}")

                _base = _tmpU.mkdtemp(prefix="emf_uno_")
                try:
                    _caminhos = {}
                    for _tgt, _dados in _dados_por_tgt.items():
                        _nome_seguro = _tgt.replace("/", "_")
                        _emf_path = _osU.path.join(_base, _nome_seguro)
                        _png_path = _osU.path.join(_base, _nome_seguro + ".png")
                        with open(_emf_path, "wb") as _f:
                            _f.write(_dados)
                        _caminhos[_tgt] = (_emf_path, _png_path)

                    # OTIMIZAÇÃO: converte em BLOCOS (não tudo de uma vez, não um
                    # a um) numa mesma ponte UNO por bloco — reduz drasticamente
                    # as reconexões (era isso que dominava o tempo em lotes
                    # grandes: uma lista com ~200 códigos de barras pagava ~200
                    # reconexões, uma por arquivo) SEM depender de um processo
                    # gigante único: se um EMF travar, só o bloco dele (até
                    # _TAMANHO_BLOCO arquivos) espera o timeout, os demais blocos
                    # nem são afetados — mesma tolerância a falha de antes, só
                    # que ~25x menos reconexões.
                    _TAMANHO_BLOCO = 25
                    _tgts_ordenados = list(_caminhos.keys())
                    _faltando = dict(_dados_por_tgt)  # tgt -> dados, vai sendo reduzido
                    for _ini in range(0, len(_tgts_ordenados), _TAMANHO_BLOCO):
                        _bloco_tgts = _tgts_ordenados[_ini:_ini + _TAMANHO_BLOCO]
                        _jobs_bloco = [(_caminhos[_t][0], _caminhos[_t][1], "draw_png_Export") for _t in _bloco_tgts]
                        if _log_conf is not None:
                            _log_conf.append(f"Bloco {_ini // _TAMANHO_BLOCO + 1}: {len(_jobs_bloco)} arquivo(s)")
                        _resultado_bloco = _converter_lote_via_uno_listener(_jobs_bloco, _soffice_exe, _log=_log_conf)

                        if _resultado_bloco is not None:
                            for _tgt in _bloco_tgts:
                                _emf_path, _png_path = _caminhos[_tgt]
                                _ok, _erro = _resultado_bloco.get(_emf_path, (False, "sem resultado no bloco"))
                                if _ok and _osU.path.exists(_png_path):
                                    with open(_png_path, "rb") as _f:
                                        _cache[_tgt] = _f.read()
                                    _faltando.pop(_tgt, None)
                                elif _log_conf is not None:
                                    _log_conf.append(f"⚠️ {_tgt} não saiu no bloco ({_erro}) — tentando individualmente")
                        elif _log_conf is not None:
                            _log_conf.append(f"Bloco {_ini // _TAMANHO_BLOCO + 1} falhou por completo — caindo pro método arquivo-a-arquivo pra esse bloco.")

                    # Método de reserva: qualquer arquivo que não saiu no lote
                    # (ou o lote inteiro falhou) é convertido individualmente,
                    # exatamente como funcionava antes desta otimização.
                    for _tgt, _dados in _faltando.items():
                        _emf_path, _png_path = _caminhos[_tgt]
                        if _log_conf is not None:
                            _log_conf.append(f"--- Convertendo (individual) {_tgt} ---")
                        _ok, _erro = _converter_via_uno_listener(_emf_path, _png_path, "draw_png_Export", _soffice_exe, _log=_log_conf)
                        if _ok and _osU.path.exists(_png_path):
                            with open(_png_path, "rb") as _f:
                                _cache[_tgt] = _f.read()
                        elif _log_conf is not None:
                            _log_conf.append(f"❌ {_tgt} NÃO convertido: {_erro}")
                finally:
                    import shutil as _shU
                    _shU.rmtree(_base, ignore_errors=True)

                return _cache

            # Limpa qualquer LibreOffice pendurado antes de começar (garante início
            # limpo, evita código 81 causado por resquício de execução anterior) e
            # limpa de novo ao final (não deixa nada pra próxima conferência/geração).
            # MÉTODO PRINCIPAL: usa o listener persistente (uma instância sempre
            # aberta, sem abrir/fechar repetidamente — evita o código 81 na raiz).
            _log_conferencia = []
            with st.spinner("Convertendo códigos de barras..."):
                _emf_png_cache = _converter_emfs_via_listener(_docx_bytes_global, _soffice_path, _log_conf=_log_conferencia)

            if _emf_png_cache is not None:
                _n_convertidos = len(_emf_png_cache)
                _diag = None
                if debug_manual:
                    st.caption(f"🔎 Convertido via listener persistente: {_n_convertidos} código(s) de barras.")
            else:
                # Listener não disponível nesta instalação — cai pro método antigo
                if debug_manual:
                    st.caption("🔎 Listener persistente indisponível — usando método antigo (abre uma instância por conversão).")
                with _TarefaLibreOfficeLimpa():
                    with st.spinner("Convertendo códigos de barras (lote único)..."):
                        _emf_png_cache = _converter_emfs_em_lote(_docx_bytes_global, _soffice_path)

                    # Extrai o diagnóstico (e remove do cache pra não atrapalhar)
                    _diag = _emf_png_cache.pop("__diag__", None)
                    _n_convertidos = len(_emf_png_cache)

                    # FALLBACK: se o lote único falhou (0 convertidos ou código 81),
                    # tenta a conversão individual em blocos pequenos.
                    if _diag and _diag.get("n_emf", 0) > 0 and _n_convertidos == 0 and _soffice_path and _soffice_path != "soffice":
                        _barra = st.progress(0.0, text="O lote único falhou. Convertendo um a um (mais lento, porém confiável)...")
                        def _upd(feito, total):
                            _barra.progress(min(feito/total, 1.0), text=f"Convertendo códigos de barras: {feito}/{total}")
                        _emf_png_cache = _converter_emfs_individual(_docx_bytes_global, _soffice_path, _progress=_upd)
                        _barra.empty()
                        _n_convertidos = len(_emf_png_cache)
                        if _n_convertidos > 0:
                            st.success(f"✅ Conversão individual funcionou: {_n_convertidos} códigos de barras convertidos.")

            # (mensagem de debug já mostrada acima, em cada ramo — listener ou fallback)

            # Se converteu ZERO (ou o soffice não foi achado), avisa com o motivo real
            if _diag and _diag.get("n_emf", 0) > 0 and _n_convertidos == 0:
                _msg = "⚠️ **Nenhum código de barras pôde ser convertido.** "
                if not _soffice_path or _soffice_path == "soffice":
                    _msg += "O LibreOffice não foi encontrado no PC. Verifique se está instalado em C:\\LibreOfficePortable."
                elif _diag.get("erro"):
                    _msg += f"Erro: {_diag['erro']}"
                elif _diag.get("retcode") == 81:
                    _msg += (f"O LibreOffice retornou código 81 (conflito de instância). "
                             f"Feche TODAS as janelas do LibreOffice e recarregue a página. "
                             f"Executável usado: {_diag.get('soffice')}")
                else:
                    _msg += (f"LibreOffice usado: {_diag.get('soffice')} | "
                             f"código de saída={_diag.get('retcode')} | "
                             f"EMFs={_diag.get('n_emf')} PNGs gerados={_diag.get('n_png')} | "
                             f"stderr='{_diag.get('stderr','')}'")
                st.error(_msg)
            elif _diag and _diag.get("n_emf", 0) > 0 and _n_convertidos < _diag.get("n_emf", 0):
                st.warning(f"⚠️ Convertidos {_n_convertidos} de {_diag.get('n_emf')} códigos de barras. "
                           f"Alguns podem não ter sido lidos (código de saída={_diag.get('retcode')}).")

            # Log detalhado, passo a passo, de tudo que aconteceu na conversão dos
            # códigos de barras — pra auditar exatamente o que o sistema fez
            # (se achou o listener já aberto, se precisou reiniciar, cada erro).
            if _log_conferencia:
                with st.expander(f"📋 Log detalhado da conversão ({len(_log_conferencia)} linhas)", expanded=(_n_convertidos == 0)):
                    _texto_log = "\n".join(_log_conferencia)
                    st.code(_texto_log, language=None)
                    st.download_button(
                        "⬇️ Baixar log completo (.txt)",
                        _texto_log.encode("utf-8"),
                        "log_conferencia_etiquetas.txt",
                        "text/plain",
                        key="download_log_conferencia" + (f"_{_ksuf}" if _ksuf else "")
                    )

            # ---- OTIMIZAÇÃO 2: cache de OCR por conteúdo de imagem ----
            # (o mesmo selo de registro se repete em várias etiquetas -> só faz OCR uma vez)
            _ocr_cache = {}
            import threading as _threading_conf
            _ocr_cache_lock = _threading_conf.Lock()

            # ---- Corretor ortográfico (erro de escrita/digitação) ----
            _spell_disponivel = False
            try:
                from spellchecker import SpellChecker as _SpellChecker
                _corretor = _SpellChecker(language='pt')
                _spell_disponivel = True
            except ImportError:
                _corretor = None
            if debug_manual:
                st.caption(f"🔎 Corretor ortográfico (pyspellchecker) disponível: {_spell_disponivel}")

            # Termos técnicos/siglas/marcas conhecidas que não estão em dicionário comum
            # de português, mas são válidos nesse contexto -> não devem ser marcados como erro.
            _TERMOS_TECNICOS_CONHECIDOS = {
                "pvc", "sac", "cnpj", "cep", "inmetro", "innac", "ocp", "tuv",
                "exworks", "ipbri", "cebri", "bls", "toys", "gafi", "coaf",
                "eua", "ean", "rmb", "cbm", "ctns", "ctn", "pcs", "qty",
                "fax", "tel", "skype", "email",
                # Vocabulário regulatório/técnico válido, mas raro no dicionário genérico
                "dispersante", "dispersantes", "espessante", "espessantes",
                "hipersensível", "hipersensíveis", "hipersensivel", "hipersensiveis",
                "substituível", "substituíveis", "substituivel", "substituiveis",
            }

            _ortografia_cache = {}

            def _extrair_trechos_para_ortografia(texto_completo, referencia):
                """Isola só os trechos com texto de verdade (ATENÇÃO, INDICAÇÃO, ADVERTÊNCIA
                e a linha de referência/nome do produto) e ignora dados do importador/
                solicitante/CNPJ/SAC, que são informações do cliente e não devem ser
                verificadas como erro de escrita."""
                trechos = []

                m_atencao = _re.search(
                    r'ATEN[ÇC][ÃA]O\s*:?(.*?)(?=INDICA[ÇC][ÃA]O\s*:|ADVERT[ÊE]NCIA\s*:|$)',
                    texto_completo, _re.IGNORECASE | _re.DOTALL
                )
                if m_atencao:
                    trechos.append(m_atencao.group(1))

                m_indicacao = _re.search(
                    r'INDICA[ÇC][ÃA]O\s*:?(.*?)(?=ADVERT[ÊE]NCIA\s*:|$)',
                    texto_completo, _re.IGNORECASE | _re.DOTALL
                )
                if m_indicacao:
                    trechos.append(m_indicacao.group(1))

                m_advertencia = _re.search(
                    r'ADVERT[ÊE]NCIA\s*:?(.*?)(?=GUARDAR A EMBALAGEM|$)',
                    texto_completo, _re.IGNORECASE | _re.DOTALL
                )
                if m_advertencia:
                    trechos.append(m_advertencia.group(1))

                # Linha de referência/nome do produto (ex: "ZS-0316 - BRINQUEDO CONJUNTO...")
                if referencia:
                    _idx = texto_completo.upper().find(referencia.upper())
                    if _idx != -1:
                        _resto = texto_completo[_idx:_idx + 250]
                        _m_marca = _re.search(r'MARCA\s*:', _resto, _re.IGNORECASE)
                        if _m_marca:
                            _resto = _resto[:_m_marca.start()]
                        trechos.append(_resto)

                return " ".join(trechos)

            def _verificar_ortografia_etiqueta(texto_etiqueta, palavras_conhecidas_item):
                """Retorna lista de palavras que parecem erro de escrita (não é erro de português,
                é tipo letra faltando/trocada: 'rinquedo' em vez de 'brinquedo')."""
                if not _spell_disponivel or not texto_etiqueta:
                    return []

                import hashlib as _hashlib3
                _chave_cache = _hashlib3.md5(
                    (texto_etiqueta + "|" + ",".join(sorted(palavras_conhecidas_item))).encode("utf-8")
                ).hexdigest()
                if _chave_cache in _ortografia_cache:
                    return _ortografia_cache[_chave_cache]

                _palavras_texto = _re.findall(r'[A-ZÀ-Üa-zà-ü]{4,}', texto_etiqueta)
                _palavras_unicas = {}
                for _p in _palavras_texto:
                    _p_lower = _p.lower()
                    if _p_lower not in _palavras_unicas:
                        _palavras_unicas[_p_lower] = _p  # guarda a forma original pra exibir

                _candidatas = set(_palavras_unicas.keys()) - _TERMOS_TECNICOS_CONHECIDOS - palavras_conhecidas_item
                _desconhecidas = _corretor.unknown(_candidatas) if _candidatas else set()

                _resultado = sorted(_palavras_unicas[p] for p in _desconhecidas)
                _ortografia_cache[_chave_cache] = _resultado
                return _resultado

            # ---- Identificar o ícone de chorão/pilha pelo CONTEÚDO (não pelo formato do arquivo) ----
            def _dhash_visual(_origem):
                from PIL import Image as _ImH
                from io import BytesIO as _BioH
                try:
                    _im = _origem if hasattr(_origem, "convert") else _ImH.open(_BioH(_origem))
                    _im = _im.convert("RGBA")
                    _fundo = _ImH.new("RGBA", _im.size, (255, 255, 255, 255))
                    _fundo.alpha_composite(_im)
                    _px = list(_fundo.convert("L").resize((9, 8), _ImH.LANCZOS).getdata())
                    return sum(1 << (i * 8 + j) for i in range(8) for j in range(8) if _px[i * 9 + j] > _px[i * 9 + j + 1])
                except Exception:
                    return None

            _HASH_ASSETS = {}
            _MD5_ASSETS = {}
            for _tipo_as in ("pilha", "chorao", "chorao18"):
                try:
                    _b_as, _ = buscar_asset_generico(_tipo_as)
                    if _b_as:
                        import hashlib as _hl_as
                        _MD5_ASSETS[_hl_as.md5(bytes(_b_as)).hexdigest()] = "chorao" if _tipo_as.startswith("chorao") else _tipo_as
                        _h_as = _dhash_visual(_b_as)
                        if _h_as is not None:
                            _HASH_ASSETS[_tipo_as] = _h_as
                except Exception:
                    pass

            def _classificar_icone(_im, _bytes=None):
                """'pilha', 'chorao' ou None. Só reconhece quando a imagem é IDÊNTICA (mesmos bytes) ou quase
                idêntica à cadastrada em Assets Genéricos; qualquer outra coisa devolve None e vale a regra
                antiga por formato/tamanho. (Semelhança frouxa confundia ícones diferentes.)"""
                if _bytes is not None and _MD5_ASSETS:
                    import hashlib as _hl_ic
                    _cls_md5 = _MD5_ASSETS.get(_hl_ic.md5(bytes(_bytes)).hexdigest())
                    if _cls_md5:
                        return _cls_md5
                if not _HASH_ASSETS:
                    return None
                _h = _dhash_visual(_im)
                if _h is None:
                    return None
                _dist, _cls = min((bin(_h ^ _v).count("1"), ("chorao" if _k.startswith("chorao") else _k))
                                  for _k, _v in _HASH_ASSETS.items())
                return _cls if _dist <= 4 else None

            def _parse_word_etiqueta(table, _docx_bytes_global=_docx_bytes_global):
                # Coleta todas as células únicas da tabela (células mescladas aparecem
                # repetidas — o set de id() evita contar duas vezes o mesmo elemento).
                _seen_cell_ids = set()
                _all_roots = []
                _partes_texto = []
                xml_str = ''
                for _row in table.rows:
                    for _c in _row.cells:
                        if id(_c) in _seen_cell_ids:
                            continue
                        _seen_cell_ids.add(id(_c))
                        _cell_xml = _ET.tostring(_c._element, encoding='unicode')
                        xml_str += _cell_xml
                        _cr = _ET.fromstring(_cell_xml)
                        _all_roots.append(_cr)
                        for _p in _cr.findall('.//w:p', _ns):
                            _txts = [t.text for t in _p.findall('.//w:t', _ns) if t.text]
                            _partes_texto.append(''.join(_txts))

                # Junta o texto respeitando a estrutura de parágrafos do Word:
                # - DENTRO de um parágrafo, sem espaço artificial entre runs -> evita
                #   quebrar palavra ao meio (o Word às vezes divide "APONTAR" em vários <w:t>)
                # - ENTRE parágrafos diferentes, insere espaço -> evita colar o fim de uma
                #   linha com o início da próxima, ex: "...DE PLÁSTICO" + "MARCA: BLS TOYS"
                #   virando "PLÁSTICOMARCA"
                texto = _re.sub(r'\s+', ' ', ' '.join(_partes_texto)).strip()

                # Referência (em negrito) — busca em todas as células
                # Dependendo do tipo de produto, a referência pode estar na coluna
                # esquerda (produtos à pilha) ou na coluna direita (demais).
                referencia = None
                for _cr in _all_roots:
                    for run in _cr.findall('.//w:r', _ns):
                        rpr = run.find('w:rPr', _ns)
                        if rpr is not None and rpr.find('w:b', _ns) is not None:
                            t = run.find('w:t', _ns)
                            if t is not None and t.text:
                                bt = t.text.strip()
                                # Remove apóstrofo/aspas inicial que o Excel/Word às vezes coloca
                                # na frente de um texto pra forçá-lo como texto (ex: 'ZS-0207)
                                bt = bt.lstrip("'\"`´")
                                if _re.match(r'[A-Z0-9][\w-]+ - [A-ZÁÉÍÓÚÃÕÇ]', bt):
                                    referencia = bt
                                    break
                    if referencia:
                        break

                # Plano B: se a referência não veio em negrito (algumas etiquetas não
                # marcam a referência em negrito de forma consistente), usa a ESTRUTURA
                # de parágrafos em vez de tentar adivinhar o FORMATO do código: no
                # layout padrão, o parágrafo da referência é sempre o último parágrafo
                # não-vazio antes do parágrafo que começa com "MARCA:" (pode haver
                # parágrafos vazios entre eles, por causa do espaçamento da imagem do
                # chorão). Isso é muito mais confiável que uma regex baseada em contagem
                # de dígitos: códigos reais variam demais ("BG-A1-9", "BG-5", "BG-T1",
                # "BG-NVC5A", "BG-23-1"...), e a regex antiga deixava passar boa parte
                # das etiquetas sem achar referência nenhuma.
                if not referencia:
                    _partes_normalizadas = [_re.sub(r'\s+', ' ', p).strip() for p in _partes_texto]
                    _idx_marca = None
                    for _pi, _ptxt in enumerate(_partes_normalizadas):
                        if _re.match(r'MARCA\s*:', _ptxt, _re.IGNORECASE):
                            _idx_marca = _pi
                            break
                    if _idx_marca is not None:
                        for _pi in range(_idx_marca - 1, -1, -1):
                            if _partes_normalizadas[_pi]:
                                referencia = _partes_normalizadas[_pi]
                                break

                # Limpeza final: tira qualquer apóstrofo/aspa residual das pontas
                if referencia:
                    referencia = referencia.strip().strip("'\"`´").strip()

                # Bloco de ADVERTÊNCIA (para conferir o aviso de pilha): parágrafo que começa com
                # ADVERTÊNCIA e os seguintes, até a linha da referência, MARCA ou outro prefixo.
                advertencia_texto = None
                _pn = [_re.sub(r'\s+', ' ', p).strip() for p in _partes_texto]
                for _pi, _ptxt in enumerate(_pn):
                    if _re.match(r'ADVERT[ÊE]NCIA\s*[:!]', _ptxt, _re.IGNORECASE):
                        _bloco = [_ptxt]
                        for _q in _pn[_pi + 1:]:
                            if not _q:
                                continue
                            if (referencia and _q.startswith(referencia[:20])) or _re.match(
                                    r'(MARCA\s*:|ATEN[ÇC][ÃA]O\s*:|INDICA[ÇC][ÃA]O\s*:|CUIDADOS|COMPOSI[ÇC][ÃA]O)', _q, _re.IGNORECASE) \
                                    or _re.match(r'[A-Z0-9][\w-]+ - [A-ZÁÉÍÓÚÃÕÇ]', _q):
                                break
                            _bloco.append(_q)
                        advertencia_texto = ' '.join(_bloco)
                        break

                # Marca
                # Lê pelo PARÁGRAFO "MARCA: ..." (a regex antiga só achava a marca se viesse colada em
                # ATENÇÃO ou no fim do texto, e na maioria das etiquetas não achava: a checagem ficava muda)
                marca = None
                for _ptxt in _pn:
                    _mm = _re.match(r'MARCA\s*:\s*(.+)$', _ptxt, _re.IGNORECASE)
                    if _mm and _mm.group(1).strip():
                        marca = _mm.group(1).strip()
                        break
                if not marca:
                    m = _re.search(r'MARCA:\s+([A-Z][A-Z ]+?)(?:\s{2,}|\s*ATENÇÃO|\s*$)', texto)
                    marca = m.group(1).strip() if m else None

                # Lote
                m = _re.search(r'Lote:\s*(\d{6})', texto)
                lote = m.group(1) if m else None

                # Data de Fabricação (ex: "Julho/2026")
                m = _re.search(
                    r'Data de Fabrica[çc][ãa]o:\s*([A-Za-zÀ-ü]+)\s*/\s*(\d{4})',
                    texto, _re.IGNORECASE
                )
                if m:
                    data_fabricacao_mes = m.group(1).strip()
                    data_fabricacao_ano = m.group(2).strip()
                    data_fabricacao = f"{data_fabricacao_mes}/{data_fabricacao_ano}"
                else:
                    data_fabricacao_mes = None
                    data_fabricacao_ano = None
                    data_fabricacao = None

                # Número de registro (selo "REGISTRO ... 004 871/2025 ... Compulsório")
                m = _re.search(
                    r'REGISTRO\D{0,20}?(?<!\d)(\d{3}\s?\d{3})(?!\d)\s*/\s*(\d{4})',
                    texto, _re.IGNORECASE
                )
                _reg_num = _re.sub(r'\s+', '', m.group(1)) if m else None
                registro = f"{_reg_num}/{m.group(2)}" if m else None

                # Indicativo
                m = _re.search(r'PARTIR DE\s+\+?(\d+)\s*(?:\([^)]+\)\s*)?(ANOS?|MESES?)', texto, _re.IGNORECASE)
                indicativo = f"{m.group(1)} {m.group(2).upper()}" if m else None

                # Restritivo — captura número + unidade, tolerando por extenso entre parênteses
                # ex: "18 (DEZOITO) MESES" ou "03 (TRÊS) ANOS" ou "3 ANOS"
                m = _re.search(r'MENORES DE\s+0?(\d+)\s*(?:\([^)]+\)\s*)?(ANOS?|MESES?)', texto, _re.IGNORECASE)
                if not m:
                    m = _re.search(r'MENORES DE\s+0?(\d+)', texto, _re.IGNORECASE)
                    restritivo = f"{m.group(1)} ANOS" if m else None
                else:
                    restritivo = f"{m.group(1)} {m.group(2).upper()}" if m else None

                # Todos os 'A PARTIR DE x' / 'MENORES DE x' do texto (se houver mais de um e forem diferentes,
                # a etiqueta tem texto repetido ou escondido: o sistema avisa em vez de apostar em um deles)
                indicativos_todos = sorted({f"{_n} {_u.upper()}" for _n, _u in _re.findall(
                    r'PARTIR DE\s+\+?(\d+)\s*(?:\([^)]+\)\s*)?(ANOS?|MESES?)', texto, _re.IGNORECASE)})
                indicativo_trechos = [_re.sub(r'\s+', ' ', texto[max(0, _mm.start() - 45):_mm.end() + 6]).strip()
                                      for _mm in _re.finditer(r'PARTIR DE\s+\+?\d+', texto, _re.IGNORECASE)][:4]
                restritivos_todos = sorted({f"{int(_n)} {_u.upper()}" for _n, _u in _re.findall(
                    r'MENORES DE\s+0?(\d+)\s*(?:\([^)]+\)\s*)?(ANOS?|MESES?)', texto, _re.IGNORECASE)})

                # Quantidade de peças (ex: "1 Unidade" ou "1 Conjunto c/ 03 Peças")
                m = _re.search(r'1\s+Conjunto\s+c/\s*(\d+)\s+Pe[çc]as?', texto, _re.IGNORECASE)
                if m:
                    quantidade_etiq = int(m.group(1))
                else:
                    m = _re.search(r'1\s+Unidade', texto, _re.IGNORECASE)
                    quantidade_etiq = 1 if m else None

                # ---- Processar imagens desta etiqueta ----
                tem_chorao = False
                tem_pilha = False
                tem_bateria_png = False
                codigos_barras_lidos = []

                try:
                    import zipfile as _zf2
                    import subprocess as _sp2
                    from PIL import Image as _Img2
                    from io import BytesIO as _Bio2
                    import tempfile as _tmp2
                    import os as _os2

                    with _zf2.ZipFile(_Bio2(_docx_bytes_global)) as _zzip:
                        _rels2 = _zzip.read("word/_rels/document.xml.rels").decode('utf-8')
                        _rmap = dict(_re.findall(r'Id="(rId\d+)"[^>]*Target="([^"]+)"', _rels2))
                        _embs = _re.findall(r'r:embed="(rId\d+)"', xml_str)

                        for _rid2 in _embs:
                            _tgt = _rmap.get(_rid2, '')
                            if not _tgt.startswith('media/'):
                                continue

                            _img_bytes = _zzip.read(f"word/{_tgt}")
                            _ext = _tgt.split('.')[-1].lower()

                            if debug_manual:
                                _tam_kb = len(_img_bytes) / 1024
                                _dims_txt = ""
                                if _ext in ('jpeg', 'jpg', 'png', 'bmp', 'gif'):
                                    try:
                                        _dw, _dh = _Img2.open(_Bio2(_img_bytes)).size
                                        _dims_txt = f" | dimensões={_dw}x{_dh}px"
                                    except Exception:
                                        _dims_txt = " | (não foi possível abrir com PIL)"
                                st.caption(
                                    f"🔎 [{referencia}] imagem encontrada: {_tgt} "
                                    f"| ext={_ext} | {_tam_kb:.1f}KB{_dims_txt}"
                                )

                            if _ext in ('jpeg', 'jpg', 'png'):
                                try:
                                    _img = _Img2.open(_Bio2(_img_bytes))
                                    w, h = _img.size

                                    # Ícones de chorão/pilha: primeiro pelo CONTEÚDO (compara com os assets
                                    # cadastrados); só se não reconhecer cai na regra antiga por formato/tamanho.
                                    _classe_icone = _classificar_icone(_img, _img_bytes) if (w <= 400 and h <= 400) else None
                                    if _classe_icone == 'pilha':
                                        tem_bateria_png = True
                                        tem_pilha = True
                                    elif _classe_icone == 'chorao':
                                        tem_chorao = True
                                    else:
                                        # Chorão: JPEG pequeno (tamanho pode variar ~77×81 a ~150×160)
                                        if _ext in ('jpeg', 'jpg') and w <= 250 and h <= 250:
                                            tem_chorao = True
                                        # Bateria/pilha PNG
                                        if _ext == 'png' and w < 200 and h < 200:
                                            tem_bateria_png = True
                                            tem_pilha = True

                                    # Código de barras PNG (gerado diretamente como PNG,
                                    # não passando por EMF/LibreOffice)
                                    if _ext == 'png' and w >= 100 and h >= 30:
                                        try:
                                            from pyzbar.pyzbar import decode as _decode_bc2
                                            _bcs = _decode_bc2(_img)
                                            for _bc2 in _bcs:
                                                _num2 = _bc2.data.decode('utf-8', errors='ignore').strip()
                                                if _num2 and _num2 not in codigos_barras_lidos:
                                                    codigos_barras_lidos.append(_num2)
                                        except Exception:
                                            pass

                                    # Selo "Segurança/REGISTRO/Compulsório" -> imagem maior,
                                    # tenta OCR pra extrair o número do registro
                                    if registro is None and w > 120 and h > 80 and _ocr_disponivel:
                                        import hashlib as _hashlib2
                                        _cache_key_ocr = _hashlib2.md5(_img_bytes).hexdigest()
                                        with _ocr_cache_lock:
                                            _cache_hit_ocr = _cache_key_ocr in _ocr_cache
                                            if _cache_hit_ocr:
                                                registro = _ocr_cache[_cache_key_ocr]

                                    if registro is None and w > 120 and h > 80 and _ocr_disponivel and _cache_hit_ocr:
                                        if debug_manual:
                                            st.caption(
                                                f"🔎 [{referencia}] OCR {_tgt}: resultado reaproveitado do cache -> "
                                                f"{registro or '(não encontrado)'}"
                                            )

                                    if registro is None and w > 120 and h > 80 and _ocr_disponivel and not _cache_hit_ocr:
                                        try:
                                            from PIL import ImageEnhance as _IE2
                                            from PIL import ImageFilter as _IF2
                                            from PIL import ImageChops as _ICh2
                                            from collections import Counter as _Counter2

                                            def _preparar_variantes(_base_img, _regiao):
                                                """Gera as variantes de imagem SOB DEMANDA (lazy). Antes, as 6
                                                versões (resize 4x + realce + threshold + máscaras de cor RGB)
                                                eram todas montadas de uma vez antes do OCR começar — trabalho
                                                pesado de PIL desperdiçado sempre que o early-exit já ia parar
                                                na 1ª ou 2ª variante. Agora cada variante só é calculada quando
                                                o loop de OCR realmente chega nela."""
                                                _cinza_base = _base_img.convert("L")
                                                _bw, _bh = _cinza_base.size
                                                # Escala adaptativa: garante pelo menos 400px de largura (mínimo
                                                # necessário pro Tesseract ler dígitos pequenos com precisão).
                                                # Cap em 6x pra não explodir memória em imagens já grandes.
                                                _escala = max(4, min(6, max(int(400 / max(_bw, 1)), int(300 / max(_bh, 1)))))
                                                _cinza = _cinza_base.resize((_bw * _escala, _bh * _escala), _Img2.LANCZOS)
                                                _cinza = _IE2.Contrast(_cinza).enhance(2.2)
                                                yield (_cinza, f'{_regiao}/contraste')
                                                # Threshold 140 — padrão
                                                yield (_cinza.point(lambda p: 255 if p > 140 else 0), f'{_regiao}/bin-140')
                                                # Threshold 110 — melhor pra texto escuro/cinza claro
                                                yield (_cinza.point(lambda p: 255 if p > 110 else 0), f'{_regiao}/bin-110')
                                                # Threshold 165 — melhor pra texto branco sobre fundo claro
                                                yield (_cinza.point(lambda p: 255 if p > 165 else 0), f'{_regiao}/bin-165')
                                                yield (_cinza.point(lambda p: 0 if p > 140 else 255), f'{_regiao}/binário-inv')
                                                yield (_cinza.filter(_IF2.UnsharpMask(radius=2, percent=200, threshold=2)), f'{_regiao}/nítida')
                                                # Denoised: blur suave antes do threshold reduz ruído de compressão JPEG
                                                _blur = _cinza.filter(_IF2.GaussianBlur(radius=1))
                                                yield (_blur.point(lambda p: 255 if p > 128 else 0), f'{_regiao}/denoised-bin')

                                                # Máscara por cor: isola texto realmente branco (R,G,B altos ao
                                                # mesmo tempo) ou realmente escuro (R,G,B baixos ao mesmo tempo).
                                                # Selos como o do INMETRO têm o número em branco sobre fundo
                                                # laranja/amarelo com marca d'água repetida ("Segurança Infantil")
                                                # na mesma cor do fundo -> converter pra cinza mistura tudo e o
                                                # threshold de luminância pega ruído da marca d'água junto com o
                                                # número. Olhando os 3 canais de cor separadamente, a marca d'água
                                                # nunca chega a R=G=B extremos ao mesmo tempo, só o texto real.
                                                _rgb = _base_img.convert("RGB").resize((_bw * _escala, _bh * _escala), _Img2.LANCZOS)
                                                _r, _g, _b = _rgb.split()
                                                _LIMIAR_CLARO = 185
                                                _LIMIAR_ESCURO = 90
                                                _r_claro = _r.point(lambda p: 255 if p > _LIMIAR_CLARO else 0)
                                                _g_claro = _g.point(lambda p: 255 if p > _LIMIAR_CLARO else 0)
                                                _b_claro = _b.point(lambda p: 255 if p > _LIMIAR_CLARO else 0)
                                                yield (_ICh2.darker(_ICh2.darker(_r_claro, _g_claro), _b_claro), f'{_regiao}/máscara-branca')
                                                _r_escuro = _r.point(lambda p: 255 if p < _LIMIAR_ESCURO else 0)
                                                _g_escuro = _g.point(lambda p: 255 if p < _LIMIAR_ESCURO else 0)
                                                _b_escuro = _b.point(lambda p: 255 if p < _LIMIAR_ESCURO else 0)
                                                yield (_ICh2.darker(_ICh2.darker(_r_escuro, _g_escuro), _b_escuro), f'{_regiao}/máscara-escura')

                                            # Múltiplos recortes: o INMETRO Safety Seal tem o número em
                                            # posições variadas dependendo da versão/escala. Tentamos:
                                            # 1) Faixa do meio (mais comum): entre 25%–75% da altura
                                            # 2) Faixa inferior (registros no rodapé): entre 55%–100%
                                            # 3) Faixa superior (registros no topo): entre 0%–50%
                                            # O early-exit no _tentar_ocr garante que só percorre os
                                            # recortes realmente necessários.
                                            _crop_centro = _img.crop((int(w * 0.05), int(h * 0.22), int(w * 0.95), int(h * 0.78)))
                                            _crop_baixo  = _img.crop((int(w * 0.05), int(h * 0.52), int(w * 0.95), h))
                                            _crop_cima   = _img.crop((int(w * 0.05), 0, int(w * 0.95), int(h * 0.52)))

                                            _achou_por_debug = []

                                            def _tentar_ocr(_variantes, _psms_texto, _psms_num):
                                                """Roda as tentativas e devolve lista de candidatos encontrados.
                                                OTIMIZAÇÃO: cada chamada ao tesseract sobe um processo novo (~100-
                                                300ms) — rodar TODAS as combinações de variante×psm×oem sempre
                                                (até 36 chamadas por imagem) é o maior custo de tempo da
                                                Conferência. Assim que 2 tentativas concordam no mesmo número já
                                                temos a mesma confiança que a votação por maioria daria no final,
                                                então paramos cedo. Casos difíceis (sem 2 concordâncias) continuam
                                                caindo no varrimento completo, mantendo a robustez de antes."""
                                                _candidatos = []

                                                def _ja_confiante():
                                                    if len(_candidatos) < 2:
                                                        return False
                                                    _, _n_top = _Counter2(_candidatos).most_common(1)[0]
                                                    return _n_top >= 2

                                                # Um único passe pela lista de variantes (agora um gerador lazy):
                                                # pra CADA variante, tenta os psms de texto e depois os de número
                                                # antes de passar pra próxima — isso é o que permite parar cedo
                                                # SEM nunca ter chegado a montar (resize/realce/máscara) as
                                                # variantes seguintes, que é o trabalho de PIL mais caro daqui.
                                                for _img_tentativa, _rotulo_img in _variantes:
                                                    for _psm in _psms_texto:
                                                        try:
                                                            _txt = _pytess.image_to_string(
                                                                _img_tentativa, lang='por', config=f'--psm {_psm} --oem 3'
                                                            )
                                                        except Exception:
                                                            _txt = ""
                                                        if debug_manual:
                                                            _achou_por_debug.append(
                                                                f"{_rotulo_img}/psm{_psm}: {_re.sub(chr(10), ' | ', _txt.strip())[:120]}"
                                                            )
                                                        # Padrão principal: NNN NNN / YYYY ou NNNNNN / YYYY
                                                        m_ = _re.search(
                                                            r'(?<!\d)(\d{3})\s{0,2}(\d{3})(?!\d)\s{0,3}[/]\s{0,3}(\d{4})(?!\d)',
                                                            _txt
                                                        )
                                                        if not m_:
                                                            # Padrão compacto sem separador visível: NNNNNN/YYYY
                                                            m_ = _re.search(r'(?<!\d)(\d{3})(\d{3})\s{0,3}/\s{0,3}(\d{4})(?!\d)', _txt)
                                                        if m_:
                                                            _candidatos.append(f"{m_.group(1)}{m_.group(2)}/{m_.group(3)}")
                                                            if _ja_confiante() and not debug_manual:
                                                                return _candidatos

                                                    for _psm in _psms_num:
                                                        for _oem in ('3', '0'):
                                                            try:
                                                                _txt_num = _pytess.image_to_string(
                                                                    _img_tentativa,
                                                                    config=f'--psm {_psm} --oem {_oem} -c tessedit_char_whitelist=0123456789/'
                                                                )
                                                            except Exception:
                                                                _txt_num = ""
                                                            if debug_manual:
                                                                _achou_por_debug.append(
                                                                    f"{_rotulo_img}/psm{_psm}/oem{_oem}/só-números: "
                                                                    f"{_re.sub(chr(10), ' | ', _txt_num.strip())[:120]}"
                                                                )
                                                            m_n = _re.search(r'(?<!\d)(\d{6})(?!\d)\s{0,3}/\s{0,3}(\d{4})(?!\d)', _txt_num)
                                                            if not m_n:
                                                                # Permite espaços entre grupos de 3 dígitos
                                                                m_n = _re.search(r'(?<!\d)(\d{3})\s{0,2}(\d{3})(?!\d)\s{0,3}/\s{0,3}(\d{4})(?!\d)', _txt_num)
                                                                if m_n:
                                                                    _candidatos.append(f"{m_n.group(1)}{m_n.group(2)}/{m_n.group(3)}")
                                                                    if _ja_confiante() and not debug_manual:
                                                                        return _candidatos
                                                                    continue
                                                            if m_n:
                                                                _candidatos.append(f"{m_n.group(1)}/{m_n.group(2)}")
                                                                if _ja_confiante() and not debug_manual:
                                                                    return _candidatos
                                                return _candidatos

                                            # Estratégia em cascata: começa pelo recorte mais provável e
                                            # só avança pro seguinte se não encontrou nada (early-exit).
                                            # PSM 6 = bloco uniforme, PSM 11 = texto esparso, PSM 3 = auto,
                                            # PSM 13 = linha crua (útil quando o número está isolado).
                                            _candidatos_registro = []
                                            for _crop_img, _crop_nome in (
                                                (_crop_centro, 'recorte-centro'),
                                                (_crop_baixo,  'recorte-baixo'),
                                                (_crop_cima,   'recorte-cima'),
                                            ):
                                                if _candidatos_registro:
                                                    break
                                                _variantes_crop = _preparar_variantes(_crop_img, _crop_nome)
                                                _candidatos_registro = _tentar_ocr(_variantes_crop, ('6', '11', '3', '13'), ('7', '8', '6'))

                                            # Fallback final: imagem inteira sem recorte
                                            if not _candidatos_registro:
                                                _variantes_completa = _preparar_variantes(_img, 'completa')
                                                _candidatos_registro = _tentar_ocr(_variantes_completa, ('6', '11', '3', '13'), ('7', '8', '6'))

                                            # Votação por maioria: usa o valor que mais se repetiu entre
                                            # todas as tentativas, em vez de confiar na primeira leitura
                                            if _candidatos_registro:
                                                _contagem = _Counter2(_candidatos_registro)
                                                registro, _n_votos = _contagem.most_common(1)[0]
                                                if debug_manual:
                                                    st.caption(
                                                        f"🔎 [{referencia}] Votação de registro: {dict(_contagem)} "
                                                        f"-> escolhido '{registro}' ({_n_votos} de {len(_candidatos_registro)} votos)"
                                                    )

                                            if debug_manual:
                                                for _linha_dbg in _achou_por_debug:
                                                    st.caption(f"🔎 [{referencia}] OCR {_tgt} — {_linha_dbg}")
                                        except Exception as _e_ocr:
                                            if debug_manual:
                                                st.warning(f"🔎 [{referencia}] erro no OCR de {_tgt}: {_e_ocr}")

                                        with _ocr_cache_lock:
                                            _ocr_cache[_cache_key_ocr] = registro

                                except Exception:
                                    pass

                            elif _ext == 'emf':
                                # Buscar PNG já convertido no lote (ver _converter_emfs_em_lote)
                                _debug = debug_manual
                                try:
                                    _png_bytes_cache = _emf_png_cache.get(_tgt)

                                    if _debug:
                                        if _png_bytes_cache:
                                            st.caption(f"🔎 [{referencia}] EMF {_tgt}: PNG obtido do cache em lote ✅")
                                        else:
                                            st.warning(f"⚠️ [{referencia}] EMF {_tgt}: não encontrado no cache em lote (conversão pode ter falhado)")

                                    if _png_bytes_cache:
                                        _img_orig = _Img2.open(_Bio2(_png_bytes_cache))

                                        # Múltiplas estratégias de leitura — código de barras
                                        # às vezes vem pequeno numa imagem grande (página inteira),
                                        # e o pyzbar falha se não estiver bem definido.
                                        from PIL import ImageEnhance as _IE
                                        from pyzbar.pyzbar import decode as _decode

                                        def _tentar_ler_barcode(_im):
                                            _w0, _h0 = _im.size
                                            _variantes_bc = []
                                            # 1) cinza + contraste (como era antes)
                                            _g = _IE.Contrast(_im.convert("L")).enhance(3.0)
                                            _variantes_bc.append(_g)
                                            # 2) imagem original
                                            _variantes_bc.append(_im)
                                            # 3) recorte da área com conteúdo (remove bordas brancas)
                                            try:
                                                from PIL import ImageOps as _IO
                                                _inv = _IO.invert(_im.convert("L"))
                                                _bbox = _inv.getbbox()
                                                if _bbox:
                                                    _crop = _im.crop(_bbox)
                                                    _variantes_bc.append(_crop)
                                                    # 4) recorte ampliado 2x
                                                    _cw, _ch = _crop.size
                                                    _variantes_bc.append(_crop.resize((_cw*2, _ch*2), _Img2.LANCZOS))
                                            except Exception:
                                                pass
                                            # 5) original ampliada (se for pequena)
                                            if _w0 < 400:
                                                _variantes_bc.append(_im.resize((_w0*2, _h0*2), _Img2.LANCZOS))

                                            for _v in _variantes_bc:
                                                _r = _decode(_v)
                                                if _r:
                                                    return _r
                                            return []

                                        _barcodes = _tentar_ler_barcode(_img_orig)
                                        if _debug:
                                            st.caption(f"🔎 [{referencia}] EMF {_tgt}: barcodes_encontrados={len(_barcodes)}")
                                        for _bc in _barcodes:
                                            _num = _bc.data.decode('utf-8').strip()
                                            if _num:
                                                codigos_barras_lidos.append(_num)
                                        # Ler um código de barras NÃO prova que existe imagem de pilha (isso
                                        # fazia etiqueta sem pilha passar). Só conta se o EMF sem barras for
                                        # reconhecido como o ícone de pilha/chorão pelos assets cadastrados.
                                        if not _barcodes and max(_img_orig.size) <= 400:
                                            _cls_emf = _classificar_icone(_img_orig)
                                            if _cls_emf == 'pilha':
                                                tem_pilha = True
                                            elif _cls_emf == 'chorao':
                                                tem_chorao = True
                                except Exception as _e_emf:
                                    if _debug:
                                        st.warning(f"EMF debug [{_tgt}] erro geral: {_e_emf}")

                except Exception as _e_outer:
                    if debug_manual:
                        st.warning(f"🔎 [{referencia}] erro geral ao processar imagens: {_e_outer}")
                    # Fallback para detecção por XML
                    tem_chorao = 'Restri' in xml_str and '0-3' in xml_str
                    tem_pilha = bool(_re.search(r'PILHAS|BATERIAS SUBSTITU', texto, _re.IGNORECASE))

                return {
                    'referencia': referencia,
                    'marca': marca,
                    'lote': lote,
                    'registro': registro,
                    'indicativo': indicativo,
                    'indicativos_todos': indicativos_todos,
                    'indicativo_trechos': indicativo_trechos,
                    'restritivos_todos': restritivos_todos,
                    'restritivo': restritivo,
                    'tem_chorao': tem_chorao,
                    'tem_pilha': tem_pilha,
                    'advertencia_texto': advertencia_texto,
                    'codigos_barras': codigos_barras_lidos,
                    'texto_completo': texto,
                    'data_fabricacao': data_fabricacao,
                    'data_fabricacao_mes': data_fabricacao_mes,
                    'data_fabricacao_ano': data_fabricacao_ano,
                    'quantidade': quantidade_etiq,
                }

            # ---- Extrair indicativo/restritivo do NOME do Excel ----
            def _extrair_idade_nome(nome):
                nome_upper = nome.upper()
                ind = _re.search(r'INDICATIVO\s*:?\s*\+\s*(\d+)\s*(ANOS?|MESES?)', nome_upper)
                rest = _re.search(r'RESTRI(?:TIVO|[ÇC][ÃA]O)\s*:?\s*[-–]\s*(\d+)\s*(ANOS?|MESES?)', nome_upper)
                # fallback sem palavra INDICATIVO/RESTRITIVO
                if not ind:
                    ind = _re.search(r'\+(\d+)\s*(ANOS?|MESES?)', nome_upper)
                if not rest:
                    rest = _re.search(r'-(\d+)\s*(ANOS?|MESES?)', nome_upper)
                ind_val = f"{ind.group(1)} {ind.group(2)}" if ind else None
                rest_val = f"{rest.group(1)} {rest.group(2)}" if rest else None
                return ind_val, rest_val

            def _tem_pilha_nome(nome):
                n = nome.upper()
                return bool(_re.search(
                    r'PILHA|(À|A|COM|POR|C/)\s+BATERIAS?\b|MECANISMO\s+BATERIA|BATERIAS?\s+(RECARREG|DE\s+L[IÍ]TIO|LI-?ION|LITHIUM)', n))

            # ---- Carregar dados ----
            with st.spinner("Processando arquivos..."):
                if itens_excel_pre:
                    itens_excel = itens_excel_pre
                elif isinstance(excel_etiqueta, (list, tuple)):
                    itens_excel = {}
                    for _fx in excel_etiqueta:
                        _fx.seek(0)
                        itens_excel.update(_parse_excel_order(_fx))
                else:
                    excel_etiqueta.seek(0)
                    itens_excel = _parse_excel_order(excel_etiqueta)

                word_etiqueta.seek(0)
                doc_word = _Document(word_etiqueta)
                _tables_to_parse = [t for t in doc_word.tables if t.rows]

            if debug_manual or len(_tables_to_parse) <= 4:
                # Modo debug ou lote pequeno: serial (st.caption() funciona normalmente)
                with st.spinner("Analisando etiquetas..."):
                    etiquetas_word = [_parse_word_etiqueta(t) for t in _tables_to_parse]
            else:
                # Modo normal: processa etiquetas em paralelo.
                # Tesseract é chamado via subprocess -> libera o GIL -> ThreadPoolExecutor
                # dá speedup real mesmo com múltiplos workers.
                import concurrent.futures as _cf_conf
                _n_workers = min(4, len(_tables_to_parse))
                _barra_etiq = st.progress(0.0, text=f"Analisando etiquetas: 0 / {len(_tables_to_parse)}")
                _resultados_futuros = {}
                _concluidos = 0
                etiquetas_word = [None] * len(_tables_to_parse)

                with _cf_conf.ThreadPoolExecutor(max_workers=_n_workers) as _pool:
                    _fs = {_pool.submit(_parse_word_etiqueta, t): i for i, t in enumerate(_tables_to_parse)}
                    for _fut in _cf_conf.as_completed(_fs):
                        _idx = _fs[_fut]
                        try:
                            etiquetas_word[_idx] = _fut.result()
                        except Exception:
                            etiquetas_word[_idx] = {}
                        _concluidos += 1
                        _barra_etiq.progress(
                            _concluidos / len(_tables_to_parse),
                            text=f"Analisando etiquetas: {_concluidos} / {len(_tables_to_parse)}"
                        )
                _barra_etiq.empty()
                etiquetas_word = [e for e in etiquetas_word if e]

            st.info(f"📊 Excel: **{len(itens_excel)}** itens | 📄 Word: **{len(etiquetas_word)}** etiquetas")

            # ---- Detecção de etiquetas duplicadas ----
            _contagem_refs = {}
            for _e in etiquetas_word:
                _r = _e.get('referencia', '')
                if _r:
                    _contagem_refs[_r] = _contagem_refs.get(_r, 0) + 1
            _refs_duplicadas = {_r: _c for _r, _c in _contagem_refs.items() if _c > 1}
            if _refs_duplicadas:
                st.error(
                    f"🔁 **{len(_refs_duplicadas)} referência(s) duplicada(s) no Word** "
                    f"— a mesma etiqueta aparece mais de uma vez:"
                )
                for _rd, _cd in _refs_duplicadas.items():
                    st.caption(f"• `{_rd}` — aparece **{_cd}×**")

            st.divider()

            # ---- Gerador de Word corrigido ----
            def _gerar_word_corrigido(_doc_bytes, _resultados, _etiquetas_word, _itens_excel):
                """Retorna (bytes_corrigido, lista_de_correcoes_aplicadas)."""
                from io import BytesIO as _BioC
                _agora_c = datetime.now(ZoneInfo("America/Sao_Paulo"))
                _MESES_C = ['','Janeiro','Fevereiro','Março','Abril','Maio','Junho',
                            'Julho','Agosto','Setembro','Outubro','Novembro','Dezembro']
                _mes_vig = _MESES_C[_agora_c.month]
                _ano_vig = str(_agora_c.year)

                _doc_c = _Document(_BioC(_doc_bytes))
                _tables_c = [t for t in _doc_c.tables if t.rows]

                # ref -> índice de tabela
                _ref_idx = {}
                for _i, _etq in enumerate(_etiquetas_word):
                    _rf = _etq.get('referencia', '')
                    if _rf and _i < len(_tables_c):
                        _ref_idx[_rf] = _i

                def _setar_para(_para, _novo):
                    if _para.runs:
                        _para.runs[0].text = _novo
                        for _run in _para.runs[1:]:
                            _run.text = ''

                _log_corr = []

                for _res in _resultados:
                    _erros_c = _res.get('erros', [])
                    if not _erros_c:
                        continue
                    _ref_c = _res['ref']
                    _tidx = _ref_idx.get(_ref_c)
                    if _tidx is None:
                        continue
                    _tab = _tables_c[_tidx]

                    _fix_data      = False
                    _fix_reg       = None   # (errado_sem_espaco, certo)
                    _fix_ind       = None   # novo valor, ex: "3 ANOS"
                    _fix_rest      = None   # novo valor, ex: "3 ANOS"

                    for _err in _erros_c:
                        if 'Data de fabricação' in _err and 'esperado=' in _err:
                            _fix_data = True
                        elif 'Registro divergente' in _err:
                            _m = _re.search(r"etiqueta='([^']+)'.*?excel='([^']+)'", _err)
                            if _m:
                                _fix_reg = (
                                    _re.sub(r'\D', '', _m.group(1)),
                                    _m.group(2).strip()
                                )
                        elif 'Indicativo:' in _err:
                            _m = _re.search(r"nome='\+([^']+)'", _err)
                            if _m:
                                _fix_ind = _m.group(1).strip()
                        elif 'Restritivo:' in _err:
                            _m = _re.search(r"nome='-([^']+)'", _err)
                            if _m:
                                _fix_rest = _m.group(1).strip()

                    if not any([_fix_data, _fix_reg, _fix_ind, _fix_rest]):
                        continue

                    _seen_cells = set()
                    for _row in _tab.rows:
                        for _cell in _row.cells:
                            if id(_cell) in _seen_cells:
                                continue
                            _seen_cells.add(id(_cell))
                            for _para in _cell.paragraphs:
                                _txt_orig = _para.text
                                if not _txt_orig.strip():
                                    continue
                                _txt_novo = _txt_orig

                                if _fix_data:
                                    _txt_novo = _re.sub(
                                        r'([A-Za-zÀ-ü]+)\s*/\s*(\d{4})',
                                        f'{_mes_vig}/{_ano_vig}',
                                        _txt_novo, flags=_re.IGNORECASE
                                    )

                                if _fix_reg:
                                    _errado_num, _certo = _fix_reg
                                    if len(_errado_num) >= 6:
                                        _pat_reg = _re.escape(_errado_num[:3]) + r'\s?' + _re.escape(_errado_num[3:])
                                        _txt_novo = _re.sub(_pat_reg, _certo, _txt_novo, flags=_re.IGNORECASE)

                                if _fix_ind:
                                    _txt_novo = _re.sub(
                                        r'PARTIR DE\s+\+?\d+\s*(?:\([^)]+\)\s*)?(?:ANOS?|MESES?)',
                                        f'PARTIR DE {_fix_ind}',
                                        _txt_novo, flags=_re.IGNORECASE
                                    )

                                if _fix_rest:
                                    _txt_novo = _re.sub(
                                        r'MENORES DE\s+0?\d+\s*(?:ANOS?|MESES?)?',
                                        f'MENORES DE {_fix_rest}',
                                        _txt_novo, flags=_re.IGNORECASE
                                    )

                                if _txt_novo != _txt_orig:
                                    _setar_para(_para, _txt_novo)
                                    _log_corr.append(
                                        f"[{_ref_c}] '{_txt_orig.strip()[:60]}' → '{_txt_novo.strip()[:60]}'"
                                    )

                _buf_c = _BioC()
                _doc_c.save(_buf_c)
                return _buf_c.getvalue(), _log_corr

            # ---- Conferência ----
            resultados = []

            for etiq in etiquetas_word:
                ref_etiq = etiq.get('referencia', '')
                if not ref_etiq:
                    continue

                # Busca no Excel pela referência da etiqueta
                item_excel = itens_excel.get(ref_etiq)

                # Tentativa de match parcial se não encontrou exato
                if not item_excel:
                    for ref_ex, dados_ex in itens_excel.items():
                        if ref_etiq.upper() in ref_ex.upper() or ref_ex.upper() in ref_etiq.upper():
                            item_excel = dados_ex
                            break

                if not item_excel:
                    resultados.append({
                        'ref': ref_etiq,
                        'status': '❌',
                        'erros': ['Referência não encontrada no Excel'],
                        'ok': [],
                        'avisos': [],
                        'prova_real': {
                            'cod_barras_excel': '—',
                            'cod_barras_etiqueta': ', '.join(etiq.get('codigos_barras', []) or []) or '—',
                            'registro_excel': '—',
                            'registro_etiqueta': etiq.get('registro') or '—',
                        },
                    })
                    continue

                erros = []
                ok = []
                avisos = []

                # 1. Marca
                if etiq.get('marca') and item_excel.get('marca'):
                    _marca_etiq_norm = _re.sub(r'\s+', ' ', etiq['marca'].upper()).strip()
                    _marca_excel_norm = _re.sub(r'\s+', ' ', item_excel['marca'].upper()).strip()
                    if _marca_etiq_norm == _marca_excel_norm:
                        ok.append('Marca ✅')
                    else:
                        erros.append(f"Marca: etiqueta='{etiq['marca']}' | excel='{item_excel['marca']}'")
                elif item_excel.get('marca') and not etiq.get('marca'):
                    avisos.append(f"⚠️ Marca não lida na etiqueta (esperado: {item_excel['marca']}) — confira")

                # 2. Indicativo de idade
                ind_excel, rest_excel = _extrair_idade_nome(item_excel.get('nome', ''))

                def _norm_idade(s):
                    import re as _re2
                    m2 = _re2.match(r'(\d+)\s*(ANOS?|MESES?)', s.upper().strip())
                    if m2:
                        return (int(m2.group(1)), 'MES' if 'MES' in m2.group(2) else 'ANO')
                    return (None, None)

                if etiq.get('indicativo') and ind_excel:
                    etiq_num, etiq_unid = _norm_idade(etiq['indicativo'])
                    exc_num, exc_unid = _norm_idade(ind_excel)
                    if etiq_num is not None and etiq_num == exc_num and etiq_unid == exc_unid:
                        ok.append(f"Indicativo +{ind_excel} ✅")
                    else:
                        _todos_i = etiq.get('indicativos_todos') or []
                        _bate_i = any(_norm_idade(x) == (exc_num, exc_unid) for x in _todos_i)
                        if len(_todos_i) > 1 and _bate_i:
                            _tr_i = ' | '.join('«…' + t + '…»' for t in (etiq.get('indicativo_trechos') or []))
                            avisos.append(f"⚠️ A etiqueta tem mais de um 'A PARTIR DE' diferente ({', '.join('+' + x for x in _todos_i)}); "
                                          f"o do Excel (+{ind_excel}) está entre eles — procure texto repetido ou escondido na etiqueta. "
                                          f"Trechos lidos: {_tr_i}")
                        else:
                            erros.append(f"Indicativo: etiqueta='+{etiq['indicativo']}' | nome='+{ind_excel}'"
                                         + (f" (a etiqueta tem: {', '.join('+' + x for x in _todos_i)})" if len(_todos_i) > 1 else ""))
                elif ind_excel and not etiq.get('indicativo'):
                    erros.append(f"Indicativo ausente na etiqueta (nome do Excel: +{ind_excel})")
                elif etiq.get('indicativo') and not ind_excel:
                    avisos.append(f"⚠️ A etiqueta tem indicativo +{etiq['indicativo']}, mas não encontrei o indicativo no nome do Excel — confira o nome")

                # 3. Restritivo
                if etiq.get('restritivo') and rest_excel:
                    rest_num_etiq, rest_unid_etiq = _norm_idade(etiq['restritivo'])
                    rest_num_exc, rest_unid_exc = _norm_idade(rest_excel)
                    if rest_num_etiq is not None and rest_num_etiq == rest_num_exc and rest_unid_etiq == rest_unid_exc:
                        ok.append(f"Restritivo -{rest_excel} ✅")
                    else:
                        _todos_r = etiq.get('restritivos_todos') or []
                        _bate_r = any(_norm_idade(x) == (rest_num_exc, rest_unid_exc) for x in _todos_r)
                        if len(_todos_r) > 1 and _bate_r:
                            avisos.append(f"⚠️ A etiqueta tem mais de um 'MENORES DE' diferente ({', '.join('-' + x for x in _todos_r)}); "
                                          f"o do Excel (-{rest_excel}) está entre eles — procure texto repetido ou escondido na etiqueta")
                        else:
                            erros.append(f"Restritivo: etiqueta='-{etiq['restritivo']}' | nome='-{rest_excel}'"
                                         + (f" (a etiqueta tem: {', '.join('-' + x for x in _todos_r)})" if len(_todos_r) > 1 else ""))
                elif rest_excel and not etiq.get('restritivo'):
                    erros.append(f"Restritivo ausente na etiqueta (nome do Excel: -{rest_excel})")
                elif etiq.get('restritivo') and not rest_excel:
                    avisos.append(f"⚠️ A etiqueta tem restritivo -{etiq['restritivo']}, mas não encontrei o restritivo no nome do Excel — confira o nome")

                # 3b. Nunca ficar calado: se o nome do Excel TEM a palavra mas não consegui ler o valor
                # (formato novo/estranho), avisa em vez de pular a checagem em silêncio.
                _nome_up_chk = (item_excel.get('nome', '') or '').upper()
                if 'INDICATIVO' in _nome_up_chk and not ind_excel and not etiq.get('indicativo'):
                    avisos.append("⚠️ Não consegui ler o INDICATIVO no nome do Excel — confira a idade manualmente")
                if 'RESTRI' in _nome_up_chk and 'SEM RESTRI' not in _nome_up_chk and not rest_excel and not etiq.get('restritivo'):
                    avisos.append("⚠️ Não consegui ler o RESTRITIVO no nome do Excel — confira idade e chorão manualmente")

                # 4. Imagem chorão (obrigatória com restritivo -3 anos / -36 meses / -18 meses)
                _precisa_chorao = bool(rest_excel and _norm_idade(rest_excel) in ((3, 'ANO'), (36, 'MES'), (18, 'MES')))
                if _precisa_chorao:
                    if etiq.get('tem_chorao'):
                        ok.append('Imagem chorão ✅')
                    else:
                        erros.append(f"Imagem chorão ausente (produto -{rest_excel.lower()})")
                elif etiq.get('tem_chorao'):
                    _nome_xl_up = (item_excel.get('nome', '') or '').upper()
                    if not rest_excel and etiq.get('restritivo'):
                        pass  # já avisado acima (não achei o restritivo no nome do Excel); evita aviso duplicado
                    elif 'SEM RESTRI' in _nome_xl_up:
                        avisos.append("⚠️ A etiqueta tem imagem de chorão, mas o nome do Excel diz SEM RESTRIÇÃO — confira (ex: produto com corda)")
                    elif not rest_excel:
                        avisos.append("⚠️ A etiqueta tem imagem de chorão, mas não encontrei o restritivo no nome do Excel — confira o nome")
                    else:
                        avisos.append(f"⚠️ A etiqueta tem imagem de chorão, mas o restritivo do Excel (-{rest_excel}) não pede chorão — confira")

                # 5. Imagem de pilha/bateria
                precisa_pilha = _tem_pilha_nome(item_excel.get('nome', ''))
                if precisa_pilha:
                    if etiq.get('tem_pilha'):
                        ok.append('Imagem pilha/bateria ✅')
                    else:
                        erros.append('Imagem de pilha/bateria ausente (produto com PILHA no nome)')
                    _adv_pilha = etiq.get('advertencia_texto')
                    if not _adv_pilha:
                        erros.append('ADVERTÊNCIA sobre pilha/bateria ausente na etiqueta (produto com PILHA no nome)')
                    elif not _re.search(r'PILHAS?|BATERIAS?', _adv_pilha, _re.IGNORECASE):
                        avisos.append("⚠️ A ADVERTÊNCIA da etiqueta não menciona pilha/bateria — confira o texto")
                    else:
                        ok.append('ADVERTÊNCIA de pilha ✅')
                elif etiq.get('tem_pilha') or _re.search(r'PILHAS?|BATERIAS?', etiq.get('advertencia_texto') or '', _re.IGNORECASE):
                    avisos.append("⚠️ A etiqueta tem imagem/advertência de pilha, mas o nome do Excel não indica pilha — confira")

                # 6. Código de barras
                cod_excel = item_excel.get('codigo', '').replace(' ', '').strip()
                cods_lidos = etiq.get('codigos_barras', [])
                _cod_excel_13 = None
                if re.fullmatch(r'\d{12}', cod_excel or ''):  # Excel sem o dígito verificador
                    _cod_excel_13 = cod_excel + calcular_digito_ean13(cod_excel)
                if cod_excel and cods_lidos:
                    if cod_excel in cods_lidos:
                        ok.append(f'Código de barras {cod_excel} ✅')
                    elif _cod_excel_13 and _cod_excel_13 in cods_lidos:
                        ok.append(f'Código de barras {_cod_excel_13} ✅ (Excel com 12 dígitos; verificador calculado na etiqueta)')
                    else:
                        erros.append(f"Código de barras divergente: etiqueta={cods_lidos} | excel={cod_excel}")
                elif cod_excel and not cods_lidos:
                    erros.append(f'Código de barras não detectado na etiqueta (esperado: {cod_excel})')

                # 7. Número de registro
                registro_excel = (item_excel.get('registro') or '').strip()
                registro_etiq = (etiq.get('registro') or '').strip()

                def _norm_registro(v):
                    return _re.sub(r'\D', '', v or '')

                def _diferenca_de_1_digito(a, b):
                    """True se as duas strings têm o mesmo tamanho e diferem em exatamente 1 caractere -> sinal de possível erro de OCR, não etiqueta errada."""
                    if len(a) != len(b) or len(a) == 0:
                        return False
                    return sum(1 for _x, _y in zip(a, b) if _x != _y) == 1

                if registro_excel and registro_etiq:
                    _norm_excel = _norm_registro(registro_excel)
                    _norm_etiq = _norm_registro(registro_etiq)
                    if _norm_excel == _norm_etiq:
                        ok.append(f'Registro {registro_etiq} ✅')
                    elif _diferenca_de_1_digito(_norm_excel, _norm_etiq):
                        avisos.append(
                            f"⚠️ Registro possivelmente lido errado pelo OCR (difere em 1 dígito) — "
                            f"confira a etiqueta física: etiqueta_lida='{registro_etiq}' | excel='{registro_excel}'"
                        )
                    else:
                        erros.append(f"Registro divergente: etiqueta='{registro_etiq}' | excel='{registro_excel}'")
                elif registro_excel and not registro_etiq:
                    avisos.append(
                        f"⚠️ Registro não lido pelo OCR (esperado: {registro_excel}) — "
                        f"confira o selo fisicamente. Pode ser artefato de compressão ou tamanho de imagem."
                    )

                # 8. Ortografia / erro de escrita (não confunde com erro de português/gramática)
                # Só verifica ATENÇÃO, INDICAÇÃO, ADVERTÊNCIA e a linha de referência/nome —
                # ignora dados do importador/solicitante/CNPJ/SAC (informação do cliente).
                _texto_etiqueta_completo = etiq.get('texto_completo', '')
                _trechos_relevantes = _extrair_trechos_para_ortografia(_texto_etiqueta_completo, ref_etiq)
                # Vocabulário conhecido do item = tudo que já vem validado no Excel
                # (nome + marca + referência). Assim palavras de marca (ex: "FOR KIDS")
                # nunca são marcadas como erro de escrita.
                _texto_vocab_item = " ".join([
                    (item_excel.get('nome', '') or ''),
                    (item_excel.get('marca', '') or ''),
                    (item_excel.get('referencia', '') or ''),
                    (ref_etiq or ''),
                ]).lower()
                _palavras_conhecidas_item = set(
                    _re.findall(r'[A-ZÀ-Üa-zà-ü]{3,}', _texto_vocab_item)
                )
                _erros_escrita = _verificar_ortografia_etiqueta(_trechos_relevantes, _palavras_conhecidas_item)
                if _erros_escrita:
                    avisos.append(
                        f"✏️ Possível erro de escrita na etiqueta (confira manualmente): {', '.join(_erros_escrita)}"
                    )

                # 9. Data de Fabricação = mês vigente (mês E ano atuais)
                _MESES_PT = {
                    'janeiro': 1, 'fevereiro': 2, 'março': 3, 'marco': 3, 'abril': 4,
                    'maio': 5, 'junho': 6, 'julho': 7, 'agosto': 8, 'setembro': 9,
                    'outubro': 10, 'novembro': 11, 'dezembro': 12,
                }
                _data_fab = etiq.get('data_fabricacao')
                _mes_etiq_txt = (etiq.get('data_fabricacao_mes') or '').strip().lower()
                _ano_etiq_txt = (etiq.get('data_fabricacao_ano') or '').strip()

                if _data_fab:
                    _agora = datetime.now(ZoneInfo("America/Sao_Paulo"))
                    _mes_atual = _agora.month
                    _ano_atual = _agora.year
                    _mes_etiq_num = _MESES_PT.get(_mes_etiq_txt)

                    if _mes_etiq_num == _mes_atual and _ano_etiq_txt == str(_ano_atual):
                        ok.append(f'Data de fabricação {_data_fab} ✅')
                    else:
                        _nomes_mes = ['', 'Janeiro','Fevereiro','Março','Abril','Maio','Junho',
                                      'Julho','Agosto','Setembro','Outubro','Novembro','Dezembro']
                        _mes_vigente_txt = f"{_nomes_mes[_mes_atual]}/{_ano_atual}"
                        erros.append(
                            f"📅 Data de fabricação fora do mês vigente: etiqueta='{_data_fab}' | esperado='{_mes_vigente_txt}'"
                        )
                else:
                    avisos.append("⚠️ Data de fabricação não encontrada na etiqueta — confira")

                # 10. Quantidade de peças (só verifica se o Excel tiver coluna QUANTIDADE)
                _qtd_excel_raw = (item_excel.get('quantidade') or '').strip()
                _qtd_etiq = etiq.get('quantidade')
                if _qtd_excel_raw and _qtd_etiq is not None:
                    try:
                        _qtd_excel_num = int(float(_qtd_excel_raw))
                    except (ValueError, TypeError):
                        _qtd_excel_num = None
                    if _qtd_excel_num is not None:
                        _qtd_etiq_fmt = formatar_quantidade(_qtd_etiq) or str(_qtd_etiq)
                        _qtd_excel_fmt = formatar_quantidade(_qtd_excel_num) or str(_qtd_excel_num)
                        if _qtd_etiq == _qtd_excel_num:
                            ok.append(f'Quantidade {_qtd_etiq_fmt} ✅')
                        else:
                            erros.append(
                                f"Quantidade divergente: etiqueta='{_qtd_etiq_fmt}' | excel='{_qtd_excel_fmt}'"
                            )

                # 10b. Quantidade do Excel existe mas a etiqueta não foi lida
                if _qtd_excel_raw and _qtd_etiq is None:
                    avisos.append(f"⚠️ Quantidade não lida na etiqueta (Excel: {_qtd_excel_raw}) — confira")

                # 11. Peças no nome do produto ("C/ 72 PÇS") x Quantidade impressa na etiqueta
                _m_pc_ex = _re.search(r'C/\s*(\d+)\s*P[ÇC]S', (item_excel.get('nome', '') or '').upper())
                _m_pc_ref = _re.search(r'C/\s*(\d+)\s*P[ÇC]S', (ref_etiq or '').upper())
                if _qtd_etiq is not None:
                    for _m_pc, _onde in ((_m_pc_ex, 'nome do Excel'), (_m_pc_ref, 'nome na etiqueta')):
                        if not _m_pc:
                            continue
                        _n_pc = int(_m_pc.group(1))
                        if _n_pc != _qtd_etiq:
                            _msg_pc = (f"Peças divergentes: Quantidade da etiqueta={_qtd_etiq} | {_onde}=C/ {_n_pc} PÇS")
                            if _qtd_etiq > 1:
                                erros.append(_msg_pc)
                            elif _n_pc > 1:
                                avisos.append("⚠️ " + _msg_pc + " — confira")

                # ---- Prova real: dados brutos lado a lado para conferência manual ----
                prova_real = {
                    'cod_barras_excel': cod_excel or '—',
                    'cod_barras_etiqueta': ', '.join(cods_lidos) if cods_lidos else '—',
                    'registro_excel': registro_excel or '—',
                    'registro_etiqueta': registro_etiq or '—',
                }

                resultados.append({
                    'ref': ref_etiq,
                    'status': '✅' if not erros and not avisos else ('⚠️' if not erros else '❌'),
                    'erros': erros,
                    'ok': ok,
                    'avisos': avisos,
                    'prova_real': prova_real,
                    'duplicada': ref_etiq in _refs_duplicadas,
                })

            if modo_lote:
                _docx_corrigido = None
                if gerar_corrigido and any(
                    any(('Data de fabricação' in e and 'esperado=' in e) or 'Registro divergente' in e
                        or 'Indicativo:' in e or 'Restritivo:' in e for e in r.get('erros', []))
                    for r in resultados
                ):
                    try:
                        _docx_corrigido, _ = _gerar_word_corrigido(
                            _docx_bytes_global, resultados, etiquetas_word, itens_excel
                        )
                    except Exception:
                        _docx_corrigido = None
                return {
                    'resultados': resultados,
                    'etiquetas_word': etiquetas_word,
                    'itens_excel': itens_excel,
                    'refs_duplicadas': _refs_duplicadas,
                    'docx_corrigido': _docx_corrigido,
                }

            # ---- Exibir resultados ----
            total_ok = sum(1 for r in resultados if r['status'] == '✅')
            total_err = sum(1 for r in resultados if r['status'] == '❌')
            total_aviso = sum(1 for r in resultados if r['status'] == '⚠️')

            col_r1, col_r2, col_r3, col_r4 = st.columns(4)
            col_r1.metric("Total conferidas", len(resultados))
            col_r2.metric("✅ OK", total_ok)
            col_r3.metric("⚠️ Confira manualmente", total_aviso)
            col_r4.metric("❌ Com problemas", total_err)

            # ---- Botão: Word com correções automáticas ----
            _tem_erros_corrigiveis = any(
                any(
                    ('Data de fabricação' in e and 'esperado=' in e)
                    or 'Registro divergente' in e
                    or 'Indicativo:' in e
                    or 'Restritivo:' in e
                    for e in r.get('erros', [])
                )
                for r in resultados
            )

            if _tem_erros_corrigiveis:
                st.info(
                    "✏️ Foram encontrados erros que podem ser corrigidos automaticamente "
                    "(data, registro, indicativo, restritivo). "
                    "Código de barras e imagens **não são corrigidos** — sinalizados apenas."
                )
                if st.button("📥 Gerar Word com correções automáticas", key="btn_gerar_word_corrigido", type="primary"):
                    try:
                        _bytes_corr, _log_corr = _gerar_word_corrigido(
                            _docx_bytes_global, resultados, etiquetas_word, itens_excel
                        )
                        st.download_button(
                            "⬇️ Baixar Word corrigido",
                            _bytes_corr,
                            "etiquetas_corrigidas.docx",
                            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                            key="dl_word_corrigido"
                        )
                        if _log_corr:
                            with st.expander(f"📋 {len(_log_corr)} substituição(ões) aplicada(s)", expanded=False):
                                for _lc in _log_corr:
                                    st.caption(_lc)
                        else:
                            st.warning("Nenhuma substituição foi aplicada (os campos podem estar em imagens, não em texto).")
                    except Exception as _ec:
                        st.error(f"Erro ao gerar Word corrigido: {_ec}")
                        import traceback as _tb
                        st.code(_tb.format_exc())

            st.divider()

            # Filtro
            filtro_conf = st.radio(
                "Mostrar:",
                ["Todas", "Apenas com erro", "Apenas OK"],
                horizontal=True,
                key="filtro_conferencia"
            )

            for r in resultados:
                if filtro_conf == "Apenas com erro" and r['status'] == '✅':
                    continue
                if filtro_conf == "Apenas OK" and r['status'] != '✅':
                    continue

                _dup_badge = "  🔁 DUPLICADA" if r.get('duplicada') else ""
                with st.expander(f"{r['status']} {r['ref'][:70]}{_dup_badge}"):
                    if r['erros']:
                        for e in r['erros']:
                            st.error(f"❌ {e}")
                    if r.get('avisos'):
                        for a in r['avisos']:
                            st.warning(a)
                    if r['ok']:
                        for o in r['ok']:
                            st.success(o)
                    if not r['erros'] and not r['ok'] and not r.get('avisos'):
                        st.info("Sem dados suficientes para conferir")

                    pr = r.get('prova_real')
                    if pr:
                        st.markdown("**🔍 Prova real (conferência manual)**")
                        pcol1, pcol2 = st.columns(2)
                        with pcol1:
                            st.caption("Código de barras — Excel")
                            st.code(pr['cod_barras_excel'])
                            st.caption("Registro — Excel")
                            st.code(pr['registro_excel'])
                        with pcol2:
                            st.caption("Código de barras — Etiqueta")
                            st.code(pr['cod_barras_etiqueta'])
                            st.caption("Registro — Etiqueta")
                            st.code(pr['registro_etiqueta'])

        except Exception as e:
            st.error(f"Erro ao processar: {e}")
            import traceback
            st.code(traceback.format_exc())
            if modo_lote:
                return {'erro': f"{type(e).__name__}: {e}", 'trace': traceback.format_exc()}


if _is_active("etiquetas"):
    st.title("🏷️ Conferência de Etiquetas")
    st.caption("Confere automaticamente se as etiquetas do Word batem com os dados do Excel ORDER LIST.")

    col_et1, col_et2 = st.columns(2)
    with col_et1:
        excel_etiqueta = st.file_uploader(
            "📊 Excel ORDER LIST",
            type=["xlsx", "xls"],
            key="excel_order_list"
        )
    with col_et2:
        word_etiqueta = st.file_uploader(
            "📄 Word com etiquetas",
            type=["docx"],
            key="word_etiquetas"
        )

    if excel_etiqueta and word_etiqueta:
        debug_manual = st.checkbox("🐛 Modo debug (mostrar detalhes técnicos de extração)", key="debug_etiquetas")
        _conferencia_core(excel_etiqueta, word_etiqueta, debug_manual)


# ==========================================
# ABA CONFERÊNCIA DE ETIQUETAS EM LOTE (vários Word de uma vez)
# Usa _conferencia_core — o MESMO código da conferência normal — uma vez por arquivo.
# ==========================================

if _is_active("etiquetas_lote"):
    st.title("📑 Conferência de Etiquetas em Lote")
    st.caption(
        "Confere vários Word (um por lote) de uma vez contra o(s) Excel ORDER LIST. "
        "Usa exatamente as mesmas regras da aba **Etiquetas** (marca, idade, chorão, pilha, "
        "código de barras, registro, ortografia, data, quantidade)."
    )

    _lt_c1, _lt_c2 = st.columns(2)
    with _lt_c1:
        _lt_excels = st.file_uploader(
            "📊 Excel ORDER LIST (um ou mais)", type=["xlsx", "xls"],
            accept_multiple_files=True, key="lote_excels"
        )
    with _lt_c2:
        _lt_words = st.file_uploader(
            "📄 Word com etiquetas (vários arquivos — um por lote)", type=["docx"],
            accept_multiple_files=True, key="lote_words"
        )
    _lt_corr = st.checkbox(
        "📥 Gerar também o Word corrigido de cada arquivo (só quando houver erro corrigível)",
        key="lote_gerar_corrigido"
    )

    _lt_sig = (
        tuple((f.name, f.size) for f in (_lt_excels or [])),
        tuple((f.name, f.size) for f in (_lt_words or [])),
        bool(_lt_corr),
    )

    def _lt_detectar_lote(_etiquetas):
        _achados = []
        for _e in _etiquetas:
            _m = re.search(r'LOTE\s*[:：]\s*([A-Za-z0-9][A-Za-z0-9\-_/]*)', _e.get('texto_completo', '') or '', re.IGNORECASE)
            _lote_txt = _m.group(1).rstrip('/-_') if _m else ''
            if _lote_txt and _lote_txt not in _achados:
                _achados.append(_lote_txt)
        return _achados

    if _lt_excels and _lt_words:
        if st.button(f"▶ Conferir {len(_lt_words)} arquivo(s)", type="primary", key="lote_btn_conferir"):
            import time as _time_lt
            _lt_arquivos = []
            _lt_itens_cache = None
            _lt_cache = st.session_state.setdefault('lote_cache', {})
            _lt_sig_excel = tuple((f.name, f.size) for f in _lt_excels) + (bool(_lt_corr),)
            _lt_barra = st.progress(0.0, text="Preparando...")
            _lt_t0 = _time_lt.time()
            for _i, _wf in enumerate(_lt_words):
                _lt_barra.progress(_i / len(_lt_words),
                                   text=f"Conferindo {_i + 1} de {len(_lt_words)}: {_wf.name}")
                _t_ini = _time_lt.time()
                _ck = (_lt_sig_excel, _wf.name, _wf.size)
                if _ck in _lt_cache and not _lt_cache[_ck].get('erro'):
                    _ret = _lt_cache[_ck]
                    _lt_itens_cache = _ret.get('itens_excel') or _lt_itens_cache
                    _lt_arquivos.append(_ret)
                    st.caption(f"♻️ {_wf.name} — já conferido antes (resultado reaproveitado)")
                    st.session_state['lote_conf'] = {'sig': _lt_sig, 'arquivos': list(_lt_arquivos), 'parcial': True,
                                                     'tempo_total': _time_lt.time() - _lt_t0}
                    continue
                with st.status(f"{_wf.name}", expanded=False) as _lt_st:
                    try:
                        _ret = _conferencia_core(
                            list(_lt_excels), _wf, False, modo_lote=True,
                            itens_excel_pre=_lt_itens_cache, gerar_corrigido=bool(_lt_corr)
                        )
                    except Exception as _exc:
                        import traceback as _tb_lt
                        _ret = {'erro': f"{type(_exc).__name__}: {_exc}", 'trace': _tb_lt.format_exc()}
                    if not _ret:
                        _ret = {'erro': "A conferência não devolveu resultado."}
                    if _ret.get('erro'):
                        _lt_st.update(label=f"❌ {_wf.name} — erro", state="error")
                    else:
                        _lt_itens_cache = _ret.get('itens_excel') or _lt_itens_cache
                        _rs = _ret['resultados']
                        _lt_st.update(
                            label=f"{_wf.name} — {len(_rs)} etiquetas | ✅ {sum(1 for r in _rs if r['status'] == '✅')} "
                                  f"| ⚠️ {sum(1 for r in _rs if r['status'] == '⚠️')} "
                                  f"| ❌ {sum(1 for r in _rs if r['status'] == '❌')}",
                            state="complete")
                _ret['nome'] = _wf.name
                _ret['tempo'] = _time_lt.time() - _t_ini
                _ret['lotes'] = _lt_detectar_lote(_ret.get('etiquetas_word', [])) if not _ret.get('erro') else []
                _lt_arquivos.append(_ret)
                if not _ret.get('erro'):
                    _lt_cache[_ck] = _ret
                st.session_state['lote_conf'] = {'sig': _lt_sig, 'arquivos': list(_lt_arquivos), 'parcial': True,
                                                 'tempo_total': _time_lt.time() - _lt_t0}
            _lt_barra.progress(1.0, text="Concluído")
            st.session_state['lote_conf'] = {'sig': _lt_sig, 'arquivos': _lt_arquivos, 'parcial': False,
                                             'tempo_total': _time_lt.time() - _lt_t0}
            _lt_barra.empty()

    _lt_estado = st.session_state.get('lote_conf')
    if _lt_estado:
        if _lt_estado['sig'] != _lt_sig:
            st.warning("⚠️ Os arquivos enviados mudaram desde a última conferência. Os resultados abaixo são da conferência anterior — "
                       "clique em **Conferir** para refazer.")
        if _lt_estado.get('parcial'):
            st.warning("⚠️ Conferência interrompida antes de terminar todos os arquivos — resultados parciais.")

        _lt_arqs = _lt_estado['arquivos']
        _lt_ok_arqs = [a for a in _lt_arqs if not a.get('erro')]
        _lt_todos = [r for a in _lt_ok_arqs for r in a['resultados']]
        _lt_n_ok = sum(1 for r in _lt_todos if r['status'] == '✅')
        _lt_n_av = sum(1 for r in _lt_todos if r['status'] == '⚠️')
        _lt_n_er = sum(1 for r in _lt_todos if r['status'] == '❌')

        st.divider()
        _m1, _m2, _m3, _m4, _m5 = st.columns(5)
        _m1.metric("Arquivos", len(_lt_arqs))
        _m2.metric("Etiquetas conferidas", len(_lt_todos))
        _m3.metric("✅ OK", _lt_n_ok)
        _m4.metric("⚠️ Confira manualmente", _lt_n_av)
        _m5.metric("❌ Com problemas", _lt_n_er)
        st.caption(f"⏱️ Tempo total: {_lt_estado.get('tempo_total', 0):.0f}s")

        for _a in _lt_arqs:
            if _a.get('erro'):
                st.error(f"❌ **{_a['nome']}** — não consegui conferir: {_a['erro']}")

        # ---- Resumo por arquivo ----
        import pandas as _pd_lt
        _linhas_resumo = []
        for _a in _lt_ok_arqs:
            _rs = _a['resultados']
            _linhas_resumo.append({
                "Arquivo": _a['nome'],
                "Lote impresso": ", ".join(_a.get('lotes') or []) or "—",
                "Etiquetas": len(_rs),
                "✅ OK": sum(1 for r in _rs if r['status'] == '✅'),
                "⚠️ Conferir": sum(1 for r in _rs if r['status'] == '⚠️'),
                "❌ Problemas": sum(1 for r in _rs if r['status'] == '❌'),
                "🔁 Duplicadas": len(_a.get('refs_duplicadas') or {}),
                "Situação": "✅ Tudo OK" if _rs and all(r['status'] == '✅' for r in _rs)
                            else ("❌ Tem problemas" if any(r['status'] == '❌' for r in _rs) else "⚠️ Conferir"),
                "Tempo (s)": round(_a.get('tempo', 0)),
            })
        if _linhas_resumo:
            st.markdown("#### 📋 Resumo por arquivo / lote")
            st.dataframe(_pd_lt.DataFrame(_linhas_resumo), use_container_width=True, hide_index=True)

        # ---- Verificações entre arquivos ----
        _refs_por_arquivo = {}
        for _a in _lt_ok_arqs:
            for _e in _a.get('etiquetas_word', []):
                _rf = _e.get('referencia', '')
                if _rf:
                    _refs_por_arquivo.setdefault(_rf, []).append(_a['nome'])
        _em_varios = {rf: sorted(set(ns)) for rf, ns in _refs_por_arquivo.items() if len(set(ns)) > 1}
        if _em_varios:
            with st.expander(f"🔁 {len(_em_varios)} referência(s) aparecem em mais de um arquivo", expanded=False):
                for _rf, _ns_arq in _em_varios.items():
                    st.caption(f"• `{_rf}` — {', '.join(_ns_arq)}")

        _itens_ref = {}
        for _a in _lt_ok_arqs:
            if _a.get('itens_excel'):
                _itens_ref = _a['itens_excel']
                break
        if _itens_ref and not _lt_estado.get('parcial'):
            _refs_etq = list(_refs_por_arquivo.keys())
            _sem_etiqueta = [
                rx for rx in _itens_ref
                if not any(rx.upper() == re_.upper() or re_.upper() in rx.upper() or rx.upper() in re_.upper()
                           for re_ in _refs_etq)
            ]
            if _sem_etiqueta:
                with st.expander(f"📭 {len(_sem_etiqueta)} item(ns) do Excel sem etiqueta em nenhum arquivo", expanded=False):
                    for _rx in _sem_etiqueta:
                        st.caption(f"• {_rx[:100]}")

        # ---- Conferência por LOTE: coluna LOTE do Excel x nome de cada arquivo Word ----
        _linhas_por_lote = []
        _itens_lote_ref = {}
        for _a in _lt_ok_arqs:
            if _a.get('itens_excel'):
                _itens_lote_ref = _a['itens_excel']
                break
        _tem_col_lote = any((_it.get('lote') or '').strip() for _it in _itens_lote_ref.values())
        if _itens_lote_ref and not _tem_col_lote:
            st.caption("ℹ️ O Excel não tem a coluna **LOTE** preenchida — por isso não confiro se cada Word tem as etiquetas "
                       "do seu lote. Adicione a coluna LOTE no Excel para ativar essa conferência.")
        if _itens_lote_ref and _tem_col_lote and not _lt_estado.get('parcial'):
            def _nz_lote(_x):
                return re.sub(r'[^A-Z0-9]', '', str(_x or '').upper())

            _lotes_excel = {}
            _sem_lote_excel = []
            for _rx, _it in _itens_lote_ref.items():
                _lt_v = (_it.get('lote') or '').strip()
                if not _lt_v:
                    _sem_lote_excel.append(_rx)
                    continue
                _lotes_excel.setdefault(_nz_lote(_lt_v), (_lt_v, []))[1].append(_rx)

            def _achar_ref_excel(_ref):
                if _ref in _itens_lote_ref:
                    return _ref
                for _rx in _itens_lote_ref:
                    if _ref.upper() in _rx.upper() or _rx.upper() in _ref.upper():
                        return _rx
                return None

            _lotes_com_arquivo = set()
            _detalhes_lote = []
            for _a in _lt_ok_arqs:
                _stem = re.sub(r'\.docx$', '', _a['nome'], flags=re.IGNORECASE)
                _nstem = _nz_lote(_stem)
                _cands = [k for k in _lotes_excel if k and (k == _nstem or k in _nstem)]
                _chave = max(_cands, key=len) if _cands else None
                if not _chave:
                    _linhas_por_lote.append({"Lote": "—", "Arquivo": _a['nome'], "Esperadas": "—", "Encontradas": "—",
                                             "Faltando": "—", "De outro lote": "—",
                                             "Situação": "⚠️ Nome do arquivo não corresponde a nenhum lote do Excel"})
                    continue
                _lotes_com_arquivo.add(_chave)
                _lote_orig, _refs_esp = _lotes_excel[_chave]
                _esperadas = set(_refs_esp)
                _achadas, _de_outro = set(), []
                for _e in _a.get('etiquetas_word', []):
                    _rf = _e.get('referencia', '')
                    if not _rf:
                        continue
                    _rx = _achar_ref_excel(_rf)
                    if _rx is None:
                        continue  # referência fora do Excel: já aparece como erro na conferência da etiqueta
                    if _rx in _esperadas:
                        _achadas.add(_rx)
                    else:
                        _de_outro.append((_rx, (_itens_lote_ref[_rx].get('lote') or '(sem lote)')))
                _faltando = sorted(_esperadas - _achadas)
                _ok_lote = not _faltando and not _de_outro
                _linhas_por_lote.append({
                    "Lote": _lote_orig, "Arquivo": _a['nome'], "Esperadas": len(_esperadas), "Encontradas": len(_achadas),
                    "Faltando": len(_faltando), "De outro lote": len(_de_outro),
                    "Situação": "✅ Lote completo e certo" if _ok_lote else "❌ Lote com problema",
                })
                if not _ok_lote:
                    _detalhes_lote.append((_lote_orig, _a['nome'], _faltando, _de_outro))

            _lotes_sem_arquivo = [v[0] for k, v in _lotes_excel.items() if k not in _lotes_com_arquivo]
            for _l_sem in _lotes_sem_arquivo:
                _linhas_por_lote.append({"Lote": _l_sem, "Arquivo": "(nenhum arquivo enviado)",
                                         "Esperadas": len(_lotes_excel[_nz_lote(_l_sem)][1]), "Encontradas": 0,
                                         "Faltando": len(_lotes_excel[_nz_lote(_l_sem)][1]), "De outro lote": 0,
                                         "Situação": "❌ Lote do Excel sem arquivo Word"})

            st.markdown("#### 📦 Conferência por lote")
            st.caption("Compara a coluna **LOTE** do Excel com o nome de cada Word: o arquivo precisa ter todas as etiquetas "
                       "do seu lote e nenhuma de outro lote.")
            _n_lote_ok = sum(1 for l in _linhas_por_lote if l["Situação"].startswith("✅"))
            _n_lote_pb = len(_linhas_por_lote) - _n_lote_ok
            if _n_lote_pb:
                st.error(f"❌ {_n_lote_pb} lote(s)/arquivo(s) com problema de {len(_linhas_por_lote)}.")
            else:
                st.success(f"✅ Os {len(_linhas_por_lote)} lotes estão completos e cada etiqueta está no arquivo certo.")
            _df_por_lote = _pd_lt.DataFrame(_linhas_por_lote)
            for _col_n in ("Esperadas", "Encontradas", "Faltando", "De outro lote"):
                _df_por_lote[_col_n] = _df_por_lote[_col_n].astype(str)
            st.dataframe(_df_por_lote, use_container_width=True, hide_index=True)
            for _lo, _ar, _fa, _do in _detalhes_lote:
                with st.expander(f"❌ Lote {_lo} — {_ar}", expanded=False):
                    if _fa:
                        st.error(f"Faltam {len(_fa)} etiqueta(s) deste lote no arquivo:")
                        for _x in _fa:
                            st.caption(f"• {_x[:100]}")
                    if _do:
                        st.error(f"Há {len(_do)} etiqueta(s) de OUTRO lote neste arquivo:")
                        for _x, _lx in _do:
                            st.caption(f"• {_x[:90]} — pertence ao lote **{_lx}**")
            if _sem_lote_excel:
                st.warning(f"⚠️ {len(_sem_lote_excel)} item(ns) do Excel estão sem lote preenchido e não entram nessa conferência.")

        # ---- Relatório em Excel + Words corrigidos ----
        _linhas_det = []
        for _a in _lt_ok_arqs:
            for _r in _a['resultados']:
                _linhas_det.append({
                    "Arquivo": _a['nome'],
                    "Lote impresso": ", ".join(_a.get('lotes') or []) or "—",
                    "Referência": _r['ref'],
                    "Status": _r['status'],
                    "Duplicada": "sim" if _r.get('duplicada') else "",
                    "Erros": " | ".join(_r.get('erros', [])),
                    "Avisos": " | ".join(_r.get('avisos', [])),
                    "Código de barras (Excel)": (_r.get('prova_real') or {}).get('cod_barras_excel', ''),
                    "Código de barras (etiqueta)": (_r.get('prova_real') or {}).get('cod_barras_etiqueta', ''),
                    "Registro (Excel)": (_r.get('prova_real') or {}).get('registro_excel', ''),
                    "Registro (etiqueta)": (_r.get('prova_real') or {}).get('registro_etiqueta', ''),
                })
        _dl1, _dl2 = st.columns(2)
        if _linhas_det:
            from io import BytesIO as _Bio_lt
            _buf_x = _Bio_lt()
            with _pd_lt.ExcelWriter(_buf_x, engine="openpyxl") as _xw:
                _pd_lt.DataFrame(_linhas_resumo).to_excel(_xw, sheet_name="Resumo", index=False)
                if _linhas_por_lote:
                    _pd_lt.DataFrame(_linhas_por_lote).to_excel(_xw, sheet_name="Por lote", index=False)
                _pd_lt.DataFrame(_linhas_det).to_excel(_xw, sheet_name="Detalhes", index=False)
                _so_prob = [l for l in _linhas_det if l["Status"] != "✅"]
                _pd_lt.DataFrame(_so_prob).to_excel(_xw, sheet_name="Só problemas", index=False)
            _dl1.download_button("⬇️ Baixar relatório (Excel)", _buf_x.getvalue(), "conferencia_em_lote.xlsx",
                                 "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                 key="lote_dl_relatorio")
        _corrigidos = [(a['nome'], a['docx_corrigido']) for a in _lt_ok_arqs if a.get('docx_corrigido')]
        if _corrigidos:
            import zipfile as _zf_lt
            from io import BytesIO as _Bio_lt2
            _buf_z = _Bio_lt2()
            with _zf_lt.ZipFile(_buf_z, "w", _zf_lt.ZIP_DEFLATED) as _zz:
                for _nm, _bt in _corrigidos:
                    _zz.writestr(re.sub(r'\.docx$', '', _nm, flags=re.IGNORECASE) + "_corrigido.docx", _bt)
            _dl2.download_button(f"⬇️ Baixar {len(_corrigidos)} Word(s) corrigido(s) (.zip)", _buf_z.getvalue(),
                                 "etiquetas_corrigidas.zip", "application/zip", key="lote_dl_corrigidos")

        # ---- Detalhes: mesmas informações da conferência normal ----
        if _lt_ok_arqs:
            st.divider()
            st.markdown("#### 🔎 Detalhes — o que está errado e o que conferir manualmente")
            st.caption("❌ = erro (a etiqueta diverge do Excel) · ⚠️ = confira manualmente (ex.: registro não lido pelo OCR, "
                       "possível erro de escrita) · ✅ = tudo certo")
            _dc1, _dc2 = st.columns([2, 1])
            _TODOS_ARQ = "📋 Todos os arquivos"
            _nomes_arq = [_TODOS_ARQ] + [a['nome'] for a in _lt_ok_arqs]
            _sel_arq = _dc1.selectbox("Arquivo", _nomes_arq, key="lote_sel_arquivo")
            _filtro_lt = _dc2.radio("Mostrar:", ["Apenas com erro", "Todas", "Apenas OK"], horizontal=True, key="lote_filtro")
            _alvo_arqs = _lt_ok_arqs if _sel_arq == _TODOS_ARQ else [a for a in _lt_ok_arqs if a['nome'] == _sel_arq]
            _LIMITE_PAINEIS = 150
            _mostrados = 0
            _ocultos = 0
            for _arq_sel in _alvo_arqs:
                if _arq_sel.get('refs_duplicadas'):
                    st.error(f"🔁 {_arq_sel['nome']}: {len(_arq_sel['refs_duplicadas'])} referência(s) duplicada(s): "
                             + ", ".join(f"`{k}` ({v}×)" for k, v in _arq_sel['refs_duplicadas'].items()))
                _lote_txt = ", ".join(_arq_sel.get('lotes') or [])
                for _r in _arq_sel['resultados']:
                    if _filtro_lt == "Apenas com erro" and _r['status'] == '✅':
                        continue
                    if _filtro_lt == "Apenas OK" and _r['status'] != '✅':
                        continue
                    if _mostrados >= _LIMITE_PAINEIS:
                        _ocultos += 1
                        continue
                    _mostrados += 1
                    _dup_b = "  🔁 DUPLICADA" if _r.get('duplicada') else ""
                    _origem_b = f"  — {_arq_sel['nome']}" + (f" (lote impresso {_lote_txt})" if _lote_txt else "") if _sel_arq == _TODOS_ARQ else ""
                    with st.expander(f"{_r['status']} {_r['ref'][:70]}{_dup_b}{_origem_b}"):
                        for _e in _r['erros']:
                            st.error(f"❌ {_e}")
                        for _av in _r.get('avisos', []):
                            st.warning(_av)
                        for _o in _r['ok']:
                            st.success(_o)
                        if not _r['erros'] and not _r['ok'] and not _r.get('avisos'):
                            st.info("Sem dados suficientes para conferir")
                        _pr = _r.get('prova_real')
                        if _pr:
                            st.markdown("**🔍 Prova real (conferência manual)**")
                            _p1, _p2 = st.columns(2)
                            with _p1:
                                st.caption("Código de barras — Excel")
                                st.code(_pr['cod_barras_excel'])
                                st.caption("Registro — Excel")
                                st.code(_pr['registro_excel'])
                            with _p2:
                                st.caption("Código de barras — Etiqueta")
                                st.code(_pr['cod_barras_etiqueta'])
                                st.caption("Registro — Etiqueta")
                                st.code(_pr['registro_etiqueta'])
            if _ocultos:
                st.info(f"Mostrando os primeiros {_LIMITE_PAINEIS} painéis; há mais {_ocultos} que não aparecem aqui. "
                        f"Escolha um arquivo específico, ou baixe o relatório em Excel acima com tudo.")
            if _mostrados == 0 and not _ocultos:
                st.success("Nada para mostrar com esse filtro.")

        if st.button("🗑️ Limpar resultados", key="lote_btn_limpar"):
            st.session_state.pop('lote_conf', None)
            st.session_state.pop('lote_cache', None)
            st.rerun()


# ==========================================
# GERAR ETIQUETAS POR LOTE — um Excel com coluna LOTE -> um Word por lote
# Usa _gerar_lote_etiquetas (o MESMO motor da aba Gerar etiquetas), uma vez por lote.
# ==========================================

if _is_active("gerar_lote"):
    st.title("🗂️ Gerar Etiquetas por Lote")
    st.caption(
        "Suba UM Excel com todas as etiquetas e uma coluna **LOTE**. O sistema gera um Word para cada valor "
        "dessa coluna, com esse nome, contendo só as etiquetas dele. A coluna LOTE só separa os arquivos — "
        "o campo **Lote:** impresso na etiqueta é a data (ex: 202607), informado abaixo. "
        "Usa o mesmo motor da aba Gerar Etiquetas. O registro vem sempre do Excel."
    )

    _GL_TIPOS = {"padrao": "Padrão", "pilha": "C/ Pilha", "maquiagem": "Maquiagem", "massa": "Massa de Modelar"}
    _GL_TIPO_POR_ROTULO = {v: k for k, v in _GL_TIPOS.items()}
    _GL_SELO_POR_ROTULO = {v: k for k, v in _VARIANTES_SELO_VALIDAS.items()}

    def _gl_remover_desenhos(_b):
        """Tira desenhos/fotos do .xlsx (algumas fotos colam e quebram o openpyxl)."""
        import zipfile as _zf, re as _r, io as _io
        try:
            with _zf.ZipFile(_io.BytesIO(_b)) as _zin:
                if not any(n.startswith("xl/drawings/") for n in _zin.namelist()):
                    return _b
                _out = _io.BytesIO()
                with _zf.ZipFile(_out, "w", _zf.ZIP_DEFLATED) as _zout:
                    for _it in _zin.infolist():
                        _n = _it.filename
                        if _n.startswith("xl/drawings/") or _n.startswith("xl/media/"):
                            continue
                        _d = _zin.read(_n)
                        if _n.startswith("xl/worksheets/sheet") and _n.endswith(".xml"):
                            _d = _r.sub(rb'<drawing[^>]*/>', b'', _d)
                        elif _n.startswith("xl/worksheets/_rels/") and _n.endswith(".rels"):
                            _d = _r.sub(rb'<Relationship[^>]*Type="[^"]*?/drawing"[^>]*/>', b'', _d)
                        elif _n == "[Content_Types].xml":
                            _d = _r.sub(rb'<Override[^>]*PartName="/xl/drawings/[^"]*"[^>]*/>', b'', _d)
                            _d = _r.sub(rb'<Override[^>]*PartName="/xl/media/[^"]*"[^>]*/>', b'', _d)
                        _zout.writestr(_it, _d)
                return _out.getvalue()
        except Exception:
            return _b

    def _gl_ler_excel(_file_bytes, _nome):
        """Lê o Packing List e devolve (itens, erro). Cada item traz também o 'lote'."""
        import tempfile as _tmp, os as _os, glob as _glob, shutil as _sh, io as _io
        from openpyxl import load_workbook as _lwb
        _dir = _tmp.mkdtemp(prefix="gl_xls_")
        try:
            _path = _os.path.join(_dir, re.sub(r'[\\/:*?"<>|]', '_', _nome))
            with open(_path, "wb") as _f:
                _f.write(_file_bytes)
            if _nome.lower().endswith(".xls"):
                try:
                    _run_com_prazo([_localizar_soffice(), "--headless", "--convert-to", "xlsx", "--outdir", _dir, _path,
                                    f"-env:UserInstallation={_montar_uri_perfil(_os.path.join(_dir, 'lo'))}"], 120)
                except Exception:
                    pass
                _x = _glob.glob(_os.path.join(_dir, "*.xlsx"))
                if _x:
                    _path = _x[0]
            try:
                _wb = _lwb(_path, data_only=True)
            except Exception:
                with open(_path, "rb") as _f:
                    _wb = _lwb(_io.BytesIO(_gl_remover_desenhos(_f.read())), data_only=True)
            _ws = _wb.active
            _CORES = ("00CCFF", "00B0F0")
            _linhas = list(_ws.iter_rows(min_row=1, max_row=min(30, _ws.max_row)))
            _azul_com_ref, _azul_qualquer, _ref_texto = None, None, None
            for _i, _lin in enumerate(_linhas):
                _tem_ref = any("REFERENCIA" in str(c.value).upper() for c in _lin if c.value)
                _azul = any(
                    cor in str(getattr(getattr(c.fill, "fgColor", None), "rgb", "") or "").upper()
                    for c in _lin for cor in _CORES
                )
                if _azul and _tem_ref:
                    _azul_com_ref = _i
                elif _azul and _azul_qualquer is None:
                    _azul_qualquer = _i
                if _tem_ref and _ref_texto is None:
                    _ref_texto = _i
            _idx = _azul_com_ref if _azul_com_ref is not None else (_ref_texto if _ref_texto is not None else _azul_qualquer)
            if _idx is None:
                return None, "Não encontrei o cabeçalho (coluna REFERENCIA) nas primeiras 30 linhas."
            _rows = list(_ws.iter_rows(values_only=True))
            _hdr = [str(h).strip().upper() if h else "" for h in _rows[_idx]]

            def _ci(_nome_col, _exato=False):
                if _exato:
                    for _j, _h in enumerate(_hdr):
                        if _h == _nome_col:
                            return _j
                for _j, _h in enumerate(_hdr):
                    if _nome_col in _h:
                        return _j
                return None

            _cols = {k: _ci(k) for k in ['REFERENCIA', 'MARCA', 'CÓDIGO DE BARRAS', 'NOME', 'FABRICA', 'FAMILIA',
                                          'REGISTRO', 'QTD', 'CORDA']}
            _cols['LOTE'] = _ci('LOTE', _exato=True)
            _cols['SELO'] = _ci('SELO', _exato=True)
            if _cols['REFERENCIA'] is None:
                return None, "Não encontrei a coluna REFERENCIA."
            if _cols['LOTE'] is None:
                return None, "Não encontrei a coluna **LOTE** no cabeçalho do Excel."

            def _txt(_v):
                if _v is None:
                    return ""
                if isinstance(_v, float) and _v.is_integer():
                    return str(int(_v))
                return str(_v).strip()

            _itens = []
            for _r in _rows[_idx + 1:]:
                _ref = _r[_cols['REFERENCIA']] if _cols['REFERENCIA'] < len(_r) else None
                if not _ref or str(_ref).strip().upper() in ("REFERENCIA", ""):
                    continue

                def _g(_c):
                    _j = _cols.get(_c)
                    return _txt(_r[_j]) if _j is not None and _j < len(_r) else ""

                _itens.append({
                    'referencia_full': _g('REFERENCIA'), 'marca': _g('MARCA'),
                    'codigo_barras': _g('CÓDIGO DE BARRAS'), 'nome': _g('NOME'),
                    'fabrica': _g('FABRICA'), 'familia': _g('FAMILIA'), 'registro': _g('REGISTRO'),
                    'qtd': _g('QTD'), 'corda': _g('CORDA').upper() in ('X', 'S', 'SIM', '1', 'TRUE', 'Y', 'YES'),
                    'lote': _g('LOTE'), 'selo_txt': _g('SELO'),
                })
            if _cols['SELO'] is not None:
                for _it in _itens:
                    _it['_tem_coluna_selo'] = True
            return _itens, None
        finally:
            _sh.rmtree(_dir, ignore_errors=True)

    def _gl_titulos_padrao(_item, _tipo, _df_textos):
        """Mesma regra de textos padrão da aba Gerar etiquetas (ATENÇÃO/INDICAÇÃO/ADVERTÊNCIA...)."""
        _nome_up = str(_item.get('nome', '')).upper()
        _is18 = bool(re.search(r'\+\s*18\s*M[EÊ]S', _nome_up))
        _sem_rest = ('SEM RESTRI' in _nome_up) and not detectar_restritivo_do_nome(_item.get('nome', ''))
        _pilha = detectar_tem_pilha_do_nome(_item.get('nome', ''))
        _out = {}
        for _cat in CATEGORIAS_POR_TIPO_ETIQUETA.get(_tipo, []):
            if _df_textos.empty:
                continue
            _op = _df_textos[(_df_textos['tipo'] == _tipo) & (_df_textos['categoria'] == _cat)]
            _titulos = list(_op['titulo'])
            if not _titulos:
                continue
            if _cat == 'ATENÇÃO' and (_is18 or _sem_rest) and not _pilha:
                continue  # em branco
            _escolhido = _titulos[primeiro_titulo_sem_bolinha(_titulos, _tipo)]
            if _cat == 'ATENÇÃO' and (_is18 or _sem_rest) and _pilha:
                for _, _lin in _op.iterrows():
                    _c = str(_lin.get('conteudo', '')).upper()
                    if 'MENOR' not in _c and 'PARTE' not in _c:
                        _escolhido = _lin['titulo']
                        break
            elif _cat == 'ADVERTÊNCIA' and _tipo == 'padrao':
                _kw = ('PATINETE', 'PATINETA', 'BIKE', 'BICICLETA', 'BICICLET', 'SKATE', 'SKBOARD',
                       'TROTINETE', 'HOVERBOARD', 'MONOCICLO')
                if not any(k in _nome_up for k in _kw):
                    continue
            _out[_cat] = _escolhido
        return _out

    def _gl_selo_de_texto(_txt):
        """Texto da coluna do Excel -> chave do selo (amarelo/pb/compacto_cor/compacto_pb) ou None."""
        import unicodedata as _ud
        _t = _ud.normalize("NFKD", str(_txt or "")).encode("ascii", "ignore").decode().lower()
        _t = re.sub(r'[^a-z0-9]+', ' ', _t).strip()
        if not _t:
            return None
        _compacto = 'compact' in _t
        _pb = bool(re.search(r'\b(preto|pb|p b|bw|branco|mono|monocromatico)\b', _t))
        if _compacto:
            return "compacto_pb" if _pb else "compacto_cor"
        if _pb:
            return "pb"
        if 'amarel' in _t or 'colorid' in _t or _t in ('cor', 'colorido'):
            return "amarelo"
        return None

    def _gl_nome_arquivo(_lote, _usados):
        _base = re.sub(r'[\\/:*?"<>|\s]+', '_', _lote).strip('_') or "SEM_LOTE"
        _nome, _n = _base, 2
        while _nome.lower() in _usados:
            _nome = f"{_base}_{_n}"
            _n += 1
        _usados.add(_nome.lower())
        return f"{_nome}.docx"

    _clientes_gl = listar_clientes_etiqueta()
    if _clientes_gl.empty:
        st.warning("Nenhum cliente cadastrado. Cadastre um cliente na aba '👤 Clientes' (em Gerar Etiquetas) antes de gerar.")
    else:
        with st.container(border=True):
            st.markdown("##### 1️⃣ Dados gerais")
            _g1, _g2, _g3 = st.columns(3)
            _gl_cliente = _g1.selectbox("Cliente (importador)", _clientes_gl["apelido"].tolist(), key="gl_cliente")
            _gl_origem = _g2.text_input("Origem", value="CHINA", key="gl_origem")
            _gl_tem_sol = _g3.radio("Tem solicitante?", ["Não", "Sim", "Conta e ordem"], horizontal=True, key="gl_tem_solic",
                                    help="'Conta e ordem' = importação por conta e ordem de terceiros: preenche o solicitante e "
                                         "coloca o aviso legal (IN SFR 1.861/2018) no fim da coluna esquerda da etiqueta.")
            _gl_sol_cnpj = ""
            if _gl_tem_sol in ("Sim", "Conta e ordem"):
                _gl_sol_cnpj = st.text_input("CNPJ do solicitante", key="gl_solic_cnpj")
            _gl_conta_ordem = (_gl_tem_sol == "Conta e ordem")
            _gd1, _gd2 = st.columns(2)
            _gl_data_fab = _gd1.text_input("Data de Fabricação (a mesma para todos os arquivos)", value="",
                                           placeholder="Ex: Julho/2026", key="gl_data_fab")
            _gl_lote_digitado = _gd2.text_input(
                "Lote impresso na etiqueta (a data, ex: 202607)", value="", placeholder="Ex: 202607", key="gl_lote_etiqueta",
                help="É o campo 'Lote:' que aparece na etiqueta. Não tem relação com a coluna LOTE do Excel, "
                     "que só separa as etiquetas por arquivo. Se deixar em branco, uso o ano+mês da Data de Fabricação.")
            _MESES_GL = {'janeiro': 1, 'fevereiro': 2, 'marco': 3, 'abril': 4, 'maio': 5, 'junho': 6, 'julho': 7,
                         'agosto': 8, 'setembro': 9, 'outubro': 10, 'novembro': 11, 'dezembro': 12}
            _gl_lote_etiq = (_gl_lote_digitado or "").strip()
            if not _gl_lote_etiq and _gl_data_fab.strip():
                import unicodedata as _ud_gl
                _df_n = _ud_gl.normalize("NFKD", _gl_data_fab).encode("ascii", "ignore").decode().lower()
                _m_ano = re.search(r'(20\d{2})', _df_n)
                _m_mes = next((n for k, n in _MESES_GL.items() if k in _df_n), None)
                if _m_mes is None:
                    _m_num = re.search(r'\b(0?[1-9]|1[0-2])\b\s*[/\-]', _df_n)
                    _m_mes = int(_m_num.group(1)) if _m_num else None
                if _m_ano and _m_mes:
                    _gl_lote_etiq = f"{_m_ano.group(1)}{_m_mes:02d}"
            if _gl_lote_etiq:
                st.caption(f"🏷️ O campo **Lote:** das etiquetas vai sair como **{_gl_lote_etiq}** "
                           f"({'digitado' if _gl_lote_digitado.strip() else 'calculado da data de fabricação'}).")
            else:
                st.caption("⚠️ Informe a Data de Fabricação ou o Lote impresso — senão o campo Lote da etiqueta sai vazio.")

        with st.container(border=True):
            st.markdown("##### 2️⃣ Excel com a coluna LOTE (separa os arquivos)")
            _gl_excel = st.file_uploader("Enviar Excel do Packing List", type=["xls", "xlsx"], key="gl_excel")

        if _gl_excel is not None:
            _gl_sig = (_gl_excel.name, _gl_excel.size)
            _gl_cache = st.session_state.get('gl_itens_cache')
            if not _gl_cache or _gl_cache['sig'] != _gl_sig:
                _gl_excel.seek(0)
                _its, _err = _gl_ler_excel(_gl_excel.read(), _gl_excel.name)
                _gl_cache = {'sig': _gl_sig, 'itens': _its, 'erro': _err}
                st.session_state['gl_itens_cache'] = _gl_cache
            _gl_itens, _gl_erro = _gl_cache['itens'], _gl_cache['erro']

            if _gl_erro:
                st.error(f"❌ {_gl_erro}")
            elif not _gl_itens:
                st.error("Não encontrei nenhum item no Excel.")
            else:
                _grupos = {}
                for _i, _it in enumerate(_gl_itens):
                    _grupos.setdefault(_it['lote'], []).append(_i)
                _usados_nomes = set()
                _nomes_por_lote = {_l: _gl_nome_arquivo(_l, _usados_nomes) for _l in _grupos}
                st.success(f"✅ {len(_gl_itens)} itens em **{len(_grupos)} lote(s)**.")
                if "" in _grupos:
                    st.warning(f"⚠️ {len(_grupos[''])} item(ns) estão sem lote no Excel — vão para o arquivo "
                               f"**{_nomes_por_lote['']}**.")
                import pandas as _pd_gl
                st.dataframe(
                    _pd_gl.DataFrame([{"LOTE (Excel)": _l or "(sem lote)", "Etiquetas": len(_ix), "Arquivo gerado": _nomes_por_lote[_l]}
                                      for _l, _ix in _grupos.items()]),
                    use_container_width=True, hide_index=True)

                with st.container(border=True):
                    st.markdown("##### 3️⃣ Configuração das etiquetas")
                    st.caption("Já vem preenchido com o mesmo padrão automático da aba Gerar etiquetas "
                               "(tipo pelo nome, idade do nome, peças pela quantidade, textos padrão). "
                               "Edite na tabela só o que precisar.")
                    _gl_selo_pad = st.selectbox("Selo padrão (usado quando o Excel não informa o selo)",
                                                list(_VARIANTES_SELO_VALIDAS.values()), key="gl_selo_padrao")
                    _tem_col_selo = any(_it.get('_tem_coluna_selo') for _it in _gl_itens)
                    _selo_sem_leitura = []
                    _selo_do_excel = 0
                    _linhas = []
                    for _it in _gl_itens:
                        _ref_c, _ = separar_referencia_nome(_it['referencia_full'])
                        _det = detectar_idade_do_nome(_it['nome'])
                        try:
                            _pc = max(1, int(float(_it['qtd']))) if _it['qtd'] else 1
                        except (ValueError, TypeError):
                            _pc = 1
                        _selo_key = _gl_selo_de_texto(_it.get('selo_txt'))
                        if _selo_key:
                            _selo_rotulo = _VARIANTES_SELO_VALIDAS[_selo_key]
                            _selo_do_excel += 1
                        else:
                            _selo_rotulo = _gl_selo_pad
                            if _tem_col_selo:
                                _selo_sem_leitura.append((_ref_c, _it.get('selo_txt') or ""))
                        _linhas.append({
                            "Lote": _it['lote'] or "(sem lote)",
                            "Referência": _ref_c,
                            "Tipo": _GL_TIPOS[tipo_etiqueta_sugerido(_it)],
                            "Selo": _selo_rotulo,
                            "Peças": _pc,
                            "Idade": int(_det['numero']) if _det else 3,
                            "Unidade": (_det['unidade'] if _det else "ANOS"),
                        })
                    if _tem_col_selo:
                        st.info(f"🎯 Selo lido da coluna **SELO** do Excel em {_selo_do_excel} de {len(_gl_itens)} etiqueta(s).")
                        if _selo_sem_leitura:
                            _vazios = [r for r, t in _selo_sem_leitura if not t]
                            _estranhos = [(r, t) for r, t in _selo_sem_leitura if t]
                            if _estranhos:
                                st.warning("⚠️ Selo não reconhecido (usei o selo padrão): "
                                           + "; ".join(f"{r} → \"{t}\"" for r, t in _estranhos[:15])
                                           + (" …" if len(_estranhos) > 15 else "")
                                           + ". Escreva: amarelo, preto e branco, compacto colorido ou compacto preto e branco.")
                            if _vazios:
                                st.warning(f"⚠️ {len(_vazios)} etiqueta(s) estão com o selo em branco no Excel (usei o selo padrão): "
                                           + ", ".join(_vazios[:15]) + (" …" if len(_vazios) > 15 else ""))
                    else:
                        st.caption("ℹ️ Dica: adicione ao Excel uma coluna chamada **SELO** (amarelo / preto e branco / "
                                   "compacto colorido / compacto preto e branco) para o sistema escolher o selo de cada etiqueta.")
                    _gl_editado = st.data_editor(
                        _pd_gl.DataFrame(_linhas),
                        key=f"gl_editor_{_gl_sig[0]}_{_gl_sig[1]}_{_gl_selo_pad}",
                        hide_index=True, use_container_width=True, num_rows="fixed",
                        disabled=["Lote", "Referência"],
                        column_config={
                            "Tipo": st.column_config.SelectboxColumn("Tipo", options=list(_GL_TIPOS.values()), required=True),
                            "Selo": st.column_config.SelectboxColumn("Selo", options=list(_VARIANTES_SELO_VALIDAS.values()), required=True),
                            "Peças": st.column_config.NumberColumn("Peças", min_value=1, step=1, required=True),
                            "Idade": st.column_config.NumberColumn("Idade (nº)", min_value=0, step=1, required=True),
                            "Unidade": st.column_config.SelectboxColumn("Unidade", options=["ANOS", "MESES"], required=True),
                        })

                    # Converte os selos em segundo plano enquanto você confere a tabela
                    try:
                        _pares_bg = [(_gl_itens[_k], _GL_SELO_POR_ROTULO.get(_gl_editado.iloc[_k]["Selo"], "amarelo"))
                                     for _k in range(len(_gl_itens))]
                        _chv_bg = _chaves_selos(_pares_bg)
                        _sig_bg = hash(tuple(_chv_bg))
                        if st.session_state.get('_gl_selos_bg_sig') != _sig_bg:
                            st.session_state['_gl_selos_bg_sig'] = _sig_bg
                            _, _faltam_bg = _selos_prontos_e_faltantes(_chv_bg)
                            _agendar_selos(_faltam_bg, _localizar_soffice())
                    except Exception:
                        pass

                with st.container(border=True):
                    st.markdown("##### 4️⃣ Gerar")
                    if st.button(f"🏭 Gerar {len(_grupos)} Word(s) — um por lote", type="primary", key="gl_btn_gerar"):
                        _cli_gl = buscar_cliente_etiqueta(_gl_cliente)
                        if not _cli_gl:
                            st.error("Cliente não encontrado.")
                        else:
                            import threading as _th_gl, time as _time_gl, traceback as _tb_gl
                            _chorao_gl, _ = buscar_asset_generico("chorao")
                            _pilha_gl, _ = buscar_asset_generico("pilha")
                            _chorao18_gl, _ = buscar_asset_generico("chorao18")
                            _df_txt_gl = listar_textos_etiqueta()

                            _cfgs_por_lote = {}
                            for _l, _ix in _grupos.items():
                                _cfgs = []
                                for _k in _ix:
                                    _lin = _gl_editado.iloc[_k]
                                    _tipo_k = _GL_TIPO_POR_ROTULO.get(_lin["Tipo"], "padrao")
                                    _cfgs.append({
                                        'item': _gl_itens[_k], 'tipo': _tipo_k,
                                        'variante': _GL_SELO_POR_ROTULO.get(_lin["Selo"], "amarelo"),
                                        'pecas': int(_lin["Peças"]), 'idade_num': int(_lin["Idade"]),
                                        'idade_uni': _lin["Unidade"],
                                        'titulos_texto': _gl_titulos_padrao(_gl_itens[_k], _tipo_k, _df_txt_gl),
                                        'pilha_pos_h': 1.767, 'pilha_pos_v': 0.172,
                                        'pilha_largura_cm': 1.0, 'pilha_altura_cm': 0.95,
                                        'logo_ativo': False, 'logo_png': None,
                                        'logo_pos_h': 0.5, 'logo_pos_v': 5.0,
                                        'logo_largura_cm': 2.0, 'logo_altura_cm': 1.0,
                                        'larg_col_cm': 11.48 / 2, 'altura_linha_cm': 5.74,
                                    })
                                _cfgs_por_lote[_l] = _cfgs

                            _est = {'frac': 0.0, 'texto': 'Preparando...', 'saidas': [], 'erro': None}
                            _barra_gl = st.progress(0.0, text="Preparando...")
                            _n_lotes = len(_cfgs_por_lote)

                            def _rodar_gl(_e=_est):
                                try:
                                    for _gi, (_l, _cfgs) in enumerate(_cfgs_por_lote.items()):
                                        def _pg(_f, _t, _gi=_gi, _l=_l):
                                            _e['frac'] = (_gi + _f) / _n_lotes
                                            _e['texto'] = f"Lote {_l or '(sem lote)'} ({_gi + 1}/{_n_lotes}): {_t}"
                                        try:
                                            _res = _gerar_lote_etiquetas(
                                                _cfgs, _cli_gl, _gl_origem, _gl_sol_cnpj, _gl_data_fab, _gl_lote_etiq, "",
                                                chorao_png_bytes=_chorao_gl, pilha_png_bytes=_pilha_gl,
                                                chorao18_png_bytes=_chorao18_gl, progresso=_pg,
                                                conta_e_ordem=_gl_conta_ordem)
                                            _e['saidas'].append({'lote': _l, 'nome': _nomes_por_lote[_l], 'n': len(_cfgs),
                                                                 'docx': _res.get('docx'), 'avisos': _res.get('avisos', []),
                                                                 'erro': None})
                                        except Exception:
                                            _log_geracao("ERRO no lote " + str(_l) + ":\n" + _tb_gl.format_exc())
                                            _e['saidas'].append({'lote': _l, 'nome': _nomes_por_lote[_l], 'n': len(_cfgs),
                                                                 'docx': None, 'avisos': [],
                                                                 'erro': _tb_gl.format_exc().strip().splitlines()[-1]})
                                except Exception:
                                    _e['erro'] = _tb_gl.format_exc()

                            _th_ger_gl = _th_gl.Thread(target=_rodar_gl, daemon=True)
                            try:
                                from streamlit.runtime.scriptrunner import add_script_run_ctx as _asrc_gl
                                _asrc_gl(_th_ger_gl)
                            except Exception:
                                pass
                            _t0_gl = _time_gl.time()
                            _th_ger_gl.start()
                            while _th_ger_gl.is_alive() and (_time_gl.time() - _t0_gl) < 3600:
                                _barra_gl.progress(min(1.0, max(0.0, _est['frac'])),
                                                   text=f"{_est['texto']}  ({int(_time_gl.time() - _t0_gl)}s)")
                                _time_gl.sleep(0.3)
                            _barra_gl.empty()
                            if _th_ger_gl.is_alive():
                                st.error(f"⏱️ A geração passou de 1 hora e foi interrompida em: **{_est['texto']}**. "
                                         f"Me envie o arquivo `log_geracao.txt` (pasta do sistema).")
                            elif _est['erro']:
                                st.error("Erro ao gerar:")
                                st.code(_est['erro'])
                            else:
                                st.session_state['gl_resultado'] = {
                                    'arquivos': _est['saidas'], 'tempo': _time_gl.time() - _t0_gl,
                                    'excel': _gl_excel.name,
                                }

        _gl_res = st.session_state.get('gl_resultado')
        if _gl_res:
            st.divider()
            _arqs = _gl_res['arquivos']
            _ok_arqs = [a for a in _arqs if a.get('docx')]
            _m1, _m2, _m3 = st.columns(3)
            _m1.metric("Lotes gerados", f"{len(_ok_arqs)} de {len(_arqs)}")
            _m2.metric("Etiquetas", sum(a['n'] for a in _ok_arqs))
            _m3.metric("Avisos", sum(len(a['avisos']) for a in _ok_arqs))
            st.caption(f"⏱️ {_gl_res.get('tempo', 0):.0f}s · Excel: {_gl_res.get('excel', '')}")
            for _a in _arqs:
                if not _a.get('docx'):
                    st.error(f"❌ Lote **{_a['lote'] or '(sem lote)'}** não foi gerado: {_a.get('erro')}")
            if _ok_arqs:
                import zipfile as _zf_gl
                from io import BytesIO as _Bio_gl
                _bz = _Bio_gl()
                with _zf_gl.ZipFile(_bz, "w", _zf_gl.ZIP_DEFLATED) as _zz:
                    for _a in _ok_arqs:
                        _zz.writestr(_a['nome'], _a['docx'])
                st.download_button(f"⬇️ Baixar todos os Words ({len(_ok_arqs)}) — ZIP", _bz.getvalue(),
                                   "etiquetas_por_lote.zip", "application/zip", key="gl_dl_zip", type="primary")
                st.markdown("**Ou baixe um lote por vez:**")
                _cols_dl = st.columns(3)
                for _k, _a in enumerate(_ok_arqs):
                    _cols_dl[_k % 3].download_button(
                        f"⬇️ {_a['nome']} ({_a['n']} etiq.)", _a['docx'], _a['nome'],
                        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        key=f"gl_dl_{_k}")
                _com_avisos = [a for a in _ok_arqs if a['avisos']]
                if _com_avisos:
                    with st.expander(f"⚠️ Avisos ({sum(len(a['avisos']) for a in _com_avisos)}) em {len(_com_avisos)} lote(s)"):
                        for _a in _com_avisos:
                            st.markdown(f"**{_a['lote'] or '(sem lote)'}**")
                            for _av in _a['avisos'][:30]:
                                st.caption(_av)
            if st.button("🗑️ Limpar resultado", key="gl_btn_limpar"):
                st.session_state.pop('gl_resultado', None)
                st.rerun()


# ==========================================
# GERAR ETIQUETAS (módulo novo, em construção)
# ==========================================

if _is_active("gerar_etiquetas"):
    st.title("🎨 Gerar Etiquetas")
    st.caption("Gera as etiquetas em Word a partir do Excel: monta o selo, o código de barras e os textos de cada produto. "
               "Para um Excel com vários lotes, use a página **Gerar por Lote**.")

    with st.expander("ℹ️ Como usar (passo a passo)"):
        st.markdown("""
**Antes da primeira vez (cadastros, nas abas ao lado):**
1. **👤 Clientes (importadores)** — cadastre o importador (apelido, razão social, CNPJ, endereço, SAC).
2. **📌 Modelos de selo** — envie os modelos Word do selo (amarelo, preto e branco, compacto colorido, compacto preto e branco).
3. **📝 Textos padrão da etiqueta** — importe os textos de ATENÇÃO, INDICAÇÃO e ADVERTÊNCIA.
4. **🖼️ Assets Genéricos** — envie as imagens do chorão (-3 anos e -18 meses) e da pilha/bateria.

**Para gerar:** na aba **🏭 Gerar etiquetas**, escolha o cliente, informe a data de fabricação e o lote, envie o Excel
(o **número de registro vem da coluna REGISTRO do Excel**), confira cada item e clique em gerar. Sai um Word; para PDF, abra no Word e use "Salvar como PDF".

Importação por conta e ordem de terceiros: em "Tem solicitante?" escolha **Conta e ordem** — o aviso legal entra na etiqueta.
""")

    tab_gerar, tab_rotulagem, tab_clientes, tab_logos, tab_selos, tab_textos, tab_genericos, tab_lista = st.tabs([
        "🏭 Gerar etiquetas",
        "🏷️ Rotulagem",
        "👤 Clientes (importadores)",
        "🎨 Logos de clientes",
        "📌 Modelos de selo",
        "📝 Textos padrão da etiqueta",
        "🖼️ Assets Genéricos (chorão/pilha)",
        "📋 Ver tudo cadastrado"
    ])

    with tab_gerar:
        st.subheader("Gerar etiquetas a partir do Excel")
        st.caption("Suba o mesmo Packing List (Excel) que você usa na conferência. O sistema lê os itens e monta as etiquetas.")

        _clientes_disp = listar_clientes_etiqueta()
        if _clientes_disp.empty:
            st.warning("Nenhum cliente cadastrado. Cadastre um cliente na aba '👤 Clientes' antes de gerar.")
        else:
            with st.container(border=True):
                st.markdown("##### 1️⃣ Dados gerais")
                colg1, colg2, colg3 = st.columns(3)
                with colg1:
                    _cliente_gerar = st.selectbox("Cliente (importador)", _clientes_disp["apelido"].tolist(), key="gerar_cliente")
                with colg2:
                    _origem_gerar = st.text_input("Origem", value="CHINA", placeholder="Ex: CHINA, BRASIL, ALEMANHA", key="gerar_origem")
                with colg3:
                    _com_solicitante = st.radio("Tem solicitante?", ["Não", "Sim", "Conta e ordem"], horizontal=True, key="gerar_tem_solic",
                        help="'Conta e ordem' = importação por conta e ordem de terceiros: preenche o solicitante e coloca o "
                             "aviso legal (IN SFR 1.861/2018) no fim da coluna esquerda da etiqueta.")

                _solicitante_cnpj = ""
                if _com_solicitante in ("Sim", "Conta e ordem"):
                    _solicitante_cnpj = st.text_input("CNPJ do solicitante", key="gerar_solic_cnpj",
                        help="Aparece quando um cliente empresta o registro para outro.")

                st.info("📌 O número de registro de cada etiqueta é lido da coluna **REGISTRO** do Excel.")
                _cliente_base_reg = ""

            with st.container(border=True):
                st.markdown("##### 2️⃣ Dados do lote")
                cold1, cold2 = st.columns(2)
                with cold1:
                    _data_fab_gerar = st.text_input("Data de Fabricação", value="", placeholder="Ex: Julho/2026", key="gerar_data_fab")
                with cold2:
                    _lote_gerar = st.text_input("Lote", value="", placeholder="Ex: 202607", key="gerar_lote")

            with st.container(border=True):
                st.markdown("##### 3️⃣ Excel (Packing List)")
                _excel_gerar = st.file_uploader("Enviar Excel do Packing List", type=["xls", "xlsx"], key="gerar_excel_upload")

            if _excel_gerar is not None:
                import pandas as _pd_g
                from openpyxl import load_workbook as _lwb_g

                # --- Ler o Excel e localizar cabeçalho (mesma lógica da conferência) ---
                # IMPORTANTE: sem @st.cache_data aqui — a função é definida dentro de um
                # bloco condicional e o Streamlit não invalida o cache corretamente quando
                # o usuário sobe um arquivo diferente com o mesmo nome. Sempre relê.
                def _carregar_itens_excel_geracao(_file_bytes, _nome):
                    import tempfile as _tmp_g, os as _os_g, subprocess as _sub_g, glob as _glob_g
                    _dir = _tmp_g.mkdtemp()
                    _path = _os_g.path.join(_dir, _nome)
                    with open(_path, "wb") as f:
                        f.write(_file_bytes)
                    # Converte .xls -> .xlsx se necessário
                    if _nome.lower().endswith(".xls"):
                        _sp = _localizar_soffice()
                        try:
                            _sub_g.run([_sp, "--headless", "--convert-to", "xlsx", "--outdir", _dir, _path,
                                        f"-env:UserInstallation=file://{_dir}/lo"], capture_output=True, timeout=90)
                            _xlsxs = _glob_g.glob(_os_g.path.join(_dir, "*.xlsx"))
                            if _xlsxs:
                                _path = _xlsxs[0]
                        except Exception:
                            pass
                    _wb = _lwb_g(_path, data_only=True)
                    _ws = _wb.active
                    # Acha cabeçalho por cor azul
                    _CORES_HDR = ("00CCFF", "00B0F0")
                    _idx = None
                    for _i, _linha in enumerate(_ws.iter_rows(min_row=1, max_row=min(30, _ws.max_row))):
                        for _cel in _linha:
                            _rgb = getattr(getattr(_cel.fill, 'fgColor', None), 'rgb', None) if _cel.fill else None
                            if _rgb and any(c in str(_rgb).upper() for c in _CORES_HDR):
                                _idx = _i; break
                        if _idx is not None: break
                    _rows = list(_ws.iter_rows(values_only=True))
                    if _idx is None:
                        for _i, _r in enumerate(_rows[:30]):
                            if any("REFERENCIA" in str(c).upper() for c in _r if c):
                                _idx = _i; break
                    if _idx is None:
                        return None
                    _headers = [str(h).strip() if h else "" for h in _rows[_idx]]
                    def _ci(nome):
                        for _j, _h in enumerate(_headers):
                            if nome in _h.upper(): return _j
                        return None
                    _cols = {k: _ci(k) for k in ['REFERENCIA','MARCA','CÓDIGO DE BARRAS','NOME','FABRICA','FAMILIA','REGISTRO','QTD','CORDA']}
                    _itens = []
                    for _r in _rows[_idx+1:]:
                        _ref = _r[_cols['REFERENCIA']] if _cols['REFERENCIA'] is not None else None
                        if not _ref or str(_ref).strip().upper() in ("REFERENCIA", ""):
                            continue
                        def _get(col):
                            _ci_ = _cols.get(col)
                            if _ci_ is None or _ci_ >= len(_r): return ""
                            _v = _r[_ci_]
                            return str(_v).strip() if _v is not None else ""
                        _corda_val = _get('CORDA').upper()
                        _tem_corda = _corda_val in ('X', 'S', 'SIM', '1', 'TRUE', 'Y', 'YES')
                        _itens.append({
                            'referencia_full': _get('REFERENCIA'),
                            'marca': _get('MARCA'),
                            'codigo_barras': _get('CÓDIGO DE BARRAS'),
                            'nome': _get('NOME'),
                            'fabrica': _get('FABRICA'),
                            'familia': _get('FAMILIA'),
                            'registro': _get('REGISTRO'),
                            'qtd': _get('QTD'),
                            'corda': _tem_corda,
                        })
                    return _itens

                _excel_gerar.seek(0)
                _itens_lidos = _carregar_itens_excel_geracao(_excel_gerar.read(), _excel_gerar.name)

                if not _itens_lidos:
                    st.error("Não consegui identificar os itens no Excel. Confira se é o Packing List no padrão usado na conferência.")
                else:
                    st.success(f"✅ {len(_itens_lidos)} itens identificados no Excel.")

                    with st.container(border=True):
                        st.markdown("##### 4️⃣ Configurar cada item")
                        st.caption("Pra cada item: escolha o tipo de etiqueta, a variante de selo e a quantidade de peças. A idade é detectada do Excel (corrija se precisar).")

                        _TIPOS_ETIQUETA = {
                            "padrao": "Padrão",
                            "pilha": "C/ Pilha",
                            "maquiagem": "Maquiagem",
                            "massa": "Massa de Modelar",
                        }
                        _VARIANTES = list(_VARIANTES_SELO_VALIDAS.keys())
                        _df_textos_todos = listar_textos_etiqueta()
                        _NENHUM_TEXTO = "— nenhum —"

                        _editor_visual = st.toggle(
                            "🎨 Mostrar editor visual (arrastar logo/pilha e dimensões) em cada item",
                            value=False, key="gerar_editor_visual",
                            help="Desligado = tela leve e rápida. Ligue só se precisar ajustar posição de logo/pilha ou o tamanho da etiqueta. Com listas grandes, ligar deixa a página bem lenta.")
                        if _editor_visual and len(_itens_lidos) > 15:
                            st.warning(f"⚠️ Editor visual ligado com {len(_itens_lidos)} itens: a página pode ficar lenta. Desligue para gerar mais rápido.")
                        import base64 as _b64_global
                        _logo_bytes_cur = _cli_prev_data = _pilha_b64_global = None
                        if _editor_visual:
                            _logo_bytes_cur, _, _, _ = buscar_logo_cliente(_cliente_gerar)
                            _cli_prev_data = buscar_cliente_etiqueta(_cliente_gerar)
                            _pb, _ = buscar_asset_generico("pilha")
                            _pilha_b64_global = _b64_global.b64encode(_pb).decode() if _pb else None

                        for _i, _item in enumerate(_itens_lidos):
                            _ref_curta, _nome_curto = separar_referencia_nome(_item['referencia_full'])
                            _idade_det = detectar_idade_do_nome(_item['nome'])
                            _tem_pilha_det = detectar_tem_pilha_do_nome(_item['nome'])
                            _tipo_sugerido = tipo_etiqueta_sugerido(_item)
                            _is_18m = bool(re.search(r'\+\s*18\s*M[EÊ]S', str(_item.get('nome', '')).upper()))
                            _sem_restricao = ('SEM RESTRI' in str(_item.get('nome', '')).upper()) and not detectar_restritivo_do_nome(_item.get('nome', ''))

                            with st.expander(f"{_ref_curta} — {_nome_curto[:50]}", expanded=(_i < 3)):
                                cc1, cc2, cc3, cc4 = st.columns(4)
                                with cc1:
                                    _tipo = st.selectbox("Tipo", list(_TIPOS_ETIQUETA.keys()),
                                        format_func=lambda t: _TIPOS_ETIQUETA[t],
                                        index=list(_TIPOS_ETIQUETA.keys()).index(_tipo_sugerido),
                                        key=f"tipo_{_i}")
                                with cc2:
                                    _variante = st.selectbox("Selo", _VARIANTES,
                                        format_func=lambda v: _VARIANTES_SELO_VALIDAS[v], key=f"variante_{_i}")
                                with cc3:
                                    _qtd_excel = _item.get('qtd', '')
                                    try:
                                        _pecas_default = max(1, int(float(_qtd_excel))) if _qtd_excel else 1
                                    except (ValueError, TypeError):
                                        _pecas_default = 1
                                    _pecas = st.number_input("Peças", min_value=1, value=_pecas_default, step=1, key=f"pecas_{_i}")
                                with cc4:
                                    _idade_num = st.number_input("Idade (nº)", min_value=0,
                                        value=(_idade_det['numero'] if _idade_det else 3), step=1, key=f"idadenum_{_i}")
                                    _idade_uni = st.selectbox("Unidade", ["ANOS", "MESES"],
                                        index=(0 if not _idade_det or _idade_det['unidade']=="ANOS" else 1), key=f"idadeuni_{_i}")
                                st.caption(f"Registro (do Excel): {_item['registro'] or '(vazio)'} | Código: {descrever_codigo_barras(_item['codigo_barras']) if _item['codigo_barras'] else '(vazio)'}")

                                st.markdown("**Textos da etiqueta (ATENÇÃO/INDICAÇÃO/etc):**")
                                _categorias_deste_tipo = CATEGORIAS_POR_TIPO_ETIQUETA.get(_tipo, [])
                                _cols_txt = st.columns(len(_categorias_deste_tipo)) if _categorias_deste_tipo else []
                                for _cat, _col_txt in zip(_categorias_deste_tipo, _cols_txt):
                                    with _col_txt:
                                        if not _df_textos_todos.empty:
                                            _opcoes_df = _df_textos_todos[
                                                (_df_textos_todos['tipo'] == _tipo) & (_df_textos_todos['categoria'] == _cat)
                                            ]
                                        else:
                                            _opcoes_df = _df_textos_todos
                                        _opcoes = [_NENHUM_TEXTO] + list(_opcoes_df['titulo'])
                                        # +18m sem pilha → ATENÇÃO fica vazia por padrão
                                        _aten_18m_sem_pilha = (_cat == 'ATENÇÃO' and (_is_18m or _sem_restricao) and not _tem_pilha_det)
                                        # +18m com pilha → prefere texto de ATENÇÃO SEM "partes pequenas"
                                        _aten_18m_com_pilha = (_cat == 'ATENÇÃO' and (_is_18m or _sem_restricao) and _tem_pilha_det)
                                        # regra BOLINHA: o texto de bolinha vale sempre (inclusive em +18m / sem restrição)
                                        _bol_tit, _bol_de_padrao, _bol_falta = None, False, False
                                        if _cat == 'ATENÇÃO' and item_tem_bolinha(_item):
                                            _bol_tit, _bol_de_padrao = achar_titulo_bolinha(_tipo)
                                            _bol_falta = not _bol_tit
                                        if _aten_18m_sem_pilha:
                                            _default_idx = 0
                                        elif _aten_18m_com_pilha and not _opcoes_df.empty:
                                            # Procura texto sem restrição de idade (sem MENOR/PARTE)
                                            _default_idx = (1 + primeiro_titulo_sem_bolinha(list(_opcoes_df['titulo']), _tipo)) if len(_opcoes) > 1 else 0
                                            for _oi, (_, _or) in enumerate(_opcoes_df.iterrows()):
                                                _c = str(_or.get('conteudo', '')).upper()
                                                if 'MENOR' not in _c and 'PARTE' not in _c:
                                                    _default_idx = 1 + _oi
                                                    break
                                        elif _cat == 'ADVERTÊNCIA' and _tipo == 'padrao':
                                            # ADVERTÊNCIA patinete/bike só aparece se o produto for de mobilidade
                                            _nome_up = _item.get('nome', '').upper()
                                            _kw_adv = ('PATINETE', 'PATINETA', 'BIKE', 'BICICLETA', 'BICICLET',
                                                        'SKATE', 'SKBOARD', 'TROTINETE', 'HOVERBOARD', 'MONOCICLO')
                                            _default_idx = 1 if any(k in _nome_up for k in _kw_adv) and len(_opcoes) > 1 else 0
                                        else:
                                            _default_idx = (1 + primeiro_titulo_sem_bolinha(list(_opcoes_df['titulo']), _tipo)) if len(_opcoes) > 1 else 0
                                        st.selectbox(_cat.title(), _opcoes,
                                            index=_default_idx,
                                            key=f"txt_{_i}_{_cat}")
                                        if _bol_tit:
                                            st.caption(f"ℹ️ Item com BOLINHA: o texto “{_bol_tit}” será ADICIONADO no fim da ATENÇÃO normal (sem repetir o título)" + (" (do tipo Padrão)." if _bol_de_padrao else "."))
                                        if _bol_falta:
                                            st.caption("⚠️ Item com BOLINHA, mas não há texto de ATENÇÃO com BOLINHA no título (cadastre em Textos padrão da etiqueta).")
                                        if _aten_18m_sem_pilha:
                                            st.caption("ℹ️ Item sem restrição de idade e sem pilha: ATENÇÃO deixada em branco automaticamente.")
                                        elif _aten_18m_com_pilha:
                                            st.caption("ℹ️ Item sem restrição de idade, com pilha: selecionado texto sem 'partes pequenas'.")
                                if not _categorias_deste_tipo:
                                    st.caption("Esse tipo não usa textos de ATENÇÃO/INDICAÇÃO configuráveis.")

                                if _editor_visual:
                                    import streamlit.components.v1 as _stc_prev
                                    import base64 as _b64_prev

                                    # Dados reais para o preview da etiqueta
                                    _textos_dir_prev = []
                                    for _cat_pp in _categorias_deste_tipo:
                                        _titulo_pp = st.session_state.get(f"txt_{_i}_{_cat_pp}", "")
                                        if _titulo_pp and _titulo_pp != _NENHUM_TEXTO and not _df_textos_todos.empty:
                                            _m_pp = _df_textos_todos[
                                                (_df_textos_todos['tipo'] == _tipo) &
                                                (_df_textos_todos['categoria'] == _cat_pp) &
                                                (_df_textos_todos['titulo'] == _titulo_pp)
                                            ]
                                            if not _m_pp.empty:
                                                _textos_dir_prev.append((_cat_pp, str(_m_pp.iloc[0]['conteudo'])))
                                    _tem_corda_prev = bool(_item.get('corda', False))
                                    _tipo_chorao_prev = detectar_chorao_18m(_item.get('nome', ''), tem_corda=_tem_corda_prev)
                                    _idade_uni_cur = st.session_state.get(f"idadeuni_{_i}", 'ANOS')
                                    _tem_chorao_prev = bool(_tipo_chorao_prev == 'chorao18' or _idade_uni_cur == 'ANOS')

                                    # Bridge via declare_component: canvas→Streamlit sem manipulação de DOM.
                                    # O componente (height=0, invisível) escuta postMessages do canvas e
                                    # devolve o JSON via setComponentValue → Python recebe em _br.
                                    _br = _etiq_bridge_comp(idx=_i, key=f"etiq_bridge_{_i}", default=None)
                                    _lbk = f"_last_bridge_{_i}"
                                    if _br is not None:
                                        try:
                                            import json as _json
                                            # _br é dict (dataType:'json' parseado pelo Streamlit)
                                            _bpos = _br if isinstance(_br, dict) else _json.loads(str(_br))
                                            _br_str = _json.dumps(_bpos, sort_keys=True)
                                            if _br_str != st.session_state.get(_lbk, ""):
                                                st.session_state[_lbk] = _br_str
                                                _clamp = lambda v, mn, mx: max(mn, min(mx, float(v)))
                                                if 'logo_h'   in _bpos: st.session_state[f"logo_pos_h_{_i}"] = _clamp(_bpos['logo_h'],   0.0, 12.0)
                                                if 'logo_v'   in _bpos: st.session_state[f"logo_pos_v_{_i}"] = _clamp(_bpos['logo_v'],   0.0, 15.0)
                                                if 'logo_w'   in _bpos: st.session_state[f"logo_w_{_i}"]     = _clamp(_bpos['logo_w'],   0.5, 11.0)
                                                if 'logo_hh'  in _bpos: st.session_state[f"logo_hh_{_i}"]    = _clamp(_bpos['logo_hh'],  0.3,  8.0)
                                                if 'pilha_h'  in _bpos: st.session_state[f"pilha_pos_h_{_i}"]= _clamp(_bpos['pilha_h'],  0.0, 10.0)
                                                if 'pilha_v'  in _bpos: st.session_state[f"pilha_pos_v_{_i}"]= _clamp(_bpos['pilha_v'], -2.0,  5.0)
                                                if 'pilha_w'  in _bpos: st.session_state[f"pilha_w_{_i}"]    = _clamp(_bpos['pilha_w'],  0.3,  4.0)
                                                if 'pilha_hh' in _bpos: st.session_state[f"pilha_hh_{_i}"]   = _clamp(_bpos['pilha_hh'], 0.3,  4.0)
                                                if 'label_w'  in _bpos: st.session_state[f"label_w_{_i}"]    = _clamp(_bpos['label_w'],  5.0, 30.0)
                                                if 'label_h'  in _bpos: st.session_state[f"label_h_{_i}"]    = _clamp(_bpos['label_h'],  2.0, 20.0)
                                        except Exception:
                                            pass

                                    # --- Dimensões da etiqueta ---
                                    st.markdown("**📐 Dimensões da etiqueta:**")
                                    _dc1, _dc2 = st.columns(2)
                                    with _dc1:
                                        st.caption("Largura total (cm)")
                                        _label_w = st.number_input(f"lw_etiq_{_i}", 5.0, 30.0, 11.48, 0.1, key=f"label_w_{_i}", format="%.2f", label_visibility="collapsed")
                                    with _dc2:
                                        st.caption("Altura (cm)")
                                        _label_h = st.number_input(f"lh_etiq_{_i}", 2.0, 20.0, 5.74, 0.1, key=f"label_h_{_i}", format="%.2f", label_visibility="collapsed")

                                    # --- Posição da imagem de pilha (apenas itens pilha) ---
                                    _pilha_b64_prev = None
                                    if _tem_pilha_det:
                                        st.markdown("**📍 Posição e tamanho da imagem de pilha:**")
                                        _pc1, _pc2 = st.columns(2)
                                        with _pc1:
                                            st.caption("H (cm, esquerda)  ·  V (cm, ADVERTÊNCIA)")
                                            _pp_h = st.number_input(f"ph_{_i}", 0.0, 10.0, 1.767, 0.05, key=f"pilha_pos_h_{_i}", format="%.2f", label_visibility="collapsed")
                                            _pp_v = st.number_input(f"pv_{_i}", -2.0, 5.0, 0.172, 0.05, key=f"pilha_pos_v_{_i}", format="%.2f", label_visibility="collapsed")
                                        with _pc2:
                                            st.caption("Largura (cm)  ·  Altura (cm)")
                                            _pp_w = st.number_input(f"pw_{_i}", 0.3, 4.0, 1.0, 0.05, key=f"pilha_w_{_i}", format="%.2f", label_visibility="collapsed")
                                            _pp_hh = st.number_input(f"phh_{_i}", 0.3, 4.0, 0.95, 0.05, key=f"pilha_hh_{_i}", format="%.2f", label_visibility="collapsed")
                                        _pilha_b64_prev = _pilha_b64_global
                                    else:
                                        _pp_h, _pp_v, _pp_w, _pp_hh = 1.767, 0.172, 1.0, 0.95

                                    # --- Logo do cliente ---
                                    _usar_logo_i = False
                                    _lh, _lv, _lw, _lhh = 0.5, 5.0, 2.0, 1.0
                                    _logo_b64_for_canvas = None
                                    if _logo_bytes_cur:
                                        st.markdown("**🎨 Logo do cliente:**")
                                        _usar_logo_i = st.checkbox("📌 Adicionar logo nesta etiqueta", value=False, key=f"usar_logo_{_i}")
                                        if _usar_logo_i:
                                            _logo_b64_for_canvas = _b64_prev.b64encode(_logo_bytes_cur).decode()
                                            _lc1, _lc2 = st.columns(2)
                                            with _lc1:
                                                st.caption("H (cm, esquerda)  ·  V (cm, topo)")
                                                _lh = st.number_input(f"lh_{_i}", 0.0, 12.0, 0.5, 0.05, key=f"logo_pos_h_{_i}", format="%.2f", label_visibility="collapsed")
                                                _lv = st.number_input(f"lv_{_i}", 0.0, 15.0, 5.0, 0.05, key=f"logo_pos_v_{_i}", format="%.2f", label_visibility="collapsed")
                                            with _lc2:
                                                st.caption("Largura (cm)  ·  Altura (cm)")
                                                _lw = st.number_input(f"lw_{_i}", 0.5, 11.0, 2.0, 0.05, key=f"logo_w_{_i}", format="%.2f", label_visibility="collapsed")
                                                _lhh = st.number_input(f"lhh_{_i}", 0.3, 8.0, 1.0, 0.05, key=f"logo_hh_{_i}", format="%.2f", label_visibility="collapsed")

                                    # --- Canvas unificado: pilha + logo no mesmo preview ---
                                    if True:
                                        st.caption("💡 Redimensione o canvas (alça no canto inferior direito) para ajustar a etiqueta. Arraste ⚡ pilha (laranja) ou 🏷 logo (azul) · alça no canto = redimensionar elemento.")
                                        _canvas_html = _html_drag_etiqueta_canvas(
                                            tipo_etiqueta=_tipo,
                                            pilha_b64=_pilha_b64_prev if _tem_pilha_det else None,
                                            pilha_h_cm=_pp_h, pilha_v_cm=_pp_v,
                                            pilha_w_cm=_pp_w, pilha_hh_cm=_pp_hh,
                                            logo_b64=_logo_b64_for_canvas,
                                            logo_h_cm=_lh, logo_v_cm=_lv,
                                            logo_w_cm=_lw, logo_hh_cm=_lhh,
                                            cliente_info=_cli_prev_data,
                                            item_nome=_nome_curto,
                                            item_ref=_ref_curta,
                                            item_qtd=str(_item.get('qtd', '')),
                                            textos_dir=_textos_dir_prev,
                                            tem_chorao=_tem_chorao_prev,
                                            item_idx=_i,
                                            larg_cm=_label_w,
                                            alt_cm=_label_h,
                                        )
                                        _stc_prev.html(_canvas_html, height=max(520, int(_label_h * 36) + 80))

                    with st.container(border=True):
                        st.markdown("##### 5️⃣ Gerar")
                        try:
                            _pares_bg = [(_it_bg, st.session_state.get(f"variante_{_ib}", _VARIANTES[0]))
                                         for _ib, _it_bg in enumerate(_itens_lidos)]
                            _chv_bg = _chaves_selos(_pares_bg)
                            _sig_bg = hash(tuple(_chv_bg))
                            if st.session_state.get('_selos_bg_sig') != _sig_bg:
                                st.session_state['_selos_bg_sig'] = _sig_bg
                                _, _faltam_bg = _selos_prontos_e_faltantes(_chv_bg)
                                _agendar_selos(_faltam_bg, _localizar_soffice())
                        except Exception:
                            pass
                        if st.button("🏭 Gerar etiquetas (Word + PDF)", type="primary", key="btn_gerar_lote"):
                            _cli = buscar_cliente_etiqueta(_cliente_gerar)
                            if not _cli:
                                st.error("Cliente não encontrado.")
                            else:
                                _logo_bytes_gen, _, _, _ = buscar_logo_cliente(_cliente_gerar)
                                _itens_config = []
                                for _i, _item in enumerate(_itens_lidos):
                                    _tipo_item = st.session_state.get(f"tipo_{_i}", "padrao")
                                    _titulos_texto = {}
                                    for _cat in CATEGORIAS_POR_TIPO_ETIQUETA.get(_tipo_item, []):
                                        _escolha = st.session_state.get(f"txt_{_i}_{_cat}")
                                        if _escolha and _escolha != "— nenhum —":
                                            _titulos_texto[_cat] = _escolha
                                    _itens_config.append({
                                        'item': _item,
                                        'tipo': _tipo_item,
                                        'variante': st.session_state.get(f"variante_{_i}", _VARIANTES[0]),
                                        'pecas': st.session_state.get(f"pecas_{_i}", 1),
                                        'idade_num': st.session_state.get(f"idadenum_{_i}", 3),
                                        'idade_uni': st.session_state.get(f"idadeuni_{_i}", "ANOS"),
                                        'titulos_texto': _titulos_texto,
                                        'pilha_pos_h': st.session_state.get(f"pilha_pos_h_{_i}", 1.767),
                                        'pilha_pos_v': st.session_state.get(f"pilha_pos_v_{_i}", 0.172),
                                        'pilha_largura_cm': st.session_state.get(f"pilha_w_{_i}", 1.0),
                                        'pilha_altura_cm': st.session_state.get(f"pilha_hh_{_i}", 0.95),
                                        'logo_ativo': st.session_state.get(f"usar_logo_{_i}", False),
                                        'logo_png': _logo_bytes_gen,
                                        'logo_pos_h': st.session_state.get(f"logo_pos_h_{_i}", 0.5),
                                        'logo_pos_v': st.session_state.get(f"logo_pos_v_{_i}", 5.0),
                                        'logo_largura_cm': st.session_state.get(f"logo_w_{_i}", 2.0),
                                        'logo_altura_cm': st.session_state.get(f"logo_hh_{_i}", 1.0),
                                        'larg_col_cm': st.session_state.get(f"label_w_{_i}", 11.48) / 2,
                                        'altura_linha_cm': st.session_state.get(f"label_h_{_i}", 5.74),
                                    })
                                _chorao_bytes, _ = buscar_asset_generico("chorao")
                                _pilha_bytes, _ = buscar_asset_generico("pilha")
                                _chorao18_bytes, _ = buscar_asset_generico("chorao18")

                                import threading as _th_g, time as _time_g, traceback as _tb_g
                                _estado_g = {'frac': 0.0, 'texto': 'Preparando...', 'res': None, 'erro': None}
                                _barra = st.progress(0.0, text="Preparando...")

                                def _prog(frac, texto, _e=_estado_g):
                                    _e['frac'] = frac
                                    _e['texto'] = texto

                                def _rodar_geracao(_e=_estado_g):
                                    try:
                                        _e['res'] = _gerar_lote_etiquetas(
                                            _itens_config, _cli, _origem_gerar, _solicitante_cnpj,
                                            _data_fab_gerar, _lote_gerar, _cliente_base_reg,
                                            chorao_png_bytes=_chorao_bytes, pilha_png_bytes=_pilha_bytes,
                                            chorao18_png_bytes=_chorao18_bytes,
                                            progresso=_prog,
                                            conta_e_ordem=(_com_solicitante == "Conta e ordem"))
                                    except Exception:
                                        _e['erro'] = _tb_g.format_exc()
                                        _log_geracao("ERRO na geração:\n" + _e['erro'])

                                _th_ger = _th_g.Thread(target=_rodar_geracao, daemon=True)
                                try:
                                    from streamlit.runtime.scriptrunner import add_script_run_ctx as _asrc
                                    _asrc(_th_ger)
                                except Exception:
                                    pass
                                _t0_g = _time_g.time()
                                _th_ger.start()
                                while _th_ger.is_alive() and (_time_g.time() - _t0_g) < 1500:
                                    _barra.progress(min(1.0, max(0.0, _estado_g['frac'])),
                                                    text=f"{_estado_g['texto']}  ({int(_time_g.time() - _t0_g)}s)")
                                    _time_g.sleep(0.3)
                                _barra.empty()
                                if _th_ger.is_alive():
                                    st.error(f"⏱️ A geração passou de 25 minutos e foi interrompida na etapa: "
                                             f"**{_estado_g['texto']}**. Me envie o arquivo `log_geracao.txt` "
                                             f"(fica na pasta do sistema) que eu descubro o motivo.")
                                    _resultado = None
                                elif _estado_g['erro']:
                                    st.error("Erro ao gerar as etiquetas:")
                                    st.code(_estado_g['erro'])
                                    _resultado = None
                                else:
                                    _resultado = _estado_g['res']
                                if _resultado and _resultado.get('docx'):
                                    st.session_state['etiq_docx_bytes'] = _resultado['docx']
                                    st.session_state['etiq_avisos'] = _resultado.get('avisos', [])
                                    st.success("✅ Etiquetas geradas! Clique em Baixar abaixo.")
                                else:
                                    st.session_state.pop('etiq_docx_bytes', None)
                                    st.error("Não foi possível gerar as etiquetas.")

                        # Download fora do if st.button para sobreviver ao re-run do Streamlit
                        if st.session_state.get('etiq_docx_bytes'):
                            st.download_button("⬇️ Baixar Word (.docx)",
                                st.session_state['etiq_docx_bytes'],
                                "etiquetas.docx",
                                "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                key="dl_etiq_docx")
                            st.caption("Pra ter em PDF: abra o Word e use 'Salvar como PDF'.")
                            _avisos_etiq = st.session_state.get('etiq_avisos', [])
                            if _avisos_etiq:
                                st.markdown("**Avisos:**")
                                for _av in _avisos_etiq[:40]:
                                    st.warning(_av)

    with tab_rotulagem:
        st.subheader("Rotulagem — etiquetas por solicitante")
        st.caption("Igual ao 'Gerar etiquetas', mas cada item pode ter um cliente/solicitante diferente. Todos os itens vão num único Word.")

        _clientes_disp_rot = listar_clientes_etiqueta()
        if _clientes_disp_rot.empty:
            st.warning("Nenhum cliente cadastrado. Cadastre um cliente na aba '👤 Clientes' antes de gerar.")
        else:
            with st.container(border=True):
                st.markdown("##### 1️⃣ Dados gerais")
                _rot_origem = st.text_input("Origem", value="CHINA", placeholder="Ex: CHINA, BRASIL, ALEMANHA", key="rot_origem")

                st.markdown("**De onde puxar o número de registro?**")

                colr1, colr2 = st.columns(2)
                with colr1:
                    _rot_sistema_reg = st.radio("Sistema", ["Sistema 5 Novo Projeto (Bolsa)", "Sistema 5 Próprios", "Sistema 5 Focus"],
                        key="rot_sistema_reg")
                with colr2:
                    if _rot_sistema_reg == "Sistema 5 Novo Projeto (Bolsa)":
                        _rot_cliente_base_reg = "BOLSA"
                        st.info("Cliente base: **BOLSA**")
                    elif _rot_sistema_reg == "Sistema 5 Focus":
                        _rot_cliente_base_reg = "FOCUS"
                        st.info("Cliente base: **FOCUS**")
                    else:
                        _rot_clientes_base_disp = listar_clientes_base_registros()
                        if _rot_clientes_base_disp:
                            _rot_cliente_base_reg = st.selectbox("Cliente (base de registros)", _rot_clientes_base_disp, key="rot_clientebase_reg")
                        else:
                            _rot_cliente_base_reg = ""
                            st.warning("Nenhum cliente na base de Registros.")

            with st.container(border=True):
                st.markdown("##### 2️⃣ Solicitante da certificação")
                st.caption("Preencha se houver solicitante. Aparece acima do Importador na etiqueta.")
                cols1, cols2 = st.columns(2)
                with cols1:
                    _rot_solic_razao = st.text_input("Razão Social", key="rot_solic_razao", placeholder="Ex: EMPRESA LTDA")
                    _rot_solic_cnpj = st.text_input("CNPJ", key="rot_solic_cnpj", placeholder="Ex: 00.000.000/0001-00")
                with cols2:
                    _rot_solic_endereco = st.text_input("Endereço", key="rot_solic_endereco", placeholder="Ex: Rua X, 123 – Cidade – SC")
                    _rot_solic_sac = st.text_input("SAC (opcional)", key="rot_solic_sac", placeholder="Ex: 0800 000 0000")
                _rot_conta_ordem = st.checkbox("📄 Importação por conta e ordem de terceiros (coloca o aviso legal IN SFR 1.861/2018 na etiqueta)",
                                               key="rot_conta_ordem")

            with st.container(border=True):
                st.markdown("##### 3️⃣ Dados do lote")
                cold1, cold2 = st.columns(2)
                with cold1:
                    _rot_data_fab = st.text_input("Data de Fabricação", value="", placeholder="Ex: Julho/2026", key="rot_data_fab")
                with cold2:
                    _rot_lote = st.text_input("Lote", value="", placeholder="Ex: 202607", key="rot_lote")

            with st.container(border=True):
                st.markdown("##### 4️⃣ Excel (Packing List)")
                _rot_excel = st.file_uploader("Enviar Excel do Packing List", type=["xls", "xlsx"], key="rot_excel_upload")

            if _rot_excel is not None:
                from openpyxl import load_workbook as _lwb_rot

                def _carregar_itens_excel_rotulagem(_file_bytes, _nome):
                    import tempfile as _tmp_rot, os as _os_rot, subprocess as _sub_rot, glob as _glob_rot
                    _dir = _tmp_rot.mkdtemp()
                    _path = _os_rot.path.join(_dir, _nome)
                    with open(_path, "wb") as f:
                        f.write(_file_bytes)
                    if _nome.lower().endswith(".xls"):
                        _sp = _localizar_soffice()
                        try:
                            _sub_rot.run([_sp, "--headless", "--convert-to", "xlsx", "--outdir", _dir, _path,
                                          f"-env:UserInstallation=file://{_dir}/lo"], capture_output=True, timeout=90)
                            _xlsxs = _glob_rot.glob(_os_rot.path.join(_dir, "*.xlsx"))
                            if _xlsxs:
                                _path = _xlsxs[0]
                        except Exception:
                            pass
                    _wb = _lwb_rot(_path, data_only=True)
                    _ws = _wb.active
                    _CORES_HDR = ("00CCFF", "00B0F0")
                    _idx = None
                    for _i, _linha in enumerate(_ws.iter_rows(min_row=1, max_row=min(30, _ws.max_row))):
                        for _cel in _linha:
                            _rgb = getattr(getattr(_cel.fill, 'fgColor', None), 'rgb', None) if _cel.fill else None
                            if _rgb and any(c in str(_rgb).upper() for c in _CORES_HDR):
                                _idx = _i; break
                        if _idx is not None: break
                    _rows = list(_ws.iter_rows(values_only=True))
                    if _idx is None:
                        for _i, _r in enumerate(_rows[:30]):
                            if any("REFERENCIA" in str(c).upper() for c in _r if c):
                                _idx = _i; break
                    if _idx is None:
                        return None
                    _headers = [str(h).strip() if h else "" for h in _rows[_idx]]
                    def _ci(nome):
                        for _j, _h in enumerate(_headers):
                            if nome in _h.upper(): return _j
                        return None
                    _cols = {k: _ci(k) for k in ['REFERENCIA','MARCA','CÓDIGO DE BARRAS','NOME','FABRICA','FAMILIA','REGISTRO','QTD','CORDA']}
                    _itens = []
                    for _r in _rows[_idx+1:]:
                        _ref = _r[_cols['REFERENCIA']] if _cols['REFERENCIA'] is not None else None
                        if not _ref or str(_ref).strip().upper() in ("REFERENCIA", ""):
                            continue
                        def _get(col):
                            _ci_ = _cols.get(col)
                            if _ci_ is None or _ci_ >= len(_r): return ""
                            _v = _r[_ci_]
                            return str(_v).strip() if _v is not None else ""
                        _corda_val = _get('CORDA').upper()
                        _tem_corda = _corda_val in ('X', 'S', 'SIM', '1', 'TRUE', 'Y', 'YES')
                        _itens.append({
                            'referencia_full': _get('REFERENCIA'),
                            'marca': _get('MARCA'),
                            'codigo_barras': _get('CÓDIGO DE BARRAS'),
                            'nome': _get('NOME'),
                            'fabrica': _get('FABRICA'),
                            'familia': _get('FAMILIA'),
                            'registro': _get('REGISTRO'),
                            'qtd': _get('QTD'),
                            'corda': _tem_corda,
                        })
                    return _itens

                _rot_excel.seek(0)
                _itens_lidos_rot = _carregar_itens_excel_rotulagem(_rot_excel.read(), _rot_excel.name)

                if not _itens_lidos_rot:
                    st.error("Não consegui identificar os itens no Excel.")
                else:
                    st.success(f"✅ {len(_itens_lidos_rot)} itens identificados no Excel.")
                    _rot_cli_opcoes = _clientes_disp_rot["apelido"].tolist()

                    with st.container(border=True):
                        st.markdown("##### 5️⃣ Configurar cada item")
                        st.caption("Para cada item: escolha o importador, o tipo, a variante de selo e a quantidade.")

                        _TIPOS_ETIQUETA_ROT = {
                            "padrao": "Padrão",
                            "pilha": "C/ Pilha",
                            "maquiagem": "Maquiagem",
                            "massa": "Massa de Modelar",
                        }
                        _VARIANTES_ROT = list(_VARIANTES_SELO_VALIDAS.keys())
                        _df_textos_todos_rot = listar_textos_etiqueta()
                        _NENHUM_TEXTO_ROT = "— nenhum —"

                        for _i, _item in enumerate(_itens_lidos_rot):
                            _ref_curta, _nome_curto = separar_referencia_nome(_item['referencia_full'])
                            _idade_det = detectar_idade_do_nome(_item['nome'])
                            _tem_pilha_det = detectar_tem_pilha_do_nome(_item['nome'])
                            _tipo_sugerido = tipo_etiqueta_sugerido(_item)
                            _is_18m = bool(re.search(r'\+\s*18\s*M[EÊ]S', str(_item.get('nome', '')).upper()))
                            _sem_restricao = ('SEM RESTRI' in str(_item.get('nome', '')).upper()) and not detectar_restritivo_do_nome(_item.get('nome', ''))

                            with st.expander(f"{_ref_curta} — {_nome_curto[:50]}", expanded=(_i < 3)):
                                _rot_cli_item = st.selectbox("🏢 Importador", _rot_cli_opcoes, key=f"rot_cli_{_i}")
                                _logo_bytes_rot_cur, _, _, _ = buscar_logo_cliente(_rot_cli_item)
                                _cli_prev_data_rot = buscar_cliente_etiqueta(_rot_cli_item)

                                cc1, cc2, cc3, cc4 = st.columns(4)
                                with cc1:
                                    _rot_tipo = st.selectbox("Tipo", list(_TIPOS_ETIQUETA_ROT.keys()),
                                        format_func=lambda t: _TIPOS_ETIQUETA_ROT[t],
                                        index=list(_TIPOS_ETIQUETA_ROT.keys()).index(_tipo_sugerido),
                                        key=f"rot_tipo_{_i}")
                                with cc2:
                                    _rot_variante = st.selectbox("Selo", _VARIANTES_ROT,
                                        format_func=lambda v: _VARIANTES_SELO_VALIDAS[v], key=f"rot_variante_{_i}")
                                with cc3:
                                    _rot_qtd_excel = _item.get('qtd', '')
                                    try:
                                        _rot_pecas_default = max(1, int(float(_rot_qtd_excel))) if _rot_qtd_excel else 1
                                    except (ValueError, TypeError):
                                        _rot_pecas_default = 1
                                    _rot_pecas = st.number_input("Peças", min_value=1, value=_rot_pecas_default, step=1, key=f"rot_pecas_{_i}")
                                with cc4:
                                    _rot_idade_num = st.number_input("Idade (nº)", min_value=0,
                                        value=(_idade_det['numero'] if _idade_det else 3), step=1, key=f"rot_idadenum_{_i}")
                                    _rot_idade_uni = st.selectbox("Unidade", ["ANOS", "MESES"],
                                        index=(0 if not _idade_det or _idade_det['unidade']=="ANOS" else 1), key=f"rot_idadeuni_{_i}")
                                st.caption(f"Registro (do Excel): {_item['registro'] or '(vazio)'} | Código: {descrever_codigo_barras(_item['codigo_barras']) if _item['codigo_barras'] else '(vazio)'}")

                                st.markdown("**Textos da etiqueta (ATENÇÃO/INDICAÇÃO/etc):**")
                                _categorias_rot = CATEGORIAS_POR_TIPO_ETIQUETA.get(_rot_tipo, [])
                                _cols_txt_rot = st.columns(len(_categorias_rot)) if _categorias_rot else []
                                for _cat, _col_txt in zip(_categorias_rot, _cols_txt_rot):
                                    with _col_txt:
                                        if not _df_textos_todos_rot.empty:
                                            _opcoes_df = _df_textos_todos_rot[
                                                (_df_textos_todos_rot['tipo'] == _rot_tipo) & (_df_textos_todos_rot['categoria'] == _cat)
                                            ]
                                        else:
                                            _opcoes_df = _df_textos_todos_rot
                                        _opcoes = [_NENHUM_TEXTO_ROT] + list(_opcoes_df['titulo'])
                                        _aten_18m_sem_pilha = (_cat == 'ATENÇÃO' and (_is_18m or _sem_restricao) and not _tem_pilha_det)
                                        _aten_18m_com_pilha = (_cat == 'ATENÇÃO' and (_is_18m or _sem_restricao) and _tem_pilha_det)
                                        # regra BOLINHA: o texto de bolinha vale sempre (inclusive em +18m / sem restrição)
                                        _bol_tit, _bol_de_padrao, _bol_falta = None, False, False
                                        if _cat == 'ATENÇÃO' and item_tem_bolinha(_item):
                                            _bol_tit, _bol_de_padrao = achar_titulo_bolinha(_rot_tipo)
                                            _bol_falta = not _bol_tit
                                        if _aten_18m_sem_pilha:
                                            _default_idx = 0
                                        elif _aten_18m_com_pilha and not _opcoes_df.empty:
                                            _default_idx = (1 + primeiro_titulo_sem_bolinha(list(_opcoes_df['titulo']), _rot_tipo)) if len(_opcoes) > 1 else 0
                                            for _oi, (_, _or) in enumerate(_opcoes_df.iterrows()):
                                                _c = str(_or.get('conteudo', '')).upper()
                                                if 'MENOR' not in _c and 'PARTE' not in _c:
                                                    _default_idx = 1 + _oi
                                                    break
                                        elif _cat == 'ADVERTÊNCIA' and _rot_tipo == 'padrao':
                                            _nome_up = _item.get('nome', '').upper()
                                            _kw_adv = ('PATINETE', 'PATINETA', 'BIKE', 'BICICLETA', 'BICICLET',
                                                        'SKATE', 'SKBOARD', 'TROTINETE', 'HOVERBOARD', 'MONOCICLO')
                                            _default_idx = 1 if any(k in _nome_up for k in _kw_adv) and len(_opcoes) > 1 else 0
                                        else:
                                            _default_idx = (1 + primeiro_titulo_sem_bolinha(list(_opcoes_df['titulo']), _rot_tipo)) if len(_opcoes) > 1 else 0
                                        st.selectbox(_cat.title(), _opcoes,
                                            index=_default_idx,
                                            key=f"rot_txt_{_i}_{_cat}")
                                        if _bol_tit:
                                            st.caption(f"ℹ️ Item com BOLINHA: o texto “{_bol_tit}” será ADICIONADO no fim da ATENÇÃO normal (sem repetir o título)" + (" (do tipo Padrão)." if _bol_de_padrao else "."))
                                        if _bol_falta:
                                            st.caption("⚠️ Item com BOLINHA, mas não há texto de ATENÇÃO com BOLINHA no título (cadastre em Textos padrão da etiqueta).")
                                        if _aten_18m_sem_pilha:
                                            st.caption("ℹ️ Item sem restrição de idade e sem pilha: ATENÇÃO deixada em branco automaticamente.")
                                        elif _aten_18m_com_pilha:
                                            st.caption("ℹ️ Item sem restrição de idade, com pilha: selecionado texto sem 'partes pequenas'.")
                                if not _categorias_rot:
                                    st.caption("Esse tipo não usa textos de ATENÇÃO/INDICAÇÃO configuráveis.")

                                import streamlit.components.v1 as _stc_rot
                                import base64 as _b64_rot
                                _textos_dir_rot_prev = []
                                for _cat_pp in _categorias_rot:
                                    _titulo_pp = st.session_state.get(f"rot_txt_{_i}_{_cat_pp}", "")
                                    if _titulo_pp and _titulo_pp != _NENHUM_TEXTO_ROT and not _df_textos_todos_rot.empty:
                                        _m_pp = _df_textos_todos_rot[
                                            (_df_textos_todos_rot['tipo'] == _rot_tipo) &
                                            (_df_textos_todos_rot['categoria'] == _cat_pp) &
                                            (_df_textos_todos_rot['titulo'] == _titulo_pp)
                                        ]
                                        if not _m_pp.empty:
                                            _textos_dir_rot_prev.append((_cat_pp, str(_m_pp.iloc[0]['conteudo'])))
                                _tem_corda_rot = bool(_item.get('corda', False))
                                _tipo_chorao_rot = detectar_chorao_18m(_item.get('nome', ''), tem_corda=_tem_corda_rot)
                                _rot_idade_uni_cur = st.session_state.get(f"rot_idadeuni_{_i}", 'ANOS')
                                _tem_chorao_rot = bool(_tipo_chorao_rot == 'chorao18' or _rot_idade_uni_cur == 'ANOS')

                                _br_rot = _etiq_bridge_comp(idx=_i, key=f"rot_etiq_bridge_{_i}", default=None)
                                _lbk_rot = f"_rot_last_bridge_{_i}"
                                if _br_rot is not None:
                                    try:
                                        import json as _json_rot
                                        _bpos = _br_rot if isinstance(_br_rot, dict) else _json_rot.loads(str(_br_rot))
                                        _br_str = _json_rot.dumps(_bpos, sort_keys=True)
                                        if _br_str != st.session_state.get(_lbk_rot, ""):
                                            st.session_state[_lbk_rot] = _br_str
                                            _clamp = lambda v, mn, mx: max(mn, min(mx, float(v)))
                                            if 'logo_h'   in _bpos: st.session_state[f"rot_logo_pos_h_{_i}"] = _clamp(_bpos['logo_h'],   0.0, 12.0)
                                            if 'logo_v'   in _bpos: st.session_state[f"rot_logo_pos_v_{_i}"] = _clamp(_bpos['logo_v'],   0.0, 15.0)
                                            if 'logo_w'   in _bpos: st.session_state[f"rot_logo_w_{_i}"]     = _clamp(_bpos['logo_w'],   0.5, 11.0)
                                            if 'logo_hh'  in _bpos: st.session_state[f"rot_logo_hh_{_i}"]    = _clamp(_bpos['logo_hh'],  0.3,  8.0)
                                            if 'pilha_h'  in _bpos: st.session_state[f"rot_pilha_pos_h_{_i}"]= _clamp(_bpos['pilha_h'],  0.0, 10.0)
                                            if 'pilha_v'  in _bpos: st.session_state[f"rot_pilha_pos_v_{_i}"]= _clamp(_bpos['pilha_v'], -2.0,  5.0)
                                            if 'pilha_w'  in _bpos: st.session_state[f"rot_pilha_w_{_i}"]    = _clamp(_bpos['pilha_w'],  0.3,  4.0)
                                            if 'pilha_hh' in _bpos: st.session_state[f"rot_pilha_hh_{_i}"]   = _clamp(_bpos['pilha_hh'], 0.3,  4.0)
                                            if 'label_w'  in _bpos: st.session_state[f"rot_label_w_{_i}"]    = _clamp(_bpos['label_w'],  5.0, 30.0)
                                            if 'label_h'  in _bpos: st.session_state[f"rot_label_h_{_i}"]    = _clamp(_bpos['label_h'],  2.0, 20.0)
                                    except Exception:
                                        pass

                                st.markdown("**📐 Dimensões da etiqueta:**")
                                _dc1, _dc2 = st.columns(2)
                                with _dc1:
                                    st.caption("Largura total (cm)")
                                    _rot_label_w = st.number_input(f"lw_rot_{_i}", 5.0, 30.0, 11.48, 0.1, key=f"rot_label_w_{_i}", format="%.2f", label_visibility="collapsed")
                                with _dc2:
                                    st.caption("Altura (cm)")
                                    _rot_label_h = st.number_input(f"lh_rot_{_i}", 2.0, 20.0, 5.74, 0.1, key=f"rot_label_h_{_i}", format="%.2f", label_visibility="collapsed")

                                _rot_pilha_b64 = None
                                if _tem_pilha_det:
                                    st.markdown("**📍 Posição e tamanho da imagem de pilha:**")
                                    _pc1, _pc2 = st.columns(2)
                                    with _pc1:
                                        st.caption("H (cm, esquerda)  ·  V (cm, ADVERTÊNCIA)")
                                        _rot_pp_h = st.number_input(f"ph_rot_{_i}", 0.0, 10.0, 1.767, 0.05, key=f"rot_pilha_pos_h_{_i}", format="%.2f", label_visibility="collapsed")
                                        _rot_pp_v = st.number_input(f"pv_rot_{_i}", -2.0, 5.0, 0.172, 0.05, key=f"rot_pilha_pos_v_{_i}", format="%.2f", label_visibility="collapsed")
                                    with _pc2:
                                        st.caption("Largura (cm)  ·  Altura (cm)")
                                        _rot_pp_w = st.number_input(f"pw_rot_{_i}", 0.3, 4.0, 1.0, 0.05, key=f"rot_pilha_w_{_i}", format="%.2f", label_visibility="collapsed")
                                        _rot_pp_hh = st.number_input(f"phh_rot_{_i}", 0.3, 4.0, 0.95, 0.05, key=f"rot_pilha_hh_{_i}", format="%.2f", label_visibility="collapsed")
                                    _rot_pilha_bytes_prev, _ = buscar_asset_generico("pilha")
                                    _rot_pilha_b64 = _b64_rot.b64encode(_rot_pilha_bytes_prev).decode() if _rot_pilha_bytes_prev else None
                                else:
                                    _rot_pp_h, _rot_pp_v, _rot_pp_w, _rot_pp_hh = 1.767, 0.172, 1.0, 0.95

                                _rot_usar_logo = False
                                _rot_lh, _rot_lv, _rot_lw, _rot_lhh = 0.5, 5.0, 2.0, 1.0
                                _rot_logo_b64_canvas = None
                                if _logo_bytes_rot_cur:
                                    st.markdown("**🎨 Logo do cliente:**")
                                    _rot_usar_logo = st.checkbox("📌 Adicionar logo nesta etiqueta", value=False, key=f"rot_usar_logo_{_i}")
                                    if _rot_usar_logo:
                                        _rot_logo_b64_canvas = _b64_rot.b64encode(_logo_bytes_rot_cur).decode()
                                        _lc1, _lc2 = st.columns(2)
                                        with _lc1:
                                            st.caption("H (cm, esquerda)  ·  V (cm, topo)")
                                            _rot_lh = st.number_input(f"rlh_{_i}", 0.0, 12.0, 0.5, 0.05, key=f"rot_logo_pos_h_{_i}", format="%.2f", label_visibility="collapsed")
                                            _rot_lv = st.number_input(f"rlv_{_i}", 0.0, 15.0, 5.0, 0.05, key=f"rot_logo_pos_v_{_i}", format="%.2f", label_visibility="collapsed")
                                        with _lc2:
                                            st.caption("Largura (cm)  ·  Altura (cm)")
                                            _rot_lw = st.number_input(f"rlw_{_i}", 0.5, 11.0, 2.0, 0.05, key=f"rot_logo_w_{_i}", format="%.2f", label_visibility="collapsed")
                                            _rot_lhh = st.number_input(f"rlhh_{_i}", 0.3, 8.0, 1.0, 0.05, key=f"rot_logo_hh_{_i}", format="%.2f", label_visibility="collapsed")

                                st.caption("💡 Redimensione o canvas (alça no canto inferior direito) para ajustar a etiqueta. Arraste ⚡ pilha (laranja) ou 🏷 logo (azul) · alça no canto = redimensionar elemento.")
                                _rot_canvas_html = _html_drag_etiqueta_canvas(
                                    tipo_etiqueta=_rot_tipo,
                                    pilha_b64=_rot_pilha_b64 if _tem_pilha_det else None,
                                    pilha_h_cm=_rot_pp_h, pilha_v_cm=_rot_pp_v,
                                    pilha_w_cm=_rot_pp_w, pilha_hh_cm=_rot_pp_hh,
                                    logo_b64=_rot_logo_b64_canvas,
                                    logo_h_cm=_rot_lh, logo_v_cm=_rot_lv,
                                    logo_w_cm=_rot_lw, logo_hh_cm=_rot_lhh,
                                    cliente_info=_cli_prev_data_rot,
                                    item_nome=_nome_curto,
                                    item_ref=_ref_curta,
                                    item_qtd=str(_item.get('qtd', '')),
                                    textos_dir=_textos_dir_rot_prev,
                                    tem_chorao=_tem_chorao_rot,
                                    item_idx=_i,
                                    larg_cm=_rot_label_w,
                                    alt_cm=_rot_label_h,
                                )
                                _stc_rot.html(_rot_canvas_html, height=max(520, int(_rot_label_h * 36) + 80))

                    with st.container(border=True):
                        st.markdown("##### 6️⃣ Gerar")
                        if st.button("🏷️ Gerar rotulagem (Word)", type="primary", key="btn_gerar_rotulagem"):
                            _itens_config_rot = []
                            _algum_sem_solic = False
                            for _i, _item in enumerate(_itens_lidos_rot):
                                _rot_tipo_item = st.session_state.get(f"rot_tipo_{_i}", "padrao")
                                _rot_titulos_texto = {}
                                for _cat in CATEGORIAS_POR_TIPO_ETIQUETA.get(_rot_tipo_item, []):
                                    _escolha = st.session_state.get(f"rot_txt_{_i}_{_cat}")
                                    if _escolha and _escolha != "— nenhum —":
                                        _rot_titulos_texto[_cat] = _escolha
                                _rot_solic_ap = st.session_state.get(f"rot_cli_{_i}", _rot_cli_opcoes[0] if _rot_cli_opcoes else "")
                                _cli_data_item = buscar_cliente_etiqueta(_rot_solic_ap)
                                if not _cli_data_item:
                                    st.error(f"Solicitante '{_rot_solic_ap}' não encontrado para o item {_i+1}.")
                                    _algum_sem_solic = True
                                    break
                                _rot_logo_bytes_item, _, _, _ = buscar_logo_cliente(_rot_solic_ap)
                                _itens_config_rot.append({
                                    'item': _item,
                                    'cliente': _cli_data_item,
                                    'tipo': _rot_tipo_item,
                                    'variante': st.session_state.get(f"rot_variante_{_i}", _VARIANTES_ROT[0]),
                                    'pecas': st.session_state.get(f"rot_pecas_{_i}", 1),
                                    'idade_num': st.session_state.get(f"rot_idadenum_{_i}", 3),
                                    'idade_uni': st.session_state.get(f"rot_idadeuni_{_i}", "ANOS"),
                                    'titulos_texto': _rot_titulos_texto,
                                    'pilha_pos_h': st.session_state.get(f"rot_pilha_pos_h_{_i}", 1.767),
                                    'pilha_pos_v': st.session_state.get(f"rot_pilha_pos_v_{_i}", 0.172),
                                    'pilha_largura_cm': st.session_state.get(f"rot_pilha_w_{_i}", 1.0),
                                    'pilha_altura_cm': st.session_state.get(f"rot_pilha_hh_{_i}", 0.95),
                                    'logo_ativo': st.session_state.get(f"rot_usar_logo_{_i}", False),
                                    'logo_png': _rot_logo_bytes_item,
                                    'logo_pos_h': st.session_state.get(f"rot_logo_pos_h_{_i}", 0.5),
                                    'logo_pos_v': st.session_state.get(f"rot_logo_pos_v_{_i}", 5.0),
                                    'logo_largura_cm': st.session_state.get(f"rot_logo_w_{_i}", 2.0),
                                    'logo_altura_cm': st.session_state.get(f"rot_logo_hh_{_i}", 1.0),
                                    'larg_col_cm': st.session_state.get(f"rot_label_w_{_i}", 11.48) / 2,
                                    'altura_linha_cm': st.session_state.get(f"rot_label_h_{_i}", 5.74),
                                })
                            if not _algum_sem_solic:
                                _rot_chorao_bytes, _ = buscar_asset_generico("chorao")
                                _rot_pilha_bytes_gen, _ = buscar_asset_generico("pilha")
                                _rot_chorao18_bytes, _ = buscar_asset_generico("chorao18")

                                _rot_solic_data = None
                                _solic_razao_val = st.session_state.get('rot_solic_razao', '').strip()
                                _solic_cnpj_val = st.session_state.get('rot_solic_cnpj', '').strip()
                                if _solic_razao_val or _solic_cnpj_val:
                                    _rot_solic_data = {
                                        'razao_social': _solic_razao_val,
                                        'cnpj': _solic_cnpj_val,
                                        'endereco': st.session_state.get('rot_solic_endereco', '').strip(),
                                        'sac': st.session_state.get('rot_solic_sac', '').strip(),
                                    }
                                with st.spinner("Gerando rotulagem... (a conversão dos selos pode levar um tempo)"):
                                    _rot_resultado = _gerar_lote_rotulagem(
                                        _itens_config_rot, _rot_origem,
                                        _rot_data_fab, _rot_lote, _rot_cliente_base_reg,
                                        solicitante=_rot_solic_data,
                                        chorao_png_bytes=_rot_chorao_bytes, pilha_png_bytes=_rot_pilha_bytes_gen,
                                        chorao18_png_bytes=_rot_chorao18_bytes,
                                        conta_e_ordem=bool(st.session_state.get('rot_conta_ordem', False))
                                    )
                                if _rot_resultado and _rot_resultado.get('docx'):
                                    st.session_state['rot_docx_bytes'] = _rot_resultado['docx']
                                    st.session_state['rot_avisos'] = _rot_resultado.get('avisos', [])
                                    st.success("✅ Rotulagem gerada! Clique em Baixar abaixo.")
                                else:
                                    st.session_state.pop('rot_docx_bytes', None)
                                    st.error("Não foi possível gerar a rotulagem.")

                        if st.session_state.get('rot_docx_bytes'):
                            st.download_button("⬇️ Baixar Word (.docx)",
                                st.session_state['rot_docx_bytes'],
                                "rotulagem.docx",
                                "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                key="dl_rot_docx")
                            st.caption("Pra ter em PDF: abra o Word e use 'Salvar como PDF'.")
                            _rot_avisos = st.session_state.get('rot_avisos', [])
                            if _rot_avisos:
                                st.markdown("**Avisos:**")
                                for _av in _rot_avisos[:40]:
                                    st.warning(_av)

    with tab_clientes:
        st.subheader("Clientes / Importadores")
        st.caption("Dados que vão no lado esquerdo da etiqueta (Importador, CNPJ, endereço, SAC). Preencha conforme o cartão CNPJ.")

        _clientes_existentes = listar_clientes_etiqueta()

        # Botão de adicionar no topo
        if st.button("➕ Adicionar cliente (importador)", key="btn_abrir_form_novo_cli", type="primary"):
            st.session_state['cli_form_modo'] = 'novo'
            st.session_state.pop('cli_editar_apelido', None)
            st.rerun()

        # --- Tabela de clientes cadastrados ---
        if not _clientes_existentes.empty:
            st.markdown("**Clientes cadastrados:**")
            for _, _row_cli in _clientes_existentes.iterrows():
                _col_info, _col_btn = st.columns([5, 1])
                with _col_info:
                    st.markdown(
                        f"**{_row_cli['apelido']}** — {_row_cli['razao_social'] or '—'} | "
                        f"CNPJ: {_row_cli['cnpj'] or '—'}"
                    )
                    if _row_cli.get('endereco'):
                        st.caption(_row_cli['endereco'])
                with _col_btn:
                    if st.button("✏️ Editar", key=f"btn_editar_cli_{_row_cli['id']}"):
                        st.session_state['cli_editar_apelido'] = _row_cli['apelido']
                        st.session_state['cli_form_modo'] = 'editar'
                        st.rerun()
        else:
            st.info("Nenhum cliente cadastrado ainda. Clique em '➕ Adicionar cliente' para começar.")

        # --- Formulário (aparece apenas quando aberto) ---
        _form_modo = st.session_state.get('cli_form_modo')  # 'novo', 'editar' ou None
        _pre_sel = st.session_state.get('cli_editar_apelido', '')

        if _form_modo in ('novo', 'editar'):
            st.divider()
            _dados_edit = None
            _modo_edicao = (_form_modo == 'editar' and bool(_pre_sel))
            if _modo_edicao:
                _dados_edit = buscar_cliente_etiqueta(_pre_sel)

            if _modo_edicao:
                st.info(f"✏️ **Editando cliente: {_pre_sel}** — altere os campos e clique em 'Atualizar'.")
            else:
                st.success("➕ **Novo cliente** — preencha os dados abaixo e clique em 'Cadastrar'.")

            col_c1, col_c2 = st.columns(2)
            with col_c1:
                _apelido = st.text_input("Apelido/identificação (curto, pra você achar)", value=(_dados_edit["apelido"] if _dados_edit else ""), placeholder="Ex: ATEF", key="cli_apelido")
                _razao = st.text_input("Razão social (como no cartão CNPJ)", value=(_dados_edit["razao_social"] if _dados_edit else ""), placeholder="Ex: ATEF COMERCIO IMPORTACAO E EXPORTACAO DE BRINQUEDOS LTDA", key="cli_razao")
                _cnpj = st.text_input("CNPJ", value=(_dados_edit["cnpj"] if _dados_edit else ""), placeholder="Ex: 47.327.976/0002-18", key="cli_cnpj")
            with col_c2:
                _endereco = st.text_area("Endereço completo", value=(_dados_edit["endereco"] if _dados_edit else ""), placeholder="Rua, nº, sala, bairro, cidade - UF, CEP", height=100, key="cli_endereco")
                _sac = st.text_input("SAC (email)", value=(_dados_edit["sac"] if _dados_edit else ""), placeholder="Ex: atefcomercio@outlook.com", key="cli_sac")
                _sac_img_atual, _sac_img_larg_atual, _sac_img_afast_atual = (buscar_sac_imagem_cliente(_dados_edit["apelido"]) if _dados_edit else (None, None, None))
                st.markdown("**Imagem do SAC (opcional)**")
                st.caption("Para clientes cujo SAC é uma imagem (ex.: telefone + Instagram). Sai na mesma linha do 'SAC:', logo depois dele, com ou sem pilha.")
                if _sac_img_atual:
                    st.image(_sac_img_atual, width=160)
                _sac_img_up = st.file_uploader("Enviar/trocar imagem do SAC", type=["png", "jpg", "jpeg"], key="cli_sac_img_up")
                _cs1, _cs2 = st.columns(2)
                with _cs1:
                    _sac_img_larg = st.number_input("Largura da imagem (cm)", min_value=1.0, max_value=5.0,
                                                    value=float(_sac_img_larg_atual or 3.3), step=0.1, key="cli_sac_img_larg")
                with _cs2:
                    _sac_img_afast = st.number_input("Afastamento depois do 'SAC:' (cm)", min_value=0.0, max_value=2.0,
                                                     value=float(0.0 if _sac_img_afast_atual is None else _sac_img_afast_atual), step=0.05, key="cli_sac_img_afast")
                _sac_img_remover = st.checkbox("Remover a imagem do SAC deste cliente", value=False, key="cli_sac_img_rem") if _sac_img_atual else False
                st.caption("ℹ️ A Origem (ex: CHINA) é perguntada na hora de gerar a etiqueta, não aqui — pode variar de lote pra lote.")

            col_b1, col_b2, col_b3 = st.columns(3)
            with col_b1:
                _btn_label = "💾 Atualizar cliente" if _modo_edicao else "💾 Cadastrar cliente"
                if st.button(_btn_label, key="salvar_cliente_etiqueta", type="primary"):
                    if not (clean(_apelido) and clean(_razao) and clean(_cnpj)):
                        st.error("Preencha ao menos Apelido, Razão social e CNPJ.")
                    else:
                        salvar_cliente_etiqueta(
                            _apelido, _razao, _cnpj, _endereco, _sac,
                            (_dados_edit["origem"] if _dados_edit else ""),
                            id_existente=(_dados_edit["id"] if _dados_edit else None)
                        )
                        _msg_ok = f"Cliente '{_apelido}' atualizado ✅" if _modo_edicao else f"Cliente '{_apelido}' cadastrado ✅"
                        # imagem do SAC (tabela própria, ligada ao apelido)
                        if _sac_img_up is not None:
                            _sac_img_up.seek(0)
                            salvar_sac_imagem_cliente(_apelido, _sac_img_up.read(), _sac_img_up.name, _sac_img_larg, _sac_img_afast)
                        elif _sac_img_atual and _sac_img_remover:
                            excluir_sac_imagem_cliente(_apelido)
                        elif _sac_img_atual:
                            atualizar_medidas_sac_imagem_cliente(_apelido, _sac_img_larg, _sac_img_afast)
                        st.success(_msg_ok)
                        st.session_state.pop('cli_editar_apelido', None)
                        st.session_state.pop('cli_form_modo', None)
                        st.cache_data.clear()
                        st.rerun()
            with col_b2:
                if _dados_edit and st.button("🗑️ Excluir cliente", key="excluir_cliente_etiqueta"):
                    excluir_cliente_etiqueta(_dados_edit["id"])
                    st.success("Cliente excluído ✅")
                    st.session_state.pop('cli_editar_apelido', None)
                    st.session_state.pop('cli_form_modo', None)
                    st.cache_data.clear()
                    st.rerun()
            with col_b3:
                if st.button("✖️ Cancelar", key="cancelar_form_cli"):
                    st.session_state.pop('cli_editar_apelido', None)
                    st.session_state.pop('cli_form_modo', None)
                    st.rerun()

    with tab_logos:
        st.subheader("Logos de clientes")
        st.caption("Vincule uma logo a cada cliente. Na aba 🏭 Gerar, marque 'Adicionar logo' por etiqueta e posicione arrastando no preview.")

        _clientes_logo = listar_clientes_etiqueta()
        if _clientes_logo.empty:
            st.info("Nenhum cliente cadastrado. Adicione clientes na aba 'Clientes'.")
        else:
            _apelidos_logo = list(_clientes_logo['apelido'])
            _cli_sel_logo = st.selectbox("Selecionar cliente", _apelidos_logo, key="sel_cliente_logo")

            if _cli_sel_logo:
                _logo_bytes, _logo_nome, _, _ = buscar_logo_cliente(_cli_sel_logo)

                col_logo1, col_logo2 = st.columns([1, 1])
                with col_logo1:
                    st.markdown("**Logo atual:**")
                    if _logo_bytes:
                        st.image(_logo_bytes, caption=_logo_nome or "", width=180)
                    else:
                        st.info("Sem logo cadastrada.")
                with col_logo2:
                    _novo_logo = st.file_uploader("Enviar/substituir logo", type=["png", "jpg", "jpeg"], key="upload_logo_cli")
                    if _novo_logo and st.button("💾 Salvar logo", key="btn_salvar_logo_cli"):
                        _novo_logo.seek(0)
                        salvar_logo_cliente(_cli_sel_logo, _novo_logo.read(), _novo_logo.name)
                        st.success("Logo salva ✅")
                        st.cache_data.clear()
                        st.rerun()
                    if _logo_bytes and st.button("🗑️ Remover logo", key="btn_excluir_logo_cli"):
                        excluir_logo_cliente(_cli_sel_logo)
                        st.success("Logo removida ✅")
                        st.cache_data.clear()
                        st.rerun()
                    if _logo_bytes:
                        st.info("✅ Logo cadastrada. Ao gerar etiquetas deste cliente, marque '📌 Adicionar logo' por item e ajuste posição/tamanho no preview interativo.")

    with tab_selos:
        st.subheader("Modelos de selo (Word editável)")
        st.caption("Cadastre UMA VEZ os 4 modelos de selo em Word. O número de registro dentro deles é editável — na geração da etiqueta, o sistema substitui automaticamente pelo registro correto do cliente (vindo da aba Registros). Não usa mais OCR.")

        st.info("Cada modelo é um arquivo .docx com o selo desenhado e o número de registro como texto. O sistema detecta o número sozinho e troca pelo certo na hora de gerar.")

        for _vk, _vlabel in _VARIANTES_SELO_VALIDAS.items():
            with st.container(border=True):
                _modelo_atual = buscar_modelo_selo(_vk)
                col_m1, col_m2 = st.columns([2, 1])
                with col_m1:
                    st.markdown(f"**{_vlabel}**")
                    if _modelo_atual:
                        st.success(f"✅ Cadastrado: {_modelo_atual['nome']} | registro detectado no modelo: {_modelo_atual['registro_exemplo'] or '(não detectado)'}")
                    else:
                        st.warning("Ainda não cadastrado.")
                with col_m2:
                    if _modelo_atual and st.button("🗑️ Remover", key=f"remover_modelo_{_vk}"):
                        excluir_modelo_selo(_vk)
                        st.success("Modelo removido ✅")
                        st.cache_data.clear()
                        st.rerun()

                _up_modelo = st.file_uploader(f"Enviar/substituir modelo {_vlabel}", type=["docx"], key=f"upload_modelo_{_vk}")
                if _up_modelo and st.button(f"💾 Salvar modelo {_vlabel}", key=f"salvar_modelo_{_vk}"):
                    _up_modelo.seek(0)
                    _reg_detectado = salvar_modelo_selo(_vk, _up_modelo.read(), _up_modelo.name)
                    if _reg_detectado:
                        st.success(f"Modelo salvo ✅ | Número de registro detectado no modelo: {_reg_detectado} (será substituído na geração)")
                    else:
                        st.warning("Modelo salvo, mas não achei um número de registro (formato NNN NNN/AAAA) dentro dele. Confira se o número está como texto editável no Word.")
                    st.cache_data.clear()
                    st.rerun()

        st.divider()
        with st.container(border=True):
            st.markdown("**🧪 Testar substituição de registro**")
            st.caption("Veja como fica um selo com um registro específico, antes de usar na geração real.")
            col_t1, col_t2 = st.columns(2)
            with col_t1:
                _var_teste = st.selectbox("Variante", list(_VARIANTES_SELO_VALIDAS.keys()), format_func=lambda v: _VARIANTES_SELO_VALIDAS[v], key="var_teste_selo")
            with col_t2:
                _reg_teste = st.text_input("Número de registro", placeholder="Ex: 003565/2023", key="reg_teste_selo")
            if st.button("Gerar selo de teste", key="btn_teste_selo"):
                if not clean(_reg_teste):
                    st.error("Informe um número de registro.")
                else:
                    _docx_gerado = gerar_selo_com_registro(_var_teste, _reg_teste)
                    if _docx_gerado:
                        st.download_button(
                            "⬇️ Baixar selo de teste (.docx)",
                            _docx_gerado,
                            f"selo_teste_{_var_teste}.docx",
                            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                            key="download_selo_teste"
                        )
                        st.success("Selo gerado! Baixe e confira se o número ficou correto.")
                    else:
                        st.error(f"O modelo '{_VARIANTES_SELO_VALIDAS[_var_teste]}' ainda não foi cadastrado.")

    with tab_textos:
        st.subheader("Textos padrão da etiqueta")
        st.caption("Cadastre aqui os blocos de texto que entram nas etiquetas (advertências, instruções de pilha, restritivos de idade, indicações etc). Na geração, você escolhe qual texto usar em cada item.")

        with st.expander("📥 Importar os textos extraídos dos seus modelos reais (MODELO_ETIQUETA.docx)", expanded=False):
            st.caption(
                f"Insere de uma vez só os {len(_TEXTOS_PADRAO_SEED)} textos revisados com você "
                "(ATENÇÃO/INDICAÇÃO/ADVERTÊNCIA/CUIDADOS DE USO/COMPOSIÇÃO), separados por tipo de etiqueta. "
                "Pode rodar mais de uma vez sem duplicar — só insere o que ainda não existe."
            )
            if st.button("Importar agora", key="btn_importar_textos_seed"):
                _inseridos, _ja_existiam = importar_textos_padrao_seed()
                st.success(f"✅ {_inseridos} texto(s) importado(s). {_ja_existiam} já existiam e foram ignorados.")
                st.cache_data.clear()
                st.rerun()

        with st.expander("🔄 Sincronizar com arquivo Word atualizado (.docx)", expanded=False):
            st.caption(
                "Faça upload do arquivo Word com os modelos de etiqueta atualizados. "
                "O sistema compara cada texto com o banco: "
                "**novo** → insere automaticamente; **idêntico** → ignora; "
                "**ausente no arquivo** → mantém no banco (nada é deletado)."
            )
            _sync_file = st.file_uploader(
                "Selecione o arquivo .docx atualizado",
                type=["docx"],
                key="upload_sync_textos_docx"
            )
            if _sync_file:
                _sync_file.seek(0)
                _sync_bytes = _sync_file.read()
                # Pré-visualiza o que foi encontrado no arquivo
                _textos_preview, _err_prev = _extrair_textos_do_docx_sync(_sync_bytes)
                if _err_prev:
                    st.error(f"Não foi possível ler o arquivo: {_err_prev}")
                elif not _textos_preview:
                    st.warning("Nenhum bloco de texto reconhecível encontrado no arquivo (ATENÇÃO/INDICAÇÃO/ADVERTÊNCIA/etc.).")
                else:
                    st.success(f"Arquivo lido — {len(_textos_preview)} bloco(s) de texto encontrado(s).")
                    with st.expander("Ver textos encontrados no arquivo", expanded=False):
                        for _tp in _textos_preview:
                            st.markdown(f"**[{_tp['tipo']} / {_tp['categoria']}]** {_tp['conteudo'][:120]}{'...' if len(_tp['conteudo']) > 120 else ''}")

                    if st.button("▶️ Executar sincronização agora", key="btn_executar_sync_textos"):
                        _sync_file.seek(0)
                        _ins, _ign = sincronizar_textos_do_word(_sync_file.read())
                        st.cache_data.clear()
                        if _ins:
                            st.success(f"✅ {len(_ins)} texto(s) novo(s) inserido(s):")
                            for _i in _ins:
                                st.markdown(f"- **[{_i['tipo']} / {_i['categoria']}]** {_i['titulo_gerado']}")
                        if _ign:
                            st.info(f"ℹ️ {len(_ign)} texto(s) já existiam no banco e foram ignorados.")
                        if not _ins and not _ign:
                            st.info("Nenhuma alteração necessária.")
                        st.rerun()

        st.info("💡 **Como marcar negrito:** coloque o trecho entre dois asteriscos de cada lado. Ex: `**ATENÇÃO:** não recomendável...` — na etiqueta gerada, 'ATENÇÃO:' fica em negrito e os asteriscos somem.")

        st.info("🎯 **Marcador de idade:** onde entra a idade/meses, escreva `{IDADE}`. Na geração, o sistema detecta do Excel e substitui automaticamente (ex: '03 (TRÊS) ANOS' ou '06 MESES'). Você poderá corrigir na hora se ele errar.\n\nEx: `ATENÇÃO: NÃO RECOMENDÁVEL PARA CRIANÇAS MENORES DE {IDADE} POR CONTER PARTES PEQUENAS...`")

        _CATEGORIAS_TEXTO = ["ATENÇÃO", "INDICAÇÃO", "ADVERTÊNCIA", "CUIDADOS DE USO", "COMPOSIÇÃO", "RESTRITIVO", "OUTROS"]
        _TIPOS_TEXTO = {"padrao": "Padrão", "pilha": "C/ Pilha", "maquiagem": "Maquiagem", "massa": "Massa de Modelar"}

        with st.container(border=True):
            col_txt1, col_txt2 = st.columns([1, 3])
            with col_txt1:
                tipo_texto = st.selectbox("Tipo de etiqueta", list(_TIPOS_TEXTO.keys()), format_func=lambda t: _TIPOS_TEXTO[t], key="tipo_texto_etiqueta")
                cat_texto = st.selectbox("Categoria", _CATEGORIAS_TEXTO, key="cat_texto_etiqueta")
                titulo_texto = st.text_input("Título/apelido (pra você identificar)", placeholder="Ex: Advertência padrão pilha", key="titulo_texto_etiqueta")
            with col_txt2:
                conteudo_texto = st.text_area("Conteúdo do texto (use **texto** para negrito)", height=150, placeholder="Ex: **ATENÇÃO:** NÃO RECOMENDÁVEL PARA CRIANÇAS MENORES DE 03 ANOS...", key="conteudo_texto_etiqueta")

            if clean(conteudo_texto):
                st.markdown("**Pré-visualização (como vai aparecer na etiqueta):**")
                _preview_texto = conteudo_texto
                if "{IDADE}" in _preview_texto:
                    _preview_texto = _preview_texto.replace("{IDADE}", "03 (TRÊS) ANOS")
                    st.caption("(No exemplo abaixo, {IDADE} foi preenchido com '03 (TRÊS) ANOS' só pra ilustrar — na geração real, vem do Excel.)")
                st.markdown(
                    f"<div style='border:1px solid #ddd;border-radius:6px;padding:10px;background:#fafafa'>{texto_para_preview_html(_preview_texto)}</div>",
                    unsafe_allow_html=True
                )

            if st.button("💾 Salvar texto", key="salvar_texto_etiqueta_btn"):
                if not (clean(titulo_texto) and clean(conteudo_texto)):
                    st.error("Preencha o título e o conteúdo do texto.")
                else:
                    salvar_texto_etiqueta(cat_texto, titulo_texto, conteudo_texto, tipo=tipo_texto)
                    st.success("Texto salvo ✅")
                    st.cache_data.clear()
                    st.rerun()

        st.divider()
        st.markdown("**Textos já cadastrados:**")
        df_textos = listar_textos_etiqueta()
        if df_textos.empty:
            st.info("Nenhum texto cadastrado ainda.")
        else:
            for _tipo_grupo, _df_grupo in df_textos.groupby('tipo'):
                st.markdown(f"##### {_TIPOS_TEXTO.get(_tipo_grupo, _tipo_grupo)}")
                for _, row in _df_grupo.iterrows():
                    with st.expander(f"[{row['categoria']}] {row['titulo']}"):
                        # Mostra já formatado (negrito aplicado), como vai sair na etiqueta
                        st.markdown(
                            f"<div style='border:1px solid #eee;border-radius:6px;padding:8px;background:#fafafa'>{texto_para_preview_html(row['conteudo'])}</div>",
                            unsafe_allow_html=True
                        )
                        st.caption(f"Texto salvo (com marcação): {row['conteudo'][:150]}{'...' if len(str(row['conteudo'])) > 150 else ''}")
                        if st.button("🗑️ Excluir", key=f"excluir_texto_{row['id']}"):
                            excluir_texto_etiqueta(row['id'])
                            st.success("Texto excluído ✅")
                            st.cache_data.clear()
                            st.rerun()

    with tab_genericos:
        st.subheader("Imagens genéricas reaproveitáveis")
        st.caption("Essas imagens são as mesmas em qualquer etiqueta (não mudam por cliente/fábrica) — cadastra uma vez só e o sistema reaproveita sempre que aplicável.")

        col_gen1, col_gen2, col_gen3 = st.columns(3)

        with col_gen1:
            st.markdown("**Chorão -3 anos**")
            st.caption("Usado em produtos com indicativo em ANOS.")
            chorao_atual_bytes, chorao_atual_nome = buscar_asset_generico("chorao")
            if chorao_atual_bytes:
                st.image(chorao_atual_bytes, caption=f"Atual: {chorao_atual_nome}", width=120)
            else:
                st.info("Não cadastrado.")
            novo_chorao = st.file_uploader("Enviar/substituir", type=["jpg", "jpeg", "png"], key="upload_chorao_generico")
            if novo_chorao and st.button("💾 Salvar", key="salvar_chorao_generico"):
                novo_chorao.seek(0)
                salvar_asset_generico("chorao", novo_chorao.read(), novo_chorao.name)
                st.success("Chorão -3 anos salvo ✅")
                st.cache_data.clear()
                st.rerun()

        with col_gen2:
            st.markdown("**Chorão -18 meses**")
            st.caption("Usado em +18m c/ corda, ou +18m c/ restritivo -18m.")
            chorao18_atual_bytes, chorao18_atual_nome = buscar_asset_generico("chorao18")
            if chorao18_atual_bytes:
                st.image(chorao18_atual_bytes, caption=f"Atual: {chorao18_atual_nome}", width=120)
            else:
                st.info("Não cadastrado.")
            novo_chorao18 = st.file_uploader("Enviar/substituir", type=["jpg", "jpeg", "png"], key="upload_chorao18_generico")
            if novo_chorao18 and st.button("💾 Salvar", key="salvar_chorao18_generico"):
                novo_chorao18.seek(0)
                salvar_asset_generico("chorao18", novo_chorao18.read(), novo_chorao18.name)
                st.success("Chorão -18 meses salvo ✅")
                st.cache_data.clear()
                st.rerun()

        with col_gen3:
            st.markdown("**Pilha/bateria**")
            st.caption("Usado em produtos com PILHA ou BATERIA no nome.")
            pilha_atual_bytes, pilha_atual_nome = buscar_asset_generico("pilha")
            if pilha_atual_bytes:
                st.image(pilha_atual_bytes, caption=f"Atual: {pilha_atual_nome}", width=120)
            else:
                st.info("Não cadastrado.")
            nova_pilha = st.file_uploader("Enviar/substituir", type=["jpg", "jpeg", "png"], key="upload_pilha_generico")
            if nova_pilha and st.button("💾 Salvar", key="salvar_pilha_generico"):
                nova_pilha.seek(0)
                salvar_asset_generico("pilha", nova_pilha.read(), nova_pilha.name)
                st.success("Imagem de pilha/bateria salva ✅")
                st.cache_data.clear()
                st.rerun()

    with tab_lista:
        st.subheader("Selos cadastrados por Cliente/Fábrica/Família")
        df_selos = listar_selos_registro()

        if df_selos.empty:
            st.info("Nenhum selo cadastrado ainda.")
        else:
            st.dataframe(normalizar_df_para_exibicao(df_selos), use_container_width=True)

            opcoes_excluir_selo = [
                f"ID {row['id']} | {row['cliente_base']} | {row['fabrica']} | Família {row['familia']}"
                for _, row in df_selos.iterrows()
            ]
            escolha_excluir_selo = st.selectbox("Selo pra excluir", opcoes_excluir_selo, key="select_excluir_selo")
            if st.button("🗑️ Excluir selo selecionado", key="btn_excluir_selo"):
                id_para_excluir = int(escolha_excluir_selo.split("ID ")[1].split(" |")[0])
                excluir_selo_registro(id_para_excluir)
                st.success("Selo excluído ✅")
                st.cache_data.clear()
                st.rerun()

        st.divider()
        st.subheader("Assets genéricos cadastrados")
        df_genericos = listar_assets_genericos()
        if df_genericos.empty:
            st.info("Nenhum asset genérico cadastrado ainda.")
        else:
            st.dataframe(normalizar_df_para_exibicao(df_genericos), use_container_width=True)


# ==========================================
# PÁGINA: GERAR DESCRIÇÕES
# ==========================================
if _is_active("gerar_descricoes"):
    import re as _re_gd
    import base64 as _b64_gd

    st.title("✍️ Gerar Descrições")
    st.caption(
        "Gera descrições técnicas no padrão do banco de dados a partir de um arquivo "
        "com medidas e quantidades de peças. As imagens dos produtos embutidas no Excel "
        "são extraídas e exibidas para identificação visual de cada item."
    )

    # ---- Análise dos padrões existentes no banco ----
    # Formato real das descrições:
    # "{TIPO PRODUTO}, MEDIDAS {L}X{A}X{P}CM, MECANISMO {MEC}, C/ {N} PEÇAS"
    # As medidas ficam APÓS a palavra "MEDIDAS" e ANTES de ", MECANISMO".
    def _analisar_padroes_gd():
        _nomes_raw = pd.read_sql_query(
            """SELECT DISTINCT UPPER(TRIM(nome)) AS nome
               FROM sistema5_itens
               WHERE nome IS NOT NULL AND TRIM(nome) != ''
               ORDER BY nome""",
            conn
        )['nome'].tolist()

        # Captura dimensões depois de "MEDIDAS" (palavra-chave obrigatória)
        _pat_med = _re_gd.compile(
            r'MEDIDAS?\s*[:\-]?\s*'
            r'((?:\d+(?:[.,]\d+)?\s*[Xx×*]\s*)+\d+(?:[.,]\d+)?)'
            r'\s*(CM|MM|M\b)?',
            _re_gd.IGNORECASE
        )
        # Captura mecanismo depois de "MECANISMO"
        _pat_mec = _re_gd.compile(
            r'MECANISMOS?\s*[:\-]?\s*([^,\n]+)',
            _re_gd.IGNORECASE
        )
        # Captura quantidade de peças
        _pat_qtd = _re_gd.compile(
            r'C[/\s]\s*(\d+)\s*PE[CÇ]AS?',
            _re_gd.IGNORECASE
        )

        _com_medida, _sem_medida = [], []
        _tipos_freq, _mecs_freq  = {}, {}

        for _n in _nomes_raw:
            _n = _n.strip()
            _m_med = _pat_med.search(_n)
            if _m_med:
                _dims_str = _m_med.group(1)
                _unid_str = (_m_med.group(2) or 'CM').upper()
                _n_dims   = len(_re_gd.split(r'\s*[Xx×*]\s*', _dims_str))

                # Tipo de produto = tudo antes de "MEDIDAS" (sem vírgula/espaço final)
                _produto = _n[:_m_med.start()].strip().rstrip(',').strip()
                _produto = _re_gd.sub(r'\s+', ' ', _produto)

                # Mecanismo
                _m_mec  = _pat_mec.search(_n)
                _mec    = _m_mec.group(1).strip().rstrip(',').strip() if _m_mec else ''

                # Quantidade
                _m_qtd  = _pat_qtd.search(_n)
                _qtd_v  = int(_m_qtd.group(1)) if _m_qtd else None

                _com_medida.append({
                    'nome_original': _n, 'n_dims': _n_dims, 'unidade': _unid_str,
                    'produto': _produto, 'mecanismo': _mec, 'qtd': _qtd_v
                })
                if _produto:
                    _tipos_freq[_produto] = _tipos_freq.get(_produto, 0) + 1
                if _mec:
                    _mecs_freq[_mec] = _mecs_freq.get(_mec, 0) + 1
            else:
                _sem_medida.append(_n)

        _df_com = pd.DataFrame(_com_medida) if _com_medida else pd.DataFrame()
        _tipos_df = (
            pd.DataFrame(sorted(_tipos_freq.items(), key=lambda x: -x[1]),
                         columns=['Tipo de Produto', 'Ocorrências']).head(50)
            if _tipos_freq else pd.DataFrame()
        )
        _mecs_df = (
            pd.DataFrame(sorted(_mecs_freq.items(), key=lambda x: -x[1]),
                         columns=['Mecanismo', 'Ocorrências']).head(30)
            if _mecs_freq else pd.DataFrame()
        )
        return _df_com, _sem_medida, len(_nomes_raw), _tipos_df, _mecs_df

    if "gd_padroes" not in st.session_state:
        st.session_state["gd_padroes"] = None

    with st.expander("📊 Padrões aprendidos do banco", expanded=False):
        st.caption(
            "Formato detectado: **{TIPO PRODUTO}, MEDIDAS {L}X{A}X{P}CM, MECANISMO {MEC}, C/ {N} PEÇAS**"
        )
        if st.button("🔍 Analisar padrões agora", key="btn_anal_padroes"):
            with st.spinner("Analisando…"):
                st.session_state["gd_padroes"] = _analisar_padroes_gd()
        _anal = st.session_state["gd_padroes"]
        if _anal:
            _df_com_a, _sem_med_a, _total_a, _tipos_a, _mecs_a = _anal
            _col_a1, _col_a2, _col_a3, _col_a4 = st.columns(4)
            _col_a1.metric("Total de descrições", _total_a)
            _col_a2.metric("Com MEDIDAS", len(_df_com_a))
            _col_a3.metric("Sem MEDIDAS", len(_sem_med_a))
            _col_a4.metric("Com qtd de peças",
                int(_df_com_a['qtd'].notna().sum()) if not _df_com_a.empty else 0)
            if not _df_com_a.empty:
                _col_b1, _col_b2, _col_b3 = st.columns(3)
                with _col_b1:
                    st.markdown("**Nº de dimensões mais comum:**")
                    st.dataframe(_df_com_a['n_dims'].value_counts()
                                 .rename_axis('Nº dims').reset_index(name='Ocorrências'),
                                 use_container_width=True, hide_index=True)
                with _col_b2:
                    st.markdown("**Top tipos de produto:**")
                    st.dataframe(_tipos_a, use_container_width=True, hide_index=True)
                with _col_b3:
                    st.markdown("**Top mecanismos:**")
                    if not _mecs_a.empty:
                        st.dataframe(_mecs_a, use_container_width=True, hide_index=True)
                    else:
                        st.caption("Nenhum 'MECANISMO' encontrado nas descrições.")
        else:
            st.info("Clique em 'Analisar padrões agora' para ver os formatos do banco.")

        # ---- Debug: mostra exemplos reais do banco + testador de regex ----
        with st.expander("🔬 Debug: ver exemplos reais do banco de dados", expanded=False):
            _ex_rows = _debug_nomes_sistema5()
            if _ex_rows:
                st.markdown("**Primeiros 30 registros da coluna `nome`:**")
                for _i, _ex_n in enumerate(_ex_rows, 1):
                    st.code(f"{_i:02d}. {_ex_n}", language=None)
            else:
                st.warning("Nenhum registro encontrado na tabela sistema5_itens.")

            st.divider()
            st.markdown("**Teste rápido de regex:** cole uma descrição abaixo e veja o que o sistema extrai")
            _ex_input = st.text_area("Cole uma descrição exemplo aqui:", key="gd_debug_ex", height=80)
            if _ex_input.strip():
                import re as _re_dbg
                _p_med = _re_dbg.compile(
                    r'MEDIDAS?\s*[:\-]?\s*((?:\d+(?:[.,]\d+)?\s*[Xx×*]\s*)+\d+(?:[.,]\d+)?)\s*(CM|MM|M\b)?',
                    _re_dbg.IGNORECASE
                )
                _p_mec = _re_dbg.compile(r'MECANISMOS?\s*[:\-]?\s*([^,\n]+)', _re_dbg.IGNORECASE)
                _p_qtd = _re_dbg.compile(r'C[/\s]\s*(\d+)\s*PE[CÇ]AS?', _re_dbg.IGNORECASE)
                _m_med_d = _p_med.search(_ex_input.strip().upper())
                _m_mec_d = _p_mec.search(_ex_input.strip().upper())
                _m_qtd_d = _p_qtd.search(_ex_input.strip().upper())
                st.markdown("**Resultado da extração:**")
                if _m_med_d:
                    _prod_d = _ex_input.strip().upper()[:_m_med_d.start()].strip().rstrip(',').strip()
                    st.success(f"✅ MEDIDAS encontrado: `{_m_med_d.group(1)}` (unidade: `{_m_med_d.group(2) or 'CM'}`)")
                    st.info(f"Tipo de produto extraído: `{_prod_d}`")
                else:
                    st.error("❌ Palavra 'MEDIDAS' não encontrada — o sistema não consegue extrair as dimensões desta descrição")
                    st.markdown("**Dica:** A descrição precisa conter a palavra `MEDIDAS` seguida das dimensões, ex: `MEDIDAS 30X20X10CM`")
                if _m_mec_d:
                    st.success(f"✅ MECANISMO encontrado: `{_m_mec_d.group(1).strip()}`")
                else:
                    st.warning("⚠️ Palavra 'MECANISMO' não encontrada")
                if _m_qtd_d:
                    st.success(f"✅ Quantidade: `{_m_qtd_d.group(1)} PEÇAS`")
                else:
                    st.warning("⚠️ 'C/ N PEÇAS' não encontrado")

    st.divider()

    # ---- Funções de suporte a imagens ----
    def _extrair_imagens_xlsx(_file_bytes):
        """
        Extrai imagens embutidas do xlsx e mapeia pelo índice da linha de dados (0-based).
        Retorna dict {data_row_0based: img_bytes}.
        Imagens em Excel são shapes "flutuantes" — têm âncora (row, col) mas não ficam
        literalmente dentro de células. Usamos _from.row do TwoCellAnchor (openpyxl)
        para saber em qual linha a imagem começa.
        """
        _mapa = {}
        try:
            from openpyxl import load_workbook as _lwb_img
            _wb_img = _lwb_img(BytesIO(_file_bytes))
            _ws_img = _wb_img.active

            # Descobrir linha do cabeçalho (igual ao _parse_excel_order)
            _idx_hdr = None
            for _i, _row_cells in enumerate(_ws_img.iter_rows(min_row=1, max_row=min(30, _ws_img.max_row))):
                for _cell in _row_cells:
                    _rgb_hdr = getattr(getattr(getattr(_cell, 'fill', None), 'fgColor', None), 'rgb', None)
                    if _rgb_hdr and any(c in str(_rgb_hdr).upper() for c in ("00CCFF", "00B0F0")):
                        _idx_hdr = _i
                        break
                    _val_hdr = str(_cell.value or '').strip().upper()
                    if _val_hdr in ('REFERENCIA', 'REFERÊNCIA', 'REF'):
                        _idx_hdr = _i
                if _idx_hdr is not None:
                    break
            if _idx_hdr is None:
                _idx_hdr = 0  # fallback: assume primeira linha como cabeçalho

            for _img_obj in (_ws_img._images or []):
                try:
                    _anchor = _img_obj.anchor
                    # TwoCellAnchor tem _from; OneCellAnchor também tem _from
                    if hasattr(_anchor, '_from'):
                        _row_xlsx = _anchor._from.row   # 0-indexed (linha 1 do Excel = índice 0)
                    elif hasattr(_anchor, 'row'):
                        _row_xlsx = _anchor.row
                    else:
                        continue

                    # Índice relativo à primeira linha de dados
                    _data_idx = _row_xlsx - (_idx_hdr + 1)
                    if _data_idx < 0:
                        continue

                    _img_bytes_raw = _img_obj._data()
                    if _img_bytes_raw:
                        # Guarda só a primeira imagem por linha (geralmente só há uma)
                        if _data_idx not in _mapa:
                            _mapa[_data_idx] = _img_bytes_raw
                except Exception:
                    continue
        except Exception:
            pass
        return _mapa

    def _img_para_uri(_img_bytes, _max_px=160):
        """Converte bytes de imagem para data URI base64 (thumbnail pequeno para a tabela)."""
        try:
            from PIL import Image as _PILg
            _pil = _PILg.open(BytesIO(_img_bytes)).convert("RGB")
            _pil.thumbnail((_max_px, _max_px), _PILg.LANCZOS)
            _buf_uri = BytesIO()
            _pil.save(_buf_uri, format='PNG', optimize=True)
            _enc = _b64_gd.b64encode(_buf_uri.getvalue()).decode()
            return f"data:image/png;base64,{_enc}"
        except Exception:
            return None

    def _ocr_texto_imagem(_img_bytes):
        """
        Tenta extrair texto da imagem do produto via Tesseract.
        Útil quando a imagem tem legenda ou nome do produto impresso.
        Retorna string com texto encontrado (pode ser vazio).
        """
        try:
            import pytesseract as _pytess_gd
            from PIL import Image as _PILg2, ImageEnhance as _IEg2
            _pil2 = _PILg2.open(BytesIO(_img_bytes)).convert("L")
            _w2, _h2 = _pil2.size
            _pil2 = _pil2.resize((_w2 * 3, _h2 * 3), _PILg2.LANCZOS)
            _pil2 = _IEg2.Contrast(_pil2).enhance(2.0)
            _txt2 = _pytess_gd.image_to_string(_pil2, lang='por', config='--psm 11 --oem 3')
            return _re_gd.sub(r'\s+', ' ', _txt2).strip()
        except Exception:
            return ''

    # ---- Chave API Claude (visível, com fallback de env var) ----
    import os as _os_gd
    _env_key_gd = _os_gd.environ.get("ANTHROPIC_API_KEY", "")
    _saved_key_gd = st.session_state.get("gd_api_key_val", _env_key_gd)

    _col_key1, _col_key2 = st.columns([3, 1])
    with _col_key1:
        _api_key_gd = st.text_input(
            "🔑 Chave API Anthropic (para identificar produtos via IA)",
            value=_saved_key_gd,
            type="password", key="gd_api_key_input",
            placeholder="sk-ant-api03-...",
            help="Obtenha em console.anthropic.com. Com a chave, o sistema analisa a foto, "
                 "identifica o tipo de produto, busca similares no banco e gera a descrição completa."
        )
    with _col_key2:
        st.write("")
        st.write("")
        if _api_key_gd:
            st.success("✅ IA ativa")
        else:
            st.error("❌ Sem chave")

    if _api_key_gd:
        st.session_state["gd_api_key_val"] = _api_key_gd
    else:
        _api_key_gd = _saved_key_gd

    if not _api_key_gd:
        st.info(
            "**Como funciona com a chave API:**\n"
            "1. Claude analisa a foto do produto\n"
            "2. Identifica o tipo (ex: VARINHA MÁGICA, BRINQUEDO ANIMAL)\n"
            "3. Busca produtos similares no banco de dados\n"
            "4. Se achar similar → troca só as medidas, preserva o resto\n"
            "5. Se não achar → gera descrição completa no padrão INMETRO\n\n"
            "Sem a chave, só funciona busca por referência (REF)."
        )

    st.divider()

    # ===== MODO FOTO: produto único =====
    st.subheader("📸 Descrever por Foto")
    st.caption(
        "Envie uma foto do produto. O sistema pesquisa no banco de dados, identifica o tipo, "
        "descobre a fábrica/família e gera a descrição no padrão INMETRO. Dimensões: informe manualmente."
    )

    _col_foto_up, _col_foto_opts = st.columns([1, 1])
    with _col_foto_up:
        _foto_unica_gd = st.file_uploader(
            "Foto do produto (JPG, PNG, WEBP)",
            type=["jpg", "jpeg", "png", "webp", "bmp"],
            key="gd_foto_unica_up"
        )
    with _col_foto_opts:
        _dims_foto_gd = st.text_input(
            "📏 Medidas (ex: 30X20X10CM)",
            key="gd_dims_foto_manual",
            placeholder="30X20X10CM",
            help="Informe as dimensões exatas do produto. Exemplo: 30X20X10CM ou 15X15X15CM"
        )
        _qtd_foto_gd = st.text_input(
            "🧩 Qtd de peças (vazio = 1)",
            key="gd_qtd_foto_manual",
            placeholder="1",
            help="Total de peças no conjunto. Deixe vazio se for produto unitário."
        )

    if _foto_unica_gd:
        _foto_bytes_gd = _foto_unica_gd.read()

        _colf_prev, _colf_res = st.columns([1, 2])
        with _colf_prev:
            st.image(_foto_bytes_gd, caption="Foto enviada", width=220)

        with _colf_res:
            if not _api_key_gd:
                st.warning("⚠️ Configure a chave API Claude (campo acima) para gerar a descrição.")
            else:
                _foto_key_cache = f"gd_foto_{hash(_foto_bytes_gd)}_{_dims_foto_gd}_{_qtd_foto_gd}"

                _btn_gerar_foto = st.button("🚀 Gerar Descrição", key="btn_gerar_foto_unica", type="primary")

                if _btn_gerar_foto:
                    st.session_state.pop(_foto_key_cache, None)

                if _btn_gerar_foto or st.session_state.get(_foto_key_cache):
                    if not st.session_state.get(_foto_key_cache):
                        with st.spinner("Analisando foto e consultando banco de dados…"):

                            _FAIXA_RULES_FT = [
                                (['CHOCALHO'],             '+18 MESES', None),
                                (['MORDEDOR'],             '+0 MESES',  None),
                                (['PELÚCIA'],              '+0 MESES',  None),
                                (['PELUCIA'],              '+0 MESES',  None),
                                (['BEBÊ'],                 '+0 MESES',  None),
                                (['BEBE'],                 '+0 MESES',  None),
                                (['APERTAR'],              '+18 MESES', '-3 ANOS'),
                                (['BOLA', 'GIRAT'],        '+3 ANOS',   '-3 ANOS'),
                                (['BOLA', 'INTERATIV'],    '+3 ANOS',   '-3 ANOS'),
                                (['BOLA', 'SALTIT'],       '+18 MESES', None),
                                (['BOLA'],                 '+3 ANOS',   None),
                                (['PIÃO', 'GIRATORI'],     '+3 ANOS',   '-3 ANOS'),
                                (['PIAO', 'GIRATORI'],     '+3 ANOS',   '-3 ANOS'),
                                (['PIÃO'],                 '+3 ANOS',   '-3 ANOS'),
                                (['PIAO'],                 '+3 ANOS',   '-3 ANOS'),
                                (['BEYBLADE'],             '+6 ANOS',   '-3 ANOS'),
                                (['FIDGET', 'SPINNER'],    '+6 ANOS',   '-3 ANOS'),
                                (['CUBO', 'MÁGICO'],       '+6 ANOS',   '-3 ANOS'),
                                (['CUBO', 'MAGICO'],       '+6 ANOS',   '-3 ANOS'),
                                (['VARINHA', 'MÁGICA'],    '+3 ANOS',   '-3 ANOS'),
                                (['VARINHA', 'MAGICA'],    '+3 ANOS',   '-3 ANOS'),
                                (['VARINHA'],              '+3 ANOS',   '-3 ANOS'),
                                (['PISTOLA', 'ÁGUA'],      '+3 ANOS',   '-3 ANOS'),
                                (['PISTOLA', 'AGUA'],      '+3 ANOS',   '-3 ANOS'),
                                (['PISTOLA', 'BOLHA'],     '+3 ANOS',   '-3 ANOS'),
                                (['PISTOLA'],              '+6 ANOS',   '-3 ANOS'),
                                (['ESPADA'],               '+3 ANOS',   '-3 ANOS'),
                                (['BONECA'],               '+3 ANOS',   '-3 ANOS'),
                                (['FIGURA', 'AÇÃO'],       '+3 ANOS',   '-3 ANOS'),
                                (['FIGURA', 'ACAO'],       '+3 ANOS',   '-3 ANOS'),
                                (['CONTROLE', 'REMOTO'],   '+6 ANOS',   '-3 ANOS'),
                                (['CARRINHO'],             '+3 ANOS',   '-3 ANOS'),
                                (['VEÍCULO'],              '+3 ANOS',   '-3 ANOS'),
                                (['VEICULO'],              '+3 ANOS',   '-3 ANOS'),
                                (['MAQUIAGEM'],            '+3 ANOS',   '-3 ANOS'),
                                (['ESMALTE'],              '+6 ANOS',   '-3 ANOS'),
                                (['DARDO'],                '+6 ANOS',   '-6 ANOS'),
                                (['NERF'],                 '+6 ANOS',   '-3 ANOS'),
                                (['BRINQUEDO'],            '+3 ANOS',   '-3 ANOS'),
                            ]

                            def _det_faixa_ft(_tipo):
                                _t = (_tipo or '').upper()
                                for _ps, _ind, _res in _FAIXA_RULES_FT:
                                    if all(p in _t for p in _ps):
                                        return _ind, _res
                                return '+3 ANOS', '-3 ANOS'

                            def _abrev_ft(_desc, _max=200):
                                if len(_desc) <= _max:
                                    return _desc
                                _d = _desc
                                for _ov, _nv in [
                                    ('INDICATIVO', 'IND.'), ('RESTRITIVO', 'REST.'),
                                    ('PRODUZIDO', 'PROD.'), ('ANOS', 'A'),
                                    ('MESES', 'MES.'), ('PLÁSTICO', 'PLAST.'),
                                    ('PLASTICO', 'PLAST.'), ('CONTROLE', 'CONT.'),
                                    ('REMOTO', 'REM.'), ('VELOCIDADE', 'VEL.'),
                                    ('MEDIDAS', 'MED.'),
                                ]:
                                    _d = _re_gd.sub(r'\b' + _ov + r'\b', _nv, _d, flags=_re_gd.IGNORECASE)
                                return _d[:_max].rstrip(',; ') if len(_d) > _max else _d

                            def _buscar_exemplos_ft(_tipo, _n=25):
                                _exs_ft = []
                                if _tipo:
                                    _pals_ft = [p for p in _tipo.upper().split() if len(p) > 3]
                                    if _pals_ft:
                                        for _np_ft in range(min(len(_pals_ft), 3), 0, -1):
                                            _cond_ft = ' AND '.join(
                                                f"UPPER(nome) LIKE '%{p}%'" for p in _pals_ft[:_np_ft]
                                            )
                                            try:
                                                _q_ft = pd.read_sql_query(
                                                    f"SELECT DISTINCT UPPER(TRIM(nome)) AS n "
                                                    f"FROM sistema5_itens "
                                                    f"WHERE nome IS NOT NULL AND LENGTH(TRIM(nome))>20 "
                                                    f"AND ({_cond_ft}) ORDER BY RANDOM() LIMIT 20",
                                                    conn
                                                )['n'].tolist()
                                                _exs_ft.extend(_q_ft)
                                                if len(_exs_ft) >= 15:
                                                    break
                                            except Exception:
                                                pass
                                try:
                                    _q2_ft = pd.read_sql_query(
                                        "SELECT DISTINCT UPPER(TRIM(nome)) AS n FROM sistema5_itens "
                                        "WHERE nome IS NOT NULL AND LENGTH(TRIM(nome))>30 "
                                        "AND UPPER(nome) LIKE '%MEDIDAS%' AND UPPER(nome) LIKE '%ANOS%' "
                                        "ORDER BY RANDOM() LIMIT 15", conn
                                    )['n'].tolist()
                                    _exs_ft = list(dict.fromkeys(_exs_ft + _q2_ft))
                                except Exception:
                                    pass
                                return _exs_ft[:_n]

                            def _buscar_fab_fam_ft(_tipo):
                                if not _tipo:
                                    return '', ''
                                _pals_ff = [p for p in _tipo.upper().split() if len(p) > 3]
                                if not _pals_ff:
                                    return '', ''
                                _cond_ff = ' AND '.join(
                                    f"UPPER(nome) LIKE '%{p}%'" for p in _pals_ff[:2]
                                )
                                try:
                                    _q_ff = pd.read_sql_query(
                                        f"SELECT fabrica, familia, COUNT(*) AS cnt "
                                        f"FROM sistema5_itens "
                                        f"WHERE nome IS NOT NULL AND ({_cond_ff}) "
                                        f"AND fabrica IS NOT NULL AND TRIM(fabrica) != '' "
                                        f"GROUP BY fabrica, familia ORDER BY cnt DESC LIMIT 5",
                                        conn
                                    )
                                    if not _q_ff.empty:
                                        return (
                                            str(_q_ff.iloc[0]['fabrica'] or ''),
                                            str(_q_ff.iloc[0]['familia'] or '')
                                        )
                                except Exception:
                                    pass
                                return '', ''

                            def _claude_tipo_ft(_img_bytes, _api_key):
                                try:
                                    import anthropic as _ant_ft
                                    import base64 as _b64_ft
                                    _client_ft = _ant_ft.Anthropic(api_key=_api_key)
                                    _b6_ft = _b64_ft.b64encode(_img_bytes).decode()
                                    _mt_ft = "image/png" if _img_bytes[:4] == b'\x89PNG' else "image/jpeg"
                                    _prompt_ft = (
                                        "Analise a imagem e identifique o tipo EXATO do produto brinquedo.\n"
                                        "Responda APENAS com o tipo em PORTUGUÊS BRASILEIRO, MAIÚSCULAS, máximo 5 palavras.\n\n"
                                        "DISTINÇÕES CRÍTICAS:\n"
                                        "  PIÃO = brinquedo que GIRA SOBRE UMA PONTA no chão — qualquer formato de corpo\n"
                                        "  BOLA GIRATÓRIA = bola que se APERTA COM A MÃO, sem ponta para girar no chão\n"
                                        "  FIDGET SPINNER = disco PLANO com rolamentos nas aletas\n"
                                        "  VARINHA MAGICA = bastão longo (sem fantasia/saia a menos que apareça)\n"
                                        "  PISTOLA DE BOLHA = pistola que sopra bolhas de sabão\n\n"
                                        "EXEMPLOS: PIÃO GIRATÓRIO, BOLA GIRATÓRIA DINOSSAURO, VARINHA MAGICA LUMINOSA, "
                                        "CARRINHO CONTROLE REMOTO, PISTOLA DE AGUA, BONECA, CUBO MAGICO, "
                                        "BRINQUEDO ANIMAL DE APERTAR\n\n"
                                        "Responda SOMENTE o tipo, sem mais nada."
                                    )
                                    _r_ft = _client_ft.messages.create(
                                        model="claude-sonnet-4-6",
                                        max_tokens=20,
                                        messages=[{"role": "user", "content": [
                                            {"type": "image", "source": {
                                                "type": "base64", "media_type": _mt_ft, "data": _b6_ft}},
                                            {"type": "text", "text": _prompt_ft}
                                        ]}]
                                    )
                                    _t_ft = _r_ft.content[0].text.strip().upper()
                                    for _ov_ft, _nv_ft in [
                                        ('PEONZA', 'PIÃO'), ('TROMPO', 'PIÃO'), ('SPINNING TOP', 'PIÃO GIRATÓRIO')
                                    ]:
                                        _t_ft = _t_ft.replace(_ov_ft, _nv_ft)
                                    return _t_ft
                                except Exception:
                                    return ''

                            def _claude_gerar_ft(_img_bytes, _tipo, _dims, _qtd, _exemplos, _fabrica, _familia, _api_key):
                                try:
                                    import anthropic as _ant_gt
                                    import base64 as _b64_gt
                                    _client_gt = _ant_gt.Anthropic(api_key=_api_key)
                                    _b6_gt = _b64_gt.b64encode(_img_bytes).decode()
                                    _mt_gt = "image/png" if _img_bytes[:4] == b'\x89PNG' else "image/jpeg"
                                    _exs_txt_gt = '\n'.join(
                                        f'  {_ii+1}. {_ee}' for _ii, _ee in enumerate(_exemplos[:25])
                                    )
                                    _ind_gt, _res_gt = _det_faixa_ft(_tipo)
                                    _fab_hint_gt = f"Fabricante no banco: {_fabrica}\n" if _fabrica else ""
                                    _fam_hint_gt = f"Família no banco: {_familia}\n" if _familia else ""
                                    _prompt_gt = (
                                        "Você é especialista em certificação INMETRO Brasil (Portaria 302/2021).\n\n"
                                        "═══ BANCO DE DADOS — ESTUDE ESTE PADRÃO EXATO ═══\n"
                                        + _exs_txt_gt +
                                        "\n\n═══ PRODUTO A DESCREVER ═══\n"
                                        f"Tipo identificado: {_tipo or 'BRINQUEDO'}\n"
                                        f"Medidas: {_dims or 'VERIFICAR'}\n"
                                        f"Quantidade de peças: {_qtd or '1'}\n"
                                        + _fab_hint_gt + _fam_hint_gt +
                                        "\n═══ FAIXA ETÁRIA (Portaria 302/2021) ═══\n"
                                        f"INDICATIVO sugerido: {_ind_gt}\n"
                                        + (f"RESTRITIVO sugerido: {_res_gt}\n" if _res_gt else "RESTRITIVO: não obrigatório\n") +
                                        "\n═══ REGRAS OBRIGATÓRIAS ═══\n"
                                        "1. TUDO MAIÚSCULAS, PORTUGUÊS BRASILEIRO\n"
                                        "   PIÃO (nunca PEONZA/TROMPO), BONECA (nunca DOLL), VARINHA (nunca WAND)\n"
                                        "2. Descreva SOMENTE o produto principal visível na imagem\n"
                                        f"3. Inclua: MEDIDAS {_dims or 'VERIFICAR'}\n"
                                        "4. Inclua: MECANISMO [A PILHA / A CORDA / MANUAL / ELETRÔNICO / PRESSÃO]\n"
                                        "5. Se houver mais de 1 peça: inclua C/ [N] PEÇAS\n"
                                        f"6. Inclua: INDICATIVO {_ind_gt}\n"
                                        + (f"7. Inclua: RESTRITIVO {_res_gt}\n" if _res_gt else "7. Omita RESTRITIVO\n") +
                                        "8. Material: DE PLÁSTICO / DE METAL / DE MADEIRA\n"
                                        "9. Siga a estrutura dos exemplos acima EXATAMENTE\n"
                                        "10. MÁXIMO 200 CARACTERES\n"
                                        "    Abreviações: IND. REST. PROD. A MES. INJ. PLAST. CONT. REM. VEL. MED.\n\n"
                                        "Retorne APENAS a descrição técnica, sem explicações, sem aspas."
                                    )
                                    _r_gt = _client_gt.messages.create(
                                        model="claude-sonnet-4-6",
                                        max_tokens=400,
                                        messages=[{"role": "user", "content": [
                                            {"type": "image", "source": {
                                                "type": "base64", "media_type": _mt_gt, "data": _b6_gt}},
                                            {"type": "text", "text": _prompt_gt}
                                        ]}]
                                    )
                                    _d_gt = _r_gt.content[0].text.strip().upper()
                                    for _ov_gt, _nv_gt in [('PEONZA', 'PIÃO'), ('PIAO ', 'PIÃO '), ('TROMPO', 'PIÃO')]:
                                        _d_gt = _d_gt.replace(_ov_gt, _nv_gt)
                                    return _abrev_ft(_d_gt)
                                except Exception as _e_gt:
                                    return f'[ERRO: {_e_gt}]'

                            # --- Executar pipeline ---
                            _tipo_ft_res  = _claude_tipo_ft(_foto_bytes_gd, _api_key_gd)
                            _exs_ft_res   = _buscar_exemplos_ft(_tipo_ft_res, 25)
                            _fab_ft_res, _fam_ft_res = _buscar_fab_fam_ft(_tipo_ft_res)
                            _desc_ft_res  = _claude_gerar_ft(
                                _foto_bytes_gd,
                                _tipo_ft_res,
                                _dims_foto_gd.strip().upper() if _dims_foto_gd else '',
                                _qtd_foto_gd.strip() if _qtd_foto_gd else '1',
                                _exs_ft_res,
                                _fab_ft_res,
                                _fam_ft_res,
                                _api_key_gd
                            )
                            st.session_state[_foto_key_cache] = {
                                'tipo':     _tipo_ft_res,
                                'desc':     _desc_ft_res,
                                'fabrica':  _fab_ft_res,
                                'familia':  _fam_ft_res,
                                'exemplos': _exs_ft_res,
                            }

                    _res_ft = st.session_state.get(_foto_key_cache)
                    if _res_ft and isinstance(_res_ft, dict):
                        st.success("✅ Descrição gerada!")

                        _mc_ft1, _mc_ft2, _mc_ft3 = st.columns(3)
                        _mc_ft1.metric("Tipo identificado", _res_ft.get('tipo', '—'))
                        _mc_ft2.metric("Fabricante sugerido", _res_ft.get('fabrica', '—') or '—')
                        _mc_ft3.metric("Família sugerida", _res_ft.get('familia', '—') or '—')

                        _desc_ft_edit = st.text_area(
                            "📝 Descrição gerada (editável):",
                            value=_res_ft.get('desc', ''),
                            height=100,
                            key="gd_foto_desc_editavel",
                            help="Máximo 200 caracteres. Edite se necessário antes de copiar."
                        )
                        _chars_ft = len(_desc_ft_edit or '')
                        if _chars_ft > 200:
                            st.error(f"❌ {_chars_ft} caracteres — acima do limite de 200! Reduza a descrição.")
                        elif _chars_ft > 180:
                            st.warning(f"⚠️ {_chars_ft}/200 caracteres — próximo do limite.")
                        else:
                            st.caption(f"✅ {_chars_ft}/200 caracteres")

                        _col_fab_ft, _col_fam_ft = st.columns(2)
                        with _col_fab_ft:
                            st.text_input("🏭 Fabricante (editar se necessário):",
                                          value=_res_ft.get('fabrica', ''), key="gd_fab_ft_edit")
                        with _col_fam_ft:
                            st.text_input("🏷️ Família (editar se necessário):",
                                          value=_res_ft.get('familia', ''), key="gd_fam_ft_edit")

                        _n_exs_ft = len(_res_ft.get('exemplos', []))
                        with st.expander(f"📚 {_n_exs_ft} exemplos do banco usados na geração", expanded=False):
                            for _i_ex_ft, _ex_ft in enumerate(_res_ft.get('exemplos', []), 1):
                                st.code(f"{_i_ex_ft:02d}. {_ex_ft}", language=None)

                        st.caption("💡 Use Ctrl+A na caixa de descrição para selecionar e copiar tudo.")

    st.divider()

    # ===== MODO SEM IA: Template Manual =====
    st.subheader("🔍 Descrever Sem IA — Template Manual")
    st.caption(
        "Sem custo de API. Envie uma foto (opcional) para buscar produtos similares no banco, "
        "preencha os campos e o sistema monta a descrição no padrão INMETRO automaticamente."
    )

    _FAIXA_RULES_SAI = [
        (['PELÚCIA'],            '+6MESES',  None),
        (['PELUCIA'],            '+6MESES',  None),
        (['BEBÊ'],               '+6MESES',  None),
        (['BEBE'],               '+6MESES',  None),
        (['SINUCA'],             '+6ANOS',   '-3ANOS'),
        (['BEYBLADE'],           '+6ANOS',   '-3ANOS'),
        (['PISTOLA'],            '+6ANOS',   '-3ANOS'),
        (['ESMALTE'],            '+6ANOS',   '-3ANOS'),
        (['DARDO'],              '+6ANOS',   '-6ANOS'),
        (['CONTROLE', 'REMOTO'], '+6ANOS',   '-3ANOS'),
        (['BONECA'],             '+3ANOS',   '-3ANOS'),
        (['CARRINHO'],           '+3ANOS',   '-3ANOS'),
        (['MAQUIAGEM'],          '+3ANOS',   '-3ANOS'),
        (['BRINQUEDO'],          '+3ANOS',   '-3ANOS'),
    ]

    def _det_faixa_sai(_tipo_s):
        _t = (_tipo_s or '').upper()
        for _ps, _ind, _res in _FAIXA_RULES_SAI:
            if all(p in _t for p in _ps):
                return _ind, (_res or 'SEM RESTRIÇÃO')
        return '+3ANOS', '-3ANOS'

    _sai_foto_col, _sai_info_col = st.columns([1, 2])

    _foto_sai_bytes = None
    with _sai_foto_col:
        _foto_sai = st.file_uploader(
            "Foto do produto (opcional)",
            type=["jpg", "jpeg", "png", "webp", "bmp"],
            key="gd_sai_foto_up"
        )
        if _foto_sai:
            _foto_sai_bytes = _foto_sai.read()
            st.image(_foto_sai_bytes, width=200)

    _sai_similares = []
    _sai_palavras_ocr = []

    if _foto_sai_bytes:
        _sai_ocr_ck = f"gd_sai_ocr_{hash(bytes(_foto_sai_bytes))}"
        if _sai_ocr_ck not in st.session_state:
            with st.spinner("Lendo texto da foto (OCR)…"):
                try:
                    import pytesseract as _pyts_sai
                    from PIL import Image as _PilSai
                    import io as _ioSai, re as _reSaiOcr
                    _img_sai = _PilSai.open(_ioSai.BytesIO(_foto_sai_bytes))
                    _ocr_raw_sai = _pyts_sai.image_to_string(_img_sai, lang='por+eng').upper()
                    _STOP_SAI = {'PRODUZIDO', 'MEDIDAS', 'MECANISMO', 'INDICATIVO',
                                 'RESTRITIVO', 'INJECAO', 'FROM', 'MADE', 'WITH', 'PARA'}
                    _pals_sai = [w for w in _reSaiOcr.findall(r'[A-ZÀ-Ú]{4,}', _ocr_raw_sai)
                                 if w not in _STOP_SAI]
                    st.session_state[_sai_ocr_ck] = list(dict.fromkeys(_pals_sai))[:8]
                except Exception:
                    st.session_state[_sai_ocr_ck] = []
        _sai_palavras_ocr = st.session_state.get(_sai_ocr_ck, [])
        if _sai_palavras_ocr:
            try:
                _cond_sai = ' OR '.join(f"UPPER(nome) LIKE '%{p}%'" for p in _sai_palavras_ocr[:5])
                _sai_similares = pd.read_sql_query(
                    f"SELECT DISTINCT UPPER(TRIM(nome)) AS nome FROM itens "
                    f"WHERE nome IS NOT NULL AND ({_cond_sai}) LIMIT 10",
                    conn
                )['nome'].tolist()
            except Exception:
                _sai_similares = []

    _sai_template = None
    with _sai_info_col:
        if _sai_palavras_ocr:
            st.caption(f"🔤 OCR extraiu: **{', '.join(_sai_palavras_ocr[:6])}**")
        if _sai_similares:
            st.success(f"✅ {len(_sai_similares)} produto(s) similar(es) encontrado(s):")
            _sai_opts = ["— Formulário em branco —"] + _sai_similares[:8]
            _sai_escolha = st.selectbox("Usar como base:", _sai_opts, key="gd_sai_template_sel")
            _sai_template = _sai_escolha if _sai_escolha != "— Formulário em branco —" else None
            if _sai_template:
                st.code(_sai_template, language=None)
        elif _foto_sai_bytes:
            st.info("ℹ️ Nenhum produto similar encontrado. Preencha os campos abaixo.")

    # Pre-preenche campos a partir do template selecionado
    _sai_tipo_def = ''
    _sai_mat_def = 'PLÁSTICO PVC'
    _sai_mec_def = 'SIMPLES'
    _sai_dims_def = ''
    _sai_qtd_def = ''
    _sai_var_def = '— sem variação —'
    _sai_proc_def = 'INJEÇÃO'

    if _sai_template:
        import re as _reSaiTp
        _mt_sai = _reSaiTp.match(r'^(.*?)\s*,?\s*DE\s+', _sai_template)
        if _mt_sai:
            _tp_raw = _mt_sai.group(1)
            _sai_tipo_def = (_tp_raw[len('BRINQUEDO '):] if _tp_raw.startswith('BRINQUEDO ')
                             else _tp_raw).strip()
        _md_sai = _reSaiTp.search(r'MEDIDAS?\s+([\d.,*X×\s]+?)\s*CM', _sai_template)
        if _md_sai:
            _sai_dims_def = _md_sai.group(1).strip()
        if 'CONTROLE REMOTO' in _sai_template and 'PILHA' in _sai_template:
            _sai_mec_def = 'PILHA + CONTROLE REMOTO'
        elif 'PILHA' in _sai_template:
            _sai_mec_def = 'PILHA'
        elif 'FRICÇÃO' in _sai_template:
            _sai_mec_def = 'FRICÇÃO'
        elif 'CORDA' in _sai_template:
            _sai_mec_def = 'CORDA'
        _mq_sai = _reSaiTp.search(r'C/\s*(\d+)\s*PÇS', _sai_template)
        if _mq_sai:
            _sai_qtd_def = _mq_sai.group(1)
        if 'SORTIDO' in _sai_template:
            _sai_var_def = 'SORTIDO'
        elif 'VARIADOS' in _sai_template:
            _sai_var_def = 'VARIADOS'
        if 'PELÚCIA' in _sai_template or 'PELUCIA' in _sai_template:
            _sai_mat_def = 'PELÚCIA C/ ENCHIMENTO DE TECIDO POLIÉSTER'
        elif 'NYLON' in _sai_template:
            _sai_mat_def = 'PLÁSTICO PVC,NYLON,BORRACHA,VINIL,ELASTICO,ADESIVO'
        elif 'METAL' in _sai_template and 'PLÁSTICO' not in _sai_template:
            _sai_mat_def = 'METAL'
        elif 'TECIDO POLIÉSTER' in _sai_template:
            _sai_mat_def = 'PLÁSTICO PVC E TECIDO POLIÉSTER'
        _mp_sai = _reSaiTp.search(r'PRODUZIDO\s+POR\s+([^,]+)', _sai_template)
        if _mp_sai:
            _sai_proc_def = _mp_sai.group(1).strip()

    # Carrega clientes distintos do banco
    try:
        _sai_clientes_db = pd.read_sql_query(
            "SELECT DISTINCT TRIM(cliente_base) AS cb FROM sistema5_itens "
            "WHERE cliente_base IS NOT NULL AND TRIM(cliente_base) != '' ORDER BY cb",
            conn
        )['cb'].tolist()
    except Exception:
        _sai_clientes_db = []
    _CLIENTE_SAI_OPTS = ['— todos —'] + _sai_clientes_db

    _MAT_SAI_OPTS = [
        'PLÁSTICO PVC',
        'PLÁSTICO PVC E TECIDO POLIÉSTER',
        'PLÁSTICO PVC,ADESIVO,BORRACHA',
        'PLÁSTICO PVC,NYLON,BORRACHA,VINIL,ELASTICO,ADESIVO',
        'METAL',
        'METAL,PLASTICO PVC,ACRILICO E TINTA DE RASPAGEM',
        'PELÚCIA C/ ENCHIMENTO DE TECIDO POLIÉSTER',
        'TECIDO DE POLIÉSTER',
        'PLÁSTICO PP',
        'Outro (digitar)',
    ]
    _MEC_SAI_OPTS = ['SIMPLES', 'PILHA', 'PILHA + CONTROLE REMOTO', 'FRICÇÃO', 'CORDA']
    _PROC_SAI_OPTS = [
        'INJEÇÃO',
        'CORTE, COSTURA E ENCHIMENTO',
        'CORTE E COSTURA',
        'INJEÇÃO, CORTE E COSTURA',
        'INJEÇÃO E TANQUE DE MISTURA',
    ]
    _VAR_SAI_OPTS = ['— sem variação —', 'SORTIDO', 'VARIADOS', 'Digitar…']

    _sai_f1, _sai_f2 = st.columns(2)

    with _sai_f1:
        _sai_cliente = st.selectbox("Cliente / Sistema *", _CLIENTE_SAI_OPTS,
                                     key="gd_sai_cliente")
        _sai_tipo = st.text_input("Tipo de produto *",
            value=_sai_tipo_def, placeholder="Ex: CARRINHO, BONECA, ANIMAL MUSICAL",
            key="gd_sai_tipo")
        _sai_mat_i = (_MAT_SAI_OPTS.index(_sai_mat_def) if _sai_mat_def in _MAT_SAI_OPTS else 0)
        _sai_mat_s = st.selectbox("Material *", _MAT_SAI_OPTS, index=_sai_mat_i, key="gd_sai_mat")
        _sai_mat = (st.text_input("Material (digitar):", key="gd_sai_mat_outro")
                    if _sai_mat_s == 'Outro (digitar)' else _sai_mat_s)
        _sai_mec_i = (_MEC_SAI_OPTS.index(_sai_mec_def) if _sai_mec_def in _MEC_SAI_OPTS else 0)
        _sai_mec = st.selectbox("Mecanismo *", _MEC_SAI_OPTS, index=_sai_mec_i, key="gd_sai_mec")
        _sai_proc_i = next((i for i, v in enumerate(_PROC_SAI_OPTS)
                            if _sai_proc_def.upper().startswith(v.split(',')[0].upper())), 0)
        _sai_proc = st.selectbox("Processo de fabricação *", _PROC_SAI_OPTS,
                                  index=_sai_proc_i, key="gd_sai_proc")

    with _sai_f2:
        _sai_dims = st.text_input("Medidas *",
            value=_sai_dims_def, placeholder="Ex: 30*20*10 ou 30X20X10",
            key="gd_sai_dims")
        _sai_qtd = st.text_input("Qtd de peças (vazio = peça única)",
            value=_sai_qtd_def, placeholder="Ex: 4", key="gd_sai_qtd")
        _sai_var_i = (_VAR_SAI_OPTS.index(_sai_var_def) if _sai_var_def in _VAR_SAI_OPTS else 0)
        _sai_var_s = st.selectbox("Cor / variação", _VAR_SAI_OPTS,
                                   index=_sai_var_i, key="gd_sai_var")
        _sai_var = (st.text_input("Cor/variação:", key="gd_sai_var_outro")
                    if _sai_var_s == 'Digitar…' else
                    ('' if _sai_var_s == '— sem variação —' else _sai_var_s))

        _FAIXA_SAI_OPTS = ['+3ANOS', '+6MESES', '+12MESES', '+18MESES', '+5ANOS', '+6ANOS', '+8ANOS']
        _sai_ind_auto, _sai_rest_auto = _det_faixa_sai(f"{_sai_tipo or ''} {_sai_mat_s or ''}")
        _sai_ind_i = next((i for i, v in enumerate(_FAIXA_SAI_OPTS) if v == _sai_ind_auto), 0)
        _sai_ind = st.selectbox("INDICATIVO (faixa etária)", _FAIXA_SAI_OPTS,
                                 index=_sai_ind_i, key="gd_sai_ind")
        _REST_SAI_OPTS = ['-3ANOS', 'SEM RESTRIÇÃO', '-6ANOS']
        _sai_rest_i = next((i for i, v in enumerate(_REST_SAI_OPTS) if v == _sai_rest_auto), 0)
        _sai_rest = st.selectbox("RESTRITIVO", _REST_SAI_OPTS,
                                  index=_sai_rest_i, key="gd_sai_rest")

    if st.button("⚙️ Montar Descrição", key="btn_gd_sai_montar", type="primary"):
        if not (_sai_tipo or '').strip() or not (_sai_dims or '').strip():
            st.error("⚠️ Preencha pelo menos o Tipo de produto e as Medidas.")
        else:
            _MEC_T_SAI = {
                'SIMPLES': '',
                'PILHA': ', À PILHA',
                'PILHA + CONTROLE REMOTO': ', C/ MOTOR À PILHA C/ CONTROLE REMOTO S/ FIO',
                'FRICÇÃO': ', C/ MOTOR À FRICÇÃO',
                'CORDA': ', À CORDA',
            }
            _MEC_L_SAI = {
                'SIMPLES': 'SIMPLES', 'PILHA': 'PILHA',
                'PILHA + CONTROLE REMOTO': 'PILHA', 'FRICÇÃO': 'FRICÇÃO', 'CORDA': 'CORDA',
            }
            import re as _reSaiB
            _dims_b = _reSaiB.sub(r'\s*(CM|MM)\s*$', '', (_sai_dims or '').upper().strip()).strip()
            _dims_b = _dims_b.replace('*', 'X').replace(' X ', 'X').replace('X ', 'X').replace(' X', 'X')
            _db_sai = (f"BRINQUEDO {(_sai_tipo or '').upper().strip()} "
                       f"DE {(_sai_mat or '').upper().strip()}")
            _db_sai += _MEC_T_SAI.get(_sai_mec, '')
            try:
                _qn_sai = int((_sai_qtd or '').strip())
                if _qn_sai > 1:
                    _db_sai += f', C/ {_qn_sai} PÇS'
            except (ValueError, AttributeError):
                pass
            if (_sai_var or '').strip():
                _db_sai += f', {(_sai_var or "").upper().strip()}'
            _db_sai += f', PRODUZIDO POR {(_sai_proc or "INJEÇÃO").upper()}'
            _db_sai += f', MEDIDAS {_dims_b} CM'
            _db_sai += f', MECANISMO {_MEC_L_SAI.get(_sai_mec, "SIMPLES")}'
            _db_sai += f', INDICATIVO {_sai_ind}'
            _db_sai += (', SEM RESTRIÇÃO' if _sai_rest == 'SEM RESTRIÇÃO'
                        else f', RESTRITIVO {_sai_rest}')
            _db_sai_padrao = _db_sai  # versão pelo template padrão (fallback)
            # Buscar família/fábrica e exemplos reais no sistema5_itens
            st.session_state['gd_sai_exemplos_fam'] = []
            try:
                _pals_fam = [p for p in (_sai_tipo or '').upper().split() if len(p) > 3]
                if _pals_fam:
                    import unicodedata as _udnfam
                    def _nkw(s):
                        return ''.join(c for c in _udnfam.normalize('NFD', s.upper())
                                       if _udnfam.category(c) != 'Mn')
                    _cond_fam = ' AND '.join(
                        f"UPPER(nome) LIKE '%{_nkw(p)}%'" for p in _pals_fam[:2])
                    # Material keywords para busca mais precisa
                    _mat_kws_fam = [_nkw(p) for p in _reSaiB.split(
                        r'[\s,/]+', (_sai_mat or '')) if len(p.strip()) > 3][:2]
                    _cond_mat_fam = (' AND (' + ' OR '.join(
                        f"UPPER(nome) LIKE '%{k}%'" for k in _mat_kws_fam) + ')'
                        if _mat_kws_fam else '')
                    _cond_cli_fam = (
                        f"AND UPPER(TRIM(cliente_base)) = "
                        f"'{(_sai_cliente or '').upper().strip()}'"
                        if _sai_cliente and _sai_cliente != '— todos —' else '')
                    _df_fam = pd.read_sql_query(
                        f"SELECT fabrica, familia, cliente_base, categoria, "
                        f"COUNT(*) AS cnt FROM sistema5_itens "
                        f"WHERE nome IS NOT NULL AND ({_cond_fam}){_cond_mat_fam} "
                        f"AND fabrica IS NOT NULL {_cond_cli_fam} "
                        f"GROUP BY fabrica, familia, cliente_base, categoria "
                        f"ORDER BY cnt DESC LIMIT 5",
                        conn
                    )
                    # Fallback: sem filtro de material
                    if _df_fam.empty and _cond_mat_fam:
                        _df_fam = pd.read_sql_query(
                            f"SELECT fabrica, familia, cliente_base, categoria, "
                            f"COUNT(*) AS cnt FROM sistema5_itens "
                            f"WHERE nome IS NOT NULL AND ({_cond_fam}) "
                            f"AND fabrica IS NOT NULL {_cond_cli_fam} "
                            f"GROUP BY fabrica, familia, cliente_base, categoria "
                            f"ORDER BY cnt DESC LIMIT 5",
                            conn
                        )
                    st.session_state['gd_sai_fam_sugs'] = (
                        _df_fam.to_dict('records') if not _df_fam.empty else [])
                    # Buscar exemplos reais da família encontrada e adaptar descrição
                    if not _df_fam.empty:
                        _bfrow = _df_fam.iloc[0]
                        _fam_id = _bfrow.get('familia')
                        _cli_id = str(_bfrow.get('cliente_base') or '').upper().strip()
                        _cex_cli = (f"AND UPPER(TRIM(cliente_base)) = '{_cli_id}'"
                                    if _cli_id else '')
                        # Palavras-chave do material para filtro
                        import re as _reMat
                        _mat_kws_ex = [p for p in _reMat.split(
                            r'[\s,/]+', (_sai_mat or '').upper())
                            if len(p.strip()) > 3]
                        # Montar filtro SQL de material para buscar exemplos mais precisos
                        _cex_mat = (' AND (' + ' OR '.join(
                            f"UPPER(nome) LIKE '%{k}%'" for k in _mat_kws_ex[:2]) + ')'
                            if _mat_kws_ex else '')
                        _df_exs = pd.read_sql_query(
                            f"SELECT nome, COUNT(*) AS cnt FROM sistema5_itens "
                            f"WHERE familia = '{_fam_id}' AND nome IS NOT NULL "
                            f"AND TRIM(nome) != '' {_cex_cli}{_cex_mat} "
                            f"GROUP BY nome ORDER BY cnt DESC LIMIT 20",
                            conn
                        )
                        # Fallback sem filtro de material se não achou exemplos
                        if _df_exs.empty and _cex_mat:
                            _df_exs = pd.read_sql_query(
                                f"SELECT nome, COUNT(*) AS cnt FROM sistema5_itens "
                                f"WHERE familia = '{_fam_id}' AND nome IS NOT NULL "
                                f"AND TRIM(nome) != '' {_cex_cli} "
                                f"GROUP BY nome ORDER BY cnt DESC LIMIT 20",
                                conn
                            )
                        _kws_ex = [p for p in (_sai_tipo or '').upper().split()
                                   if len(p) > 3]
                        _tipo_up = (_sai_tipo or '').upper()
                        # Palavras estruturais: evitar se o tipo não as contém
                        _struct_words = ['CONJUNTO', 'KIT', 'JOGO', 'VARIADOS',
                                         'SORTIDOS', 'SORTIDO']
                        _extra_in_tipo = [w for w in _struct_words if w in _tipo_up]
                        _exs_all = _df_exs['nome'].tolist()
                        # 1) match por palavra-chave do tipo
                        _exs_fil = [r for r in _exs_all
                                    if any(k in (r or '').upper() for k in _kws_ex)]
                        if not _exs_fil:
                            _exs_fil = _exs_all
                        # 2) refinar por material (evitar ex: PELÚCIA quando tipo é PLÁSTICO)
                        if _mat_kws_ex:
                            _exs_fil_mat = [r for r in _exs_fil
                                            if any(k in (r or '').upper()
                                                   for k in _mat_kws_ex)]
                            if _exs_fil_mat:
                                _exs_fil = _exs_fil_mat
                        # 3) se tipo não tem CONJUNTO/KIT etc., prefira exemplos sem esses termos
                        if not _extra_in_tipo:
                            _exs_sem_conj = [r for r in _exs_fil
                                             if not any(w in (r or '').upper()
                                                        for w in _struct_words)]
                            if _exs_sem_conj:
                                _exs_fil = _exs_sem_conj
                        _exs_show = _exs_fil
                        st.session_state['gd_sai_exemplos_fam'] = _exs_show[:6]
                        if _exs_show:
                            import re as _reAdapt
                            _base_ex = _exs_show[0]
                            # Se tipo não tem CONJUNTO/KIT, remover prefixo estrutural do exemplo
                            if not _extra_in_tipo:
                                _base_ex = _reAdapt.sub(
                                    r'^(BRINQUEDO\s+)?(CONJUNTO|KIT|JOGO|VARIADOS|SORTIDOS|SORTIDO)\s+',
                                    lambda m: (m.group(1) or ''),
                                    _base_ex, flags=_reAdapt.IGNORECASE)
                            # Substituir MEDIDAS
                            _base_ex = _reAdapt.sub(
                                r'MEDIDAS [^,]+', f'MEDIDAS {_dims_b} CM',
                                _base_ex, flags=_reAdapt.IGNORECASE)
                            # Substituir C/ N PÇS
                            try:
                                _qn_ex = int((_sai_qtd or '').strip())
                                if _qn_ex > 1:
                                    if _reAdapt.search(r'C/ \d+ PÇS', _base_ex,
                                                       flags=_reAdapt.IGNORECASE):
                                        _base_ex = _reAdapt.sub(
                                            r'C/ \d+ PÇS', f'C/ {_qn_ex} PÇS',
                                            _base_ex, flags=_reAdapt.IGNORECASE)
                                else:
                                    _base_ex = _reAdapt.sub(
                                        r',\s*C/ \d+ PÇS', '', _base_ex,
                                        flags=_reAdapt.IGNORECASE)
                            except (ValueError, AttributeError):
                                pass
                            # Substituir INDICATIVO
                            _base_ex = _reAdapt.sub(
                                r'INDICATIVO [^,\n]+', f'INDICATIVO {_sai_ind}',
                                _base_ex, flags=_reAdapt.IGNORECASE)
                            # Substituir RESTRITIVO / SEM RESTRIÇÃO
                            if _sai_rest == 'SEM RESTRIÇÃO':
                                _base_ex = _reAdapt.sub(
                                    r',?\s*RESTRITIVO [^,\n]+', '',
                                    _base_ex, flags=_reAdapt.IGNORECASE)
                                if 'SEM RESTRIÇÃO' not in _base_ex.upper():
                                    _base_ex = _base_ex.rstrip(', \n') + ', SEM RESTRIÇÃO'
                            else:
                                _base_ex = _reAdapt.sub(
                                    r'SEM RESTRIÇÃO', f'RESTRITIVO {_sai_rest}',
                                    _base_ex, flags=_reAdapt.IGNORECASE)
                                _base_ex = _reAdapt.sub(
                                    r'RESTRITIVO [^,\n]+', f'RESTRITIVO {_sai_rest}',
                                    _base_ex, flags=_reAdapt.IGNORECASE)
                            _db_sai = _base_ex.strip()
                else:
                    st.session_state['gd_sai_fam_sugs'] = []
            except Exception:
                st.session_state['gd_sai_fam_sugs'] = []
            st.session_state['gd_sai_resultado'] = _db_sai
            st.session_state['gd_sai_desc_padrao'] = _db_sai_padrao

    if 'gd_sai_resultado' in st.session_state:
        _res_sai = st.session_state['gd_sai_resultado']
        _sugs_fam_sai = st.session_state.get('gd_sai_fam_sugs', [])

        _resc1, _resc2 = st.columns([2, 1])
        with _resc1:
            _ed_sai = st.text_area(
                f"Descrição gerada ({len(_res_sai)}/200 caracteres)",
                value=_res_sai, height=100, max_chars=200, key="gd_sai_desc_edit"
            )
            _lsai = len(_ed_sai or '')
            if _lsai > 200:
                st.error(f"❌ {_lsai} caracteres — excede 200!")
            elif _lsai > 180:
                st.warning(f"⚠️ {_lsai}/200 — próximo do limite.")
            else:
                st.success(f"✅ {_lsai}/200 caracteres")
            st.caption("💡 Use Ctrl+A para selecionar e copiar a descrição.")

        with _resc2:
            st.markdown("**Enquadramento sugerido:**")
            if _sugs_fam_sai:
                _best_sai = _sugs_fam_sai[0]
                st.metric("👤 Cliente", _best_sai.get('cliente_base') or '—')
                st.metric("📂 Categoria", _best_sai.get('categoria') or '—')
                st.metric("🏭 Fábrica", _best_sai.get('fabrica') or '—')
                st.metric("🏷️ Família", _best_sai.get('familia') or '—')
                if len(_sugs_fam_sai) > 1:
                    with st.expander(f"🔄 {len(_sugs_fam_sai) - 1} outra(s) opção(ões)", expanded=False):
                        for _sf in _sugs_fam_sai[1:]:
                            st.caption(
                                f"👤 {_sf.get('cliente_base', '—')} | "
                                f"📂 {_sf.get('categoria', '—')} | "
                                f"🏭 {_sf.get('fabrica', '—')} | "
                                f"🏷️ {_sf.get('familia', '—')} "
                                f"({_sf.get('cnt', 0)} itens)")
            else:
                st.info("Nenhuma família encontrada no banco para esse tipo.")

        # Exemplos reais da família e descrição pelo template padrão
        _exs_fam_sai = st.session_state.get('gd_sai_exemplos_fam', [])
        _padrao_sai = st.session_state.get('gd_sai_desc_padrao', '')
        if _exs_fam_sai:
            with st.expander(
                    f"📋 {len(_exs_fam_sai)} exemplos reais da família encontrada "
                    f"(usados como base)", expanded=False):
                for _ei, _ex in enumerate(_exs_fam_sai):
                    st.caption(f"{_ei + 1}. {_ex}")
        if _padrao_sai and _padrao_sai != st.session_state.get('gd_sai_resultado', ''):
            with st.expander("⚙️ Descrição pelo template padrão (sem exemplo do banco)",
                             expanded=False):
                st.code(_padrao_sai, language=None)

    st.divider()

    # ---- Lote Sem IA ----
    st.subheader("📋 Lote Sem IA — Gerar Descrições em Massa")
    st.caption(
        "Envie uma planilha com as colunas de descrição dos produtos. "
        "O sistema busca a família no banco e usa exemplos reais como base, "
        "substituindo apenas medidas, qtd e faixa etária."
    )
    _arq_lote_sai = st.file_uploader(
        "Arquivo (.xlsx, .xls, .csv)", type=["xlsx", "xls", "csv"],
        key="upload_lote_sai_v2"
    )
    if _arq_lote_sai:
        try:
            import io as _io_ls
            _arq_lote_sai.seek(0)
            _bts_ls = _arq_lote_sai.read(); _arq_lote_sai.seek(0)
            # Auto-detectar linha do cabeçalho (procura linha com TIPO, MATERIAL, etc.)
            _hdr_row_ls = 0
            if not _arq_lote_sai.name.lower().endswith('.csv'):
                _df_preview = pd.read_excel(_io_ls.BytesIO(_bts_ls), header=None, nrows=15)
                _hdr_kws = {'TIPO', 'MATERIAL', 'MEDIDA', 'QTD', 'REF', 'MODELO', 'MARCA'}
                for _ri in range(min(15, len(_df_preview))):
                    _row_vals = [str(v).strip().upper() for v in _df_preview.iloc[_ri]
                                 if str(v).strip() not in ('', 'nan', 'None')]
                    if any(any(k in rv for k in _hdr_kws) for rv in _row_vals):
                        _hdr_row_ls = _ri
                        break
            _hdr_row_ls = st.number_input(
                "Linha do cabeçalho (0 = primeira linha)",
                min_value=0, max_value=20, value=_hdr_row_ls, step=1,
                key="ls_hdr_row",
                help="Se as colunas aparecerem como 'Unnamed', aumente este número."
            )
            _arq_lote_sai.seek(0); _bts_ls = _arq_lote_sai.read(); _arq_lote_sai.seek(0)
            if _arq_lote_sai.name.lower().endswith('.csv'):
                _df_ls = pd.read_csv(_io_ls.BytesIO(_bts_ls), header=int(_hdr_row_ls))
            else:
                _df_ls = pd.read_excel(_io_ls.BytesIO(_bts_ls), header=int(_hdr_row_ls))
            _df_ls.columns = [str(c).strip() for c in _df_ls.columns]
            _cols_ls = list(_df_ls.columns)
            # remover colunas completamente vazias do seletor
            _cols_ls_valid = [c for c in _cols_ls
                              if _df_ls[c].dropna().astype(str).str.strip().str.len().sum() > 0]
            st.caption(f"Colunas com dados: {', '.join(_cols_ls_valid)}")

            def _col_preview(col):
                vals = [str(v).strip() for v in _df_ls[col].dropna()
                        if str(v).strip() not in ('', 'nan', 'None')][:3]
                return f"ex: {', '.join(vals)}" if vals else "vazio"

            _lc1, _lc2, _lc3, _lc4 = st.columns(4)
            _col_tipo_ls = _lc1.selectbox(
                "Coluna: Tipo/Resumo *", _cols_ls_valid,
                index=next((i for i, c in enumerate(_cols_ls_valid)
                            if any(k in c.upper() for k in
                                   ['TIPO','RESUMO','PRODUTO','NOME','DESCRI'])), 0),
                key="ls_col_tipo")
            _lc1.caption(_col_preview(_col_tipo_ls))
            _col_dims_ls = _lc2.selectbox(
                "Coluna: Medidas *", _cols_ls_valid,
                index=next((i for i, c in enumerate(_cols_ls_valid)
                            if any(k in c.upper() for k in
                                   ['MEDIDA','DIM','TAMANHO','SIZE','MEAS'])), 0),
                key="ls_col_dims")
            _lc2.caption(_col_preview(_col_dims_ls))
            _col_qtd_ls = _lc3.selectbox(
                "Coluna: Qtd de Peças", ['(nenhuma)'] + _cols_ls_valid,
                index=next((i+1 for i, c in enumerate(_cols_ls_valid)
                            if any(k in c.upper() for k in
                                   ['QTD','QT/','QTY','PEÇA','PECA','PARTES','PCS'])), 0),
                key="ls_col_qtd")
            if _col_qtd_ls != '(nenhuma)':
                _lc3.caption(_col_preview(_col_qtd_ls))
            _col_mat_ls = _lc4.selectbox(
                "Coluna: Material", ['(nenhuma)'] + _cols_ls_valid,
                index=next((i+1 for i, c in enumerate(_cols_ls_valid)
                            if 'MATERIAL' in c.upper()), 0),
                key="ls_col_mat")
            if _col_mat_ls != '(nenhuma)':
                _lc4.caption(_col_preview(_col_mat_ls))
            _lc5, _lc6 = st.columns(2)
            _cli_ls = _lc5.selectbox(
                "Cliente / Sistema", _CLIENTE_SAI_OPTS, key="ls_cliente")
            _mat_default_ls = _lc6.selectbox(
                "Material padrão (se coluna vazia)",
                ['PLÁSTICO PVC', 'PLÁSTICO ABS', 'METAL', 'MADEIRA',
                 'TECIDO', 'PELÚCIA', 'BORRACHA', 'PAPEL/PAPELÃO', 'ESPUMA/EVA', 'OUTRO'],
                key="ls_mat_default")
            if st.button("⚙️ Gerar Descrições em Lote", key="btn_lote_sai",
                         type="primary"):
                _FAIXA_RULES_LS = [
                    (['PELÚCIA'], '+6MESES', None), (['PELUCIA'], '+6MESES', None),
                    (['BEBÊ'], '+6MESES', None), (['BEBE'], '+6MESES', None),
                    (['SINUCA'], '+6ANOS', '-3ANOS'), (['BEYBLADE'], '+6ANOS', '-3ANOS'),
                    (['PISTOLA'], '+6ANOS', '-3ANOS'), (['ESMALTE'], '+6ANOS', '-3ANOS'),
                    (['DARDO'], '+6ANOS', '-6ANOS'),
                    (['CONTROLE', 'REMOTO'], '+6ANOS', '-3ANOS'),
                    (['BONECA'], '+3ANOS', '-3ANOS'), (['CARRINHO'], '+3ANOS', '-3ANOS'),
                    (['MAQUIAGEM'], '+3ANOS', '-3ANOS'),
                    (['BRINQUEDO'], '+3ANOS', '-3ANOS'),
                ]
                def _faixa_ls(_t):
                    _tu = (_t or '').upper()
                    for _ps, _ind, _res in _FAIXA_RULES_LS:
                        if all(p in _tu for p in _ps):
                            return _ind, (_res or 'SEM RESTRIÇÃO')
                    return '+3ANOS', '-3ANOS'
                import re as _reLS
                _cond_cli_ls = (
                    f"AND UPPER(TRIM(cliente_base)) = '{_cli_ls.upper().strip()}'"
                    if _cli_ls and _cli_ls != '— todos —' else '')
                _resultados_ls = []
                _prog_ls = st.progress(0, text="Processando...")
                _n_ls = len(_df_ls)
                for _idx_ls, _row_ls in _df_ls.iterrows():
                    _prog_ls.progress((_idx_ls + 1) / max(_n_ls, 1),
                                      text=f"Linha {_idx_ls + 1}/{_n_ls}...")
                    _tipo_ls = str(_row_ls.get(_col_tipo_ls, '') or '').strip()
                    _dims_ls_raw = str(_row_ls.get(_col_dims_ls, '') or '').strip()
                    _dims_ls = _reLS.sub(r'\s*(CM|MM)\s*$', '', _dims_ls_raw.upper()).strip()
                    _dims_ls = _dims_ls.replace('*', 'X').replace(' X ', 'X').replace('X ', 'X').replace(' X', 'X')
                    _qtd_ls = ''
                    if _col_qtd_ls != '(nenhuma)':
                        _qtd_ls = str(_row_ls.get(_col_qtd_ls, '') or '').strip()
                    _mat_ls = _mat_default_ls
                    if _col_mat_ls != '(nenhuma)':
                        _mat_v = str(_row_ls.get(_col_mat_ls, '') or '').strip()
                        if _mat_v:
                            _mat_ls = _mat_v
                    _ind_ls, _rest_ls = _faixa_ls(_tipo_ls)
                    # Montar descrição padrão
                    _desc_ls = f"BRINQUEDO {_tipo_ls.upper()} DE {_mat_ls.upper()}"
                    try:
                        _qn_ls = int(_qtd_ls)
                        if _qn_ls > 1:
                            _desc_ls += f', C/ {_qn_ls} PÇS'
                    except (ValueError, AttributeError):
                        pass
                    _desc_ls += f', PRODUZIDO POR INJEÇÃO, MEDIDAS {_dims_ls} CM'
                    _desc_ls += f', MECANISMO SIMPLES, INDICATIVO {_ind_ls}'
                    _desc_ls += (', SEM RESTRIÇÃO' if _rest_ls == 'SEM RESTRIÇÃO'
                                 else f', RESTRITIVO {_rest_ls}')
                    # Buscar família e exemplo real
                    _fabrica_ls = ''; _familia_ls = ''; _categoria_ls = ''; _cli_res_ls = ''
                    try:
                        _pals_ls = [p for p in _tipo_ls.upper().split() if len(p) > 3]
                        if _pals_ls and _dims_ls:
                            import unicodedata as _udnls
                            def _nkwls(s):
                                return ''.join(c for c in _udnls.normalize('NFD', s.upper())
                                               if _udnls.category(c) != 'Mn')
                            _cond_ls = ' AND '.join(
                                f"UPPER(nome) LIKE '%{_nkwls(p)}%'" for p in _pals_ls[:2])
                            _mat_kws_ls = [_nkwls(p) for p in _reLS.split(
                                r'[\s,/]+', _mat_ls) if len(p.strip()) > 3][:2]
                            _cond_mat_ls = (' AND (' + ' OR '.join(
                                f"UPPER(nome) LIKE '%{k}%'" for k in _mat_kws_ls) + ')'
                                if _mat_kws_ls else '')
                            _df_fls = pd.read_sql_query(
                                f"SELECT fabrica, familia, cliente_base, categoria, "
                                f"COUNT(*) AS cnt FROM sistema5_itens "
                                f"WHERE nome IS NOT NULL AND ({_cond_ls}){_cond_mat_ls} "
                                f"AND fabrica IS NOT NULL {_cond_cli_ls} "
                                f"GROUP BY fabrica, familia, cliente_base, categoria "
                                f"ORDER BY cnt DESC LIMIT 3",
                                conn
                            )
                            # Fallback: sem filtro de material
                            if _df_fls.empty and _cond_mat_ls:
                                _df_fls = pd.read_sql_query(
                                    f"SELECT fabrica, familia, cliente_base, categoria, "
                                    f"COUNT(*) AS cnt FROM sistema5_itens "
                                    f"WHERE nome IS NOT NULL AND ({_cond_ls}) "
                                    f"AND fabrica IS NOT NULL {_cond_cli_ls} "
                                    f"GROUP BY fabrica, familia, cliente_base, categoria "
                                    f"ORDER BY cnt DESC LIMIT 3",
                                    conn
                                )
                            if not _df_fls.empty:
                                _bls = _df_fls.iloc[0]
                                _fabrica_ls = str(_bls.get('fabrica') or '')
                                _familia_ls = str(_bls.get('familia') or '')
                                _categoria_ls = str(_bls.get('categoria') or '')
                                _cli_res_ls = str(_bls.get('cliente_base') or '')
                                # Buscar exemplo real da família
                                _fam_id_ls = _bls.get('familia')
                                _cli_id_ls = str(_bls.get('cliente_base') or '').upper().strip()
                                _cex_ls = (f"AND UPPER(TRIM(cliente_base)) = '{_cli_id_ls}'"
                                           if _cli_id_ls else '')
                                # Filtro SQL de material para exemplos mais precisos
                                _cex_mat_ls = (' AND (' + ' OR '.join(
                                    f"UPPER(nome) LIKE '%{k}%'" for k in _mat_kws_ls) + ')'
                                    if _mat_kws_ls else '')
                                _df_exls = pd.read_sql_query(
                                    f"SELECT nome, COUNT(*) AS cnt FROM sistema5_itens "
                                    f"WHERE familia = '{_fam_id_ls}' AND nome IS NOT NULL "
                                    f"AND TRIM(nome) != '' {_cex_ls}{_cex_mat_ls} "
                                    f"GROUP BY nome ORDER BY cnt DESC LIMIT 20",
                                    conn
                                )
                                # Fallback sem filtro de material
                                if _df_exls.empty and _cex_mat_ls:
                                    _df_exls = pd.read_sql_query(
                                        f"SELECT nome, COUNT(*) AS cnt FROM sistema5_itens "
                                        f"WHERE familia = '{_fam_id_ls}' AND nome IS NOT NULL "
                                        f"AND TRIM(nome) != '' {_cex_ls} "
                                        f"GROUP BY nome ORDER BY cnt DESC LIMIT 20",
                                        conn
                                    )
                                _struct_ws = ['CONJUNTO', 'KIT', 'JOGO', 'VARIADOS',
                                              'SORTIDOS', 'SORTIDO']
                                _tipo_up_ls = _tipo_ls.upper()
                                _extra_ls = [w for w in _struct_ws if w in _tipo_up_ls]
                                _exs_ls = [r for r in _df_exls['nome'].tolist()
                                           if any(k in (r or '').upper()
                                                  for k in _pals_ls)]
                                if not _exs_ls:
                                    _exs_ls = _df_exls['nome'].tolist()
                                # refinar por material (evitar PELÚCIA quando tipo é PLÁSTICO)
                                if _mat_kws_ls:
                                    _exs_ls_mat = [r for r in _exs_ls
                                                   if any(k in (r or '').upper()
                                                          for k in _mat_kws_ls)]
                                    if _exs_ls_mat:
                                        _exs_ls = _exs_ls_mat
                                # preferir exemplos sem CONJUNTO/KIT se tipo não os tem
                                if not _extra_ls:
                                    _exs_ls_sc = [r for r in _exs_ls
                                                  if not any(w in (r or '').upper()
                                                             for w in _struct_ws)]
                                    if _exs_ls_sc:
                                        _exs_ls = _exs_ls_sc
                                if _exs_ls:
                                    _bex_ls = _exs_ls[0]
                                    # Se tipo não tem CONJUNTO/KIT, remover prefixo estrutural
                                    if not _extra_ls:
                                        _bex_ls = _reLS.sub(
                                            r'^(BRINQUEDO\s+)?(CONJUNTO|KIT|JOGO|VARIADOS|SORTIDOS|SORTIDO)\s+',
                                            lambda m: (m.group(1) or ''),
                                            _bex_ls, flags=_reLS.IGNORECASE)
                                    _bex_ls = _reLS.sub(
                                        r'MEDIDAS [^,]+', f'MEDIDAS {_dims_ls} CM',
                                        _bex_ls, flags=_reLS.IGNORECASE)
                                    try:
                                        _qn2_ls = int(_qtd_ls)
                                        if _qn2_ls > 1:
                                            if _reLS.search(r'C/ \d+ PÇS', _bex_ls,
                                                            flags=_reLS.IGNORECASE):
                                                _bex_ls = _reLS.sub(
                                                    r'C/ \d+ PÇS', f'C/ {_qn2_ls} PÇS',
                                                    _bex_ls, flags=_reLS.IGNORECASE)
                                        else:
                                            _bex_ls = _reLS.sub(
                                                r',\s*C/ \d+ PÇS', '', _bex_ls,
                                                flags=_reLS.IGNORECASE)
                                    except (ValueError, AttributeError):
                                        pass
                                    _bex_ls = _reLS.sub(
                                        r'INDICATIVO [^,\n]+', f'INDICATIVO {_ind_ls}',
                                        _bex_ls, flags=_reLS.IGNORECASE)
                                    if _rest_ls == 'SEM RESTRIÇÃO':
                                        _bex_ls = _reLS.sub(
                                            r',?\s*RESTRITIVO [^,\n]+', '',
                                            _bex_ls, flags=_reLS.IGNORECASE)
                                        if 'SEM RESTRIÇÃO' not in _bex_ls.upper():
                                            _bex_ls = _bex_ls.rstrip(', \n') + ', SEM RESTRIÇÃO'
                                    else:
                                        _bex_ls = _reLS.sub(
                                            r'SEM RESTRIÇÃO', f'RESTRITIVO {_rest_ls}',
                                            _bex_ls, flags=_reLS.IGNORECASE)
                                        _bex_ls = _reLS.sub(
                                            r'RESTRITIVO [^,\n]+',
                                            f'RESTRITIVO {_rest_ls}',
                                            _bex_ls, flags=_reLS.IGNORECASE)
                                    _desc_ls = _bex_ls.strip()
                    except Exception:
                        pass
                    _resultados_ls.append({
                        **{c: _row_ls[c] for c in _cols_ls},
                        'DESCRIÇÃO GERADA': _desc_ls,
                        'FAMÍLIA': _familia_ls,
                        'FÁBRICA': _fabrica_ls,
                        'CATEGORIA': _categoria_ls,
                        'CLIENTE SUGERIDO': _cli_res_ls,
                    })
                _prog_ls.empty()
                _df_out_ls = pd.DataFrame(_resultados_ls)
                st.success(f"✅ {len(_df_out_ls)} descrições geradas.")
                st.dataframe(_df_out_ls[['DESCRIÇÃO GERADA', 'FAMÍLIA', 'FÁBRICA',
                                          'CATEGORIA', 'CLIENTE SUGERIDO']
                                         + _cols_ls].head(20), use_container_width=True)
                _buf_ls = _io_ls.BytesIO()
                with pd.ExcelWriter(_buf_ls, engine='openpyxl') as _wls:
                    _df_out_ls.to_excel(_wls, index=False, sheet_name='Descrições')
                _buf_ls.seek(0)
                st.download_button(
                    "⬇️ Baixar resultado (.xlsx)", data=_buf_ls,
                    file_name="descricoes_lote.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="dl_lote_sai"
                )
        except Exception as _e_ls:
            st.error(f"Erro ao processar planilha: {_e_ls}")

    st.divider()

    # ---- Upload do arquivo (modo planilha) ----
    st.subheader("📊 Modo Planilha — Processar Lote")
    st.caption(
        "Envie o Excel com células **azuis** como cabeçalho (REF, MEDIDAS, FOTO DO PRODUTO, DESCRIÇÃO). "
        "A coluna DESCRIÇÃO (células amarelas) será preenchida e o arquivo retornado completo."
    )

    _arq_gd = st.file_uploader(
        "Arquivo (.xlsx, .xls, .csv)",
        type=["xlsx", "xls", "csv"],
        key="upload_gerar_desc"
    )

    if _arq_gd:
        try:
            _arq_gd.seek(0)
            _bytes_gd_arq = _arq_gd.read()
            _arq_gd.seek(0)

            # ---- Leitura por cores (openpyxl): detecta cabeçalhos azuis ----
            # Azul: FF00B0F0 — células que identificam as colunas
            # Amarelo: FFFFFF00 — células DESCRIÇÃO a preencher
            from openpyxl import load_workbook as _lwb_gd

            # ---- Lê Excel detectando colunas por células AZUIS (FF00B0F0) ----
            _wb_gd = _lwb_gd(BytesIO(_bytes_gd_arq))
            _ws_gd = _wb_gd.active

            def _rgb_cel(_c):
                try: return str(_c.fill.fgColor.rgb).upper()
                except: return ''

            _COL_ALIASES = {
                'REF':    ['REF','REFERENCIA','REFERÊNCIA','MODELO'],
                'MED':    ['MEDIDAS','MED','DIM'],
                'FOTO':   ['FOTO','IMG','IMAG','PHOTO'],
                'DESC':   ['DESCRI','DESC'],
                'MARCA':  ['MARCA','BRAND'],
                'QTD':    ['QTD','PECAS','PEÇAS','PCS'],
                'PESO':   ['PESO','WEIGHT','KG'],
                'NOME':   ['NOME','TIPO','PRODUTO'],
            }
            _col_pos   = {}   # campo → coluna Excel (1-based)
            _hdr_row   = None

            for _ri, _row in enumerate(
                _ws_gd.iter_rows(min_row=1, max_row=min(10, _ws_gd.max_row)), start=1
            ):
                _found_blue = False
                for _cell in _row:
                    _rgb = _rgb_cel(_cell)
                    _is_blue = 'B0F0' in _rgb
                    _val     = str(_cell.value or '').upper().strip()
                    # Sem cor: tenta também detectar por texto (fallback)
                    for _campo, _als in _COL_ALIASES.items():
                        if _campo not in _col_pos:
                            for _al in _als:
                                if _al in _val:
                                    _col_pos[_campo] = _cell.column
                                    if _is_blue: _found_blue = True
                                    break
                if _col_pos and (_found_blue or _hdr_row is None):
                    _hdr_row = _ri
                    if _found_blue:
                        break

            _data_row0 = (_hdr_row or 1) + 1

            # Extrai dados apenas das colunas identificadas
            _dados_gd = []
            for _ri in range(_data_row0, _ws_gd.max_row + 1):
                def _gv(_campo):
                    _c = _col_pos.get(_campo)
                    return str(_ws_gd.cell(_ri, _c).value or '').strip().lstrip("'") if _c else ''
                _ref = _gv('REF')
                # Célula DESC: verifica se é amarela (a preencher) ou já preenchida
                _desc_cell   = _ws_gd.cell(_ri, _col_pos['DESC']) if 'DESC' in _col_pos else None
                _desc_exist  = str(_desc_cell.value or '').strip() if _desc_cell else ''
                _desc_amarelo = 'FFFF00' in _rgb_cel(_desc_cell) if _desc_cell else False
                _precisa     = (not _desc_exist) and (_ref or _desc_amarelo)
                if _ref or _precisa:
                    _dados_gd.append({
                        '_ri': _ri, '_precisa': _precisa,
                        'REF': _ref, 'MED': _gv('MED'), 'NOME': _gv('NOME'),
                        'MARCA': _gv('MARCA'), 'QTD': _gv('QTD'), 'PESO': _gv('PESO'),
                        'DESC_EXIST': _desc_exist,
                    })

            with st.spinner("Extraindo imagens embutidas…"):
                _imgs_gd = _extrair_imagens_xlsx(_bytes_gd_arq)
            _n_imgs = len(_imgs_gd)
            _n_prec = sum(1 for r in _dados_gd if r['_precisa'])

            st.success(
                f"✅ **{len(_dados_gd)}** produto(s) · **{_n_prec}** aguardando descrição"
                + (f" · **{_n_imgs}** foto(s)" if _n_imgs else " · sem fotos embutidas")
            )
            _tag_c = " | ".join(f"`{v}`={k}" for k, v in _col_pos.items())
            if _tag_c: st.caption("Colunas detectadas: " + _tag_c)

            with st.expander("👁️ Dados lidos (primeiros 8)", expanded=False):
                st.dataframe(pd.DataFrame(_dados_gd).drop(
                    columns=['_ri','_precisa'], errors='ignore').head(8),
                    use_container_width=True)

            # ---- Funções de geração ----
            _pat_med_parse = _re_gd.compile(
                r'((?:\d+(?:[.,]\d+)?\s*[Xx×*]\s*)+\d+(?:[.,]\d+)?)\s*(CM|MM|M\b)?',
                _re_gd.IGNORECASE
            )
            def _parse_med(_s):
                _m = _pat_med_parse.search(str(_s or ''))
                if not _m: return '', 'CM'
                return _re_gd.sub(r'\s','',_m.group(1)), (_m.group(2) or 'CM').upper()

            _pat_med_sub = _re_gd.compile(
                r'MEDIDAS?\s*[:\-]?\s*[\d.,*×xX\s]+(?:CM|MM|M\b)?',
                _re_gd.IGNORECASE
            )
            def _subst_med(_base, _dims, _unid):
                _n = 'MEDIDAS ' + _dims.upper() + ' ' + _unid.upper()
                if _pat_med_sub.search(_base):
                    return _pat_med_sub.sub(_n, _base, count=1)
                _i = _base.find(',')
                return (_base[:_i]+', '+_n+_base[_i:]) if _i >= 0 else _base+', '+_n

            def _buscar_ref(_ref):
                if not _ref.strip(): return None, None
                for _sql, _p, _orig in [
                    ("SELECT nome FROM sistema5_itens WHERE nome IS NOT NULL "
                     "AND UPPER(TRIM(modelo))=UPPER(TRIM(?)) GROUP BY UPPER(TRIM(nome)) "
                     "ORDER BY COUNT(*) DESC LIMIT 1",
                     [_ref], 'banco (ref exata)'),
                    ("SELECT nome FROM sistema5_itens WHERE nome IS NOT NULL "
                     "AND UPPER(modelo) LIKE UPPER(?) GROUP BY UPPER(TRIM(nome)) "
                     "ORDER BY COUNT(*) DESC LIMIT 1",
                     [f'%{_ref}%'], 'banco (ref parcial)'),
                ]:
                    _q = pd.read_sql_query(_sql, conn, params=_p)
                    if not _q.empty: return _q.iloc[0]['nome'], _orig
                return None, None

            def _buscar_tipo_db(_tipo):
                """Busca no DB pelo tipo identificado. Valida que o resultado bate com o tipo."""
                if not _tipo: return None, None
                _pals = [p for p in _tipo.upper().split() if len(p) > 3]
                if not _pals: return None, None
                # Palavra principal (1ª palavra significativa) deve estar no resultado
                _palavra_chave = _pals[0]
                for _n in range(min(len(_pals), 3), 0, -1):
                    _conds = ' AND '.join(
                        f"UPPER(nome) LIKE '%{p}%'" for p in _pals[:_n]
                    )
                    try:
                        _q = pd.read_sql_query(
                            f"SELECT nome, COUNT(*) AS cnt FROM sistema5_itens "
                            f"WHERE nome IS NOT NULL AND {_conds} "
                            f"GROUP BY UPPER(TRIM(nome)) ORDER BY cnt DESC LIMIT 3",
                            conn
                        )
                        if not _q.empty:
                            # Filtra: o resultado deve conter a palavra-chave principal
                            for _, _row_db in _q.iterrows():
                                _nome_db = str(_row_db['nome']).upper()
                                if _palavra_chave in _nome_db:
                                    return _row_db['nome'], f'banco+ia ({_tipo})'
                    except Exception:
                        pass
                return None, None

            def _buscar_exemplos_db(_tipo):
                """Exemplos do DB do mesmo tipo + gerais para estudo de padrão."""
                _exs: list = []
                if _tipo:
                    _pals = [p for p in _tipo.upper().split() if len(p) > 3]
                    if _pals:
                        # Pega até 15 exemplos específicos do tipo
                        for _np in range(min(len(_pals), 2), 0, -1):
                            _cond = ' AND '.join(f"UPPER(nome) LIKE '%{p}%'" for p in _pals[:_np])
                            try:
                                _q = pd.read_sql_query(
                                    f"SELECT DISTINCT UPPER(TRIM(nome)) AS n FROM sistema5_itens "
                                    f"WHERE nome IS NOT NULL AND LENGTH(TRIM(nome))>20 "
                                    f"AND ({_cond}) ORDER BY RANDOM() LIMIT 15",
                                    conn
                                )['n'].tolist()
                                _exs.extend(_q)
                                if len(_exs) >= 8: break
                            except Exception:
                                pass
                # Complementa com exemplos gerais (padrão gramatical)
                try:
                    _q2 = pd.read_sql_query(
                        "SELECT DISTINCT UPPER(TRIM(nome)) AS n FROM sistema5_itens "
                        "WHERE nome IS NOT NULL AND LENGTH(TRIM(nome))>30 "
                        "AND UPPER(nome) LIKE '%MEDIDAS%' AND UPPER(nome) LIKE '%ANOS%' "
                        "ORDER BY RANDOM() LIMIT 10", conn
                    )['n'].tolist()
                    _exs = list(dict.fromkeys(_exs + _q2))
                except Exception:
                    pass
                return _exs[:18]

            def _abreviar_desc(_desc, _max=200):
                """Aplica abreviações padrão INMETRO — mesmas regras da função limitar_nome."""
                if len(_desc) <= _max:
                    return _desc
                _d = _desc
                _d = _d.replace("PRODUZIDO", "PROD.")
                _d = _d.replace("INDICATIVO", "IND.")
                _d = _d.replace("RESTRITIVO", "REST.")
                _d = _re_gd.sub(r'\bANOS\b', 'A', _d, flags=_re_gd.IGNORECASE)
                _d = _re_gd.sub(r'\bMESES\b', 'MES.', _d, flags=_re_gd.IGNORECASE)
                _d = _re_gd.sub(r'\bINJE[ÇC][ÃA]O\b|\bINJECAO\b', 'INJ.', _d, flags=_re_gd.IGNORECASE)
                _d = _re_gd.sub(r'\bM[ÁA]XIMA\b', 'MAX.', _d, flags=_re_gd.IGNORECASE)
                _d = _re_gd.sub(r'\bPL[ÁA]STICO\b', 'PLAST.', _d, flags=_re_gd.IGNORECASE)
                _d = _d.replace("CONTROLE", "CONT.")
                _d = _d.replace("REMOTO", "REM.")
                _d = _d.replace("VELOCIDADE", "VEL.")
                _d = _d.replace("MEDIDAS", "MED.")
                return _d[:_max].rstrip(',; ') if len(_d) > _max else _d

            # ---- Regras de faixa etária — Portaria INMETRO 302/2021 ----
            # Norma: ABNT ISO/TR 8124-8 + ABNT NBR NM 300
            # INDICATIVO = faixa mínima recomendada (desenvolvimento cognitivo)
            # RESTRITIVO = proibição por segurança (peças pequenas, risco de asfixia, etc.)
            _FAIXA_RULES = [
                # (palavras-no-tipo,          indicativo,    restritivo)
                # ---- Bebê / primeiros anos ----
                (['CHOCALHO'],               '+18 MESES',  None),
                (['MORDEDOR'],               '+0 MESES',   None),
                (['PELÚCIA','PELUCIA'],      '+0 MESES',   None),
                (['BEBÊ','BEBE'],            '+0 MESES',   None),
                # ---- Apertar / animal squeeze ----
                (['APERTAR'],                '+18 MESES',  '-3 ANOS'),
                (['ANIMAL','APERTAR'],       '+18 MESES',  '-3 ANOS'),
                # ---- Bola ----
                (['BOLA','GIRAT'],           '+3 ANOS',    '-3 ANOS'),
                (['BOLA','INTERATIV'],       '+3 ANOS',    '-3 ANOS'),
                (['BOLA','SALTIT'],          '+18 MESES',  None),
                (['BOLA'],                   '+3 ANOS',    None),
                # ---- Pião ----
                (['PIÃO','GIRATORI'],        '+3 ANOS',    '-3 ANOS'),
                (['PIAO','GIRATORI'],        '+3 ANOS',    '-3 ANOS'),
                (['PIÃO'],                   '+3 ANOS',    '-3 ANOS'),
                (['PIAO'],                   '+3 ANOS',    '-3 ANOS'),
                (['BEYBLADE'],               '+6 ANOS',    '-3 ANOS'),
                # ---- Fidget / cubo ----
                (['FIDGET','SPINNER'],       '+6 ANOS',    '-3 ANOS'),
                (['CUBO','MÁGICO'],          '+6 ANOS',    '-3 ANOS'),
                (['CUBO','MAGICO'],          '+6 ANOS',    '-3 ANOS'),
                # ---- Varinha ----
                (['VARINHA','MÁGICA'],       '+3 ANOS',    '-3 ANOS'),
                (['VARINHA','MAGICA'],       '+3 ANOS',    '-3 ANOS'),
                (['VARINHA'],               '+3 ANOS',    '-3 ANOS'),
                # ---- Pistola / armas de brinquedo ----
                (['PISTOLA','ÁGUA'],         '+3 ANOS',    '-3 ANOS'),
                (['PISTOLA','AGUA'],         '+3 ANOS',    '-3 ANOS'),
                (['PISTOLA','BOLHA'],        '+3 ANOS',    '-3 ANOS'),
                (['PISTOLA'],                '+6 ANOS',    '-3 ANOS'),
                (['ESPADA'],                 '+3 ANOS',    '-3 ANOS'),
                # ---- Boneca / figura ----
                (['BONECA'],                 '+3 ANOS',    '-3 ANOS'),
                (['BONECOS'],                '+3 ANOS',    '-3 ANOS'),
                (['FIGURA','AÇÃO'],          '+3 ANOS',    '-3 ANOS'),
                (['FIGURA','ACAO'],          '+3 ANOS',    '-3 ANOS'),
                # ---- Carrinho / veículo ----
                (['CONTROLE','REMOTO'],      '+6 ANOS',    '-3 ANOS'),
                (['CARRINHO'],               '+3 ANOS',    '-3 ANOS'),
                (['VEÍCULO'],                '+3 ANOS',    '-3 ANOS'),
                (['VEICULO'],                '+3 ANOS',    '-3 ANOS'),
                # ---- Maquiagem / acessório ----
                (['MAQUIAGEM'],              '+3 ANOS',    '-3 ANOS'),
                (['ESMALTE'],                '+6 ANOS',    '-3 ANOS'),
                (['JÓIA','INFANTIL'],        '+3 ANOS',    '-3 ANOS'),
                (['JOIA','INFANTIL'],        '+3 ANOS',    '-3 ANOS'),
                # ---- Eletrônico / pilha ----
                (['ELETRÔNICO','PILHA'],     '+3 ANOS',    '-3 ANOS'),
                (['ELETRONICO','PILHA'],     '+3 ANOS',    '-3 ANOS'),
                # ---- Dardos / projétil ----
                (['DARDO'],                  '+6 ANOS',    '-6 ANOS'),
                (['NERF'],                   '+6 ANOS',    '-3 ANOS'),
                # ---- Jogo químico / ciência ----
                (['QUÍMICO'],                '+8 ANOS',    '-8 ANOS'),
                (['QUIMICO'],                '+8 ANOS',    '-8 ANOS'),
                (['CIÊNCIA'],                '+8 ANOS',    '-3 ANOS'),
                (['CIENCIA'],                '+8 ANOS',    '-3 ANOS'),
                # ---- Conjunto genérico ----
                (['CONJUNTO'],               '+3 ANOS',    '-3 ANOS'),
                (['BRINQUEDO'],              '+3 ANOS',    '-3 ANOS'),
            ]

            def _determinar_faixa(_tipo_produto, _desc_base=''):
                """Retorna (indicativo, restritivo) com base no tipo e na portaria 302/2021."""
                _t = (_tipo_produto or '').upper()
                _d = (_desc_base or '').upper()
                _texto = _t + ' ' + _d
                for _pals, _ind, _res in _FAIXA_RULES:
                    if all(p in _texto for p in _pals):
                        return _ind, _res
                # Fallback genérico: a maioria dos brinquedos tem peças pequenas
                return '+3 ANOS', '-3 ANOS'

            # ---- API Claude: 2 chamadas separadas ----
            def _claude_tipo(_img_bytes, _nome_orig, _api_key):
                """Passo 1: identifica o tipo EXATO do produto (curto, PT-BR, distingue subtipos)."""
                if not _api_key: return None
                try:
                    import anthropic as _ant
                    _client = _ant.Anthropic(api_key=_api_key)
                    _prompt = (
                        "Analise a imagem com atenção e identifique o tipo EXATO do produto.\n"
                        "Responda APENAS com o tipo em PORTUGUÊS BRASILEIRO, MAIÚSCULAS, máximo 5 palavras.\n\n"
                        "═══ DISTINÇÕES CRÍTICAS — NÃO CONFUNDA ═══\n\n"
                        "PIÃO vs BOLA GIRATÓRIA — leia com atenção:\n"
                        "  PIÃO = brinquedo que GIRA SOBRE UMA PONTA no chão/superfície\n"
                        "     O CORPO pode ser QUALQUER formato: cônico clássico, achatado (beyblade),\n"
                        "     em formato de hambúrguer, esférico com ponta, metálico giroscópio, etc.\n"
                        "     → Se vê PONTA NA BASE para girar = PIÃO (independente do formato do corpo)\n"
                        "     ex: pião de madeira, beyblade, pião hambúrguer, pião metálico eletrogalvanizado\n\n"
                        "  BOLA GIRATÓRIA = bola de borracha/silicone que você APERTA COM A MÃO\n"
                        "     e ela gira/vibra ENQUANTO VOCÊ SEGURA — não tem ponta, não gira no chão\n"
                        "     ex: Pressure Rotating Ball (bola de apertar com dinossauro dentro)\n\n"
                        "FIDGET / SPINNER:\n"
                        "  FIDGET SPINNER = disco PLANO com rolamentos, segura no centro e gira as aletas\n"
                        "  CUBO MAGICO = cubo que gira nos eixos (tipo Rubik)\n\n"
                        "VARINHA:\n"
                        "  VARINHA MAGICA = bastão longo, pode ter luz/som na ponta\n"
                        "  NÃO é um conjunto de fantasia com saia/fantasia a menos que apareça tudo na foto\n\n"
                        "OUTROS EXEMPLOS CORRETOS:\n"
                        "  BOLA GIRATÓRIA DINOSSAURO\n"
                        "  BOLA INTERATIVA COM LUZ\n"
                        "  PIÃO GIRATÓRIO (só se for cônico com ponta)\n"
                        "  VARINHA MAGICA LUMINOSA\n"
                        "  BRINQUEDO ANIMAL DE APERTAR\n"
                        "  CARRINHO CONTROLE REMOTO\n"
                        "  PISTOLA DE BOLHA DE SABAO\n"
                        "  PISTOLA DE AGUA\n"
                        "  BONECA\n"
                        "  CUBO MAGICO\n"
                        "  ESPADA BRINQUEDO\n"
                        "  IOIO\n\n"
                        "VOCABULÁRIO OBRIGATÓRIO PT-BR:\n"
                        "  PIÃO (nunca PEONZA/TROMPO/PERINOLA)\n"
                        "  BONECA (nunca DOLL)\n"
                        "  VARINHA (nunca WAND)\n"
                        "  CARRINHO (nunca CAR)\n\n"
                        f"Nome original do fabricante (pode estar em chinês/inglês): {_nome_orig}\n\n"
                        "Responda SOMENTE o tipo, sem mais nada."
                    )
                    _content: list = []
                    if _img_bytes:
                        import base64 as _b64v
                        _b6 = _b64v.b64encode(_img_bytes).decode()
                        _mt = "image/png" if _img_bytes[:4] == b'\x89PNG' else "image/jpeg"
                        _content.append({"type": "image",
                                          "source": {"type": "base64",
                                                     "media_type": _mt, "data": _b6}})
                    _content.append({"type": "text", "text": _prompt})
                    _r = _client.messages.create(
                        model="claude-sonnet-4-6", max_tokens=25,
                        messages=[{"role": "user", "content": _content}]
                    )
                    _tipo_raw = _r.content[0].text.strip().upper()
                    # Corrige palavras em espanhol/inglês que escaparam
                    _tipo_raw = _tipo_raw.replace('PEONZA', 'PIAO').replace('PERINOLA', 'PIAO')
                    _tipo_raw = _tipo_raw.replace('TROMPO', 'PIAO')
                    _tipo_raw = _tipo_raw.replace('ROTATING BALL', 'BOLA GIRATORIA')
                    _tipo_raw = _tipo_raw.replace('PRESSURE BALL', 'BOLA GIRATORIA')
                    _tipo_raw = _tipo_raw.replace('SPINNING TOP', 'PIAO GIRATORIO')
                    return _tipo_raw
                except Exception:
                    return None

            def _claude_adaptar_base(_img_bytes, _base_desc, _tipo, _dims, _unid, _api_key):
                """Adapta descrição do banco ao produto real — remove o que não aparece na foto."""
                if not _api_key: return None
                try:
                    import anthropic as _ant
                    _client = _ant.Anthropic(api_key=_api_key)
                    _dim_str = f"{_dims} {_unid}" if _dims else "VERIFICAR"
                    _ind_s, _res_s = _determinar_faixa(_tipo, _base_desc)
                    _prompt = (
                        "Você é especialista em certificação INMETRO Brasil (Portaria 302/2021).\n\n"
                        "Tenho uma descrição de produto SIMILAR no banco de dados:\n"
                        f"BASE: {_base_desc}\n\n"
                        f"Tipo identificado na imagem: {_tipo}\n"
                        f"Medidas reais: {_dim_str}\n\n"
                        "FAIXA ETÁRIA correta para este tipo (Portaria 302/2021):\n"
                        f"  INDICATIVO: {_ind_s}\n"
                        + (f"  RESTRITIVO: {_res_s}\n" if _res_s else
                           "  RESTRITIVO: não obrigatório\n") +
                        "\nTAREFA: Adapte a descrição BASE para o produto REAL visível nesta foto.\n\n"
                        "REGRAS ABSOLUTAS:\n"
                        "1. Olhe a imagem com MUITA ATENÇÃO — descreva SOMENTE o que está visível\n"
                        "2. Se a BASE tem 'ARMAS', 'LANÇA PIÃO', mas a foto mostra SÓ um pião → REMOVA as armas\n"
                        "3. Se a BASE tem 'SAIA', 'ASINHA', 'FANTASIA', 'TIARA', mas foto mostra SÓ a varinha → REMOVA\n"
                        "4. Se a BASE tem 'CONJUNTO C/ 2 PEÇAS' mas a foto mostra 1 → corrija a quantidade\n"
                        "5. Mantenha o padrão gramatical INMETRO da BASE\n"
                        f"6. Use as medidas: MEDIDAS {_dim_str}\n"
                        f"7. Use as idades: INDICATIVO {_ind_s}"
                        + (f", RESTRITIVO {_res_s}" if _res_s else "") + "\n"
                        "8. PORTUGUÊS BRASILEIRO — PIÃO (nunca PEONZA), TUDO MAIÚSCULAS\n"
                        "9. LIMITE: máximo 200 caracteres no total\n"
                        "   Use abreviações se necessário (mesmas do sistema INMETRO):\n"
                        "   INDICATIVO→IND.  RESTRITIVO→REST.  PRODUZIDO→PROD.\n"
                        "   ANOS→A  MESES→MES.  INJEÇÃO→INJ.  PLÁSTICO→PLAST.\n"
                        "   CONTROLE→CONT.  REMOTO→REM.  VELOCIDADE→VEL.  MEDIDAS→MED.\n"
                        "10. Retorne APENAS a descrição adaptada, sem explicações, sem aspas"
                    )
                    _content: list = []
                    if _img_bytes:
                        import base64 as _b64v
                        _b6 = _b64v.b64encode(_img_bytes).decode()
                        _mt = "image/png" if _img_bytes[:4] == b'\x89PNG' else "image/jpeg"
                        _content.append({"type": "image",
                                          "source": {"type": "base64",
                                                     "media_type": _mt, "data": _b6}})
                    _content.append({"type": "text", "text": _prompt})
                    _r = _client.messages.create(
                        model="claude-sonnet-4-6", max_tokens=350,
                        messages=[{"role": "user", "content": _content}]
                    )
                    _desc = _r.content[0].text.strip().upper()
                    _desc = _desc.replace('PEONZA', 'PIÃO').replace('PIAO ', 'PIÃO ')
                    return _abreviar_desc(_desc)
                except Exception:
                    return None

            def _claude_gerar(_img_bytes, _nome_orig, _tipo, _dims, _unid, _qtd, _exemplos, _api_key):
                """Passo 4: gera descrição INMETRO — estuda padrão do DB + usa regras da portaria 302/2021."""
                if not _api_key: return None
                try:
                    import anthropic as _ant
                    _client = _ant.Anthropic(api_key=_api_key)
                    _dim_str = f"{_dims} {_unid}" if _dims else "VERIFICAR"
                    _exs_txt = '\n'.join(f'  {i+1}. {e}' for i, e in enumerate(_exemplos))
                    _ind_sug, _res_sug = _determinar_faixa(_tipo)
                    _faixa_hint = (
                        f"Portaria INMETRO 302/2021 — sugestão para este tipo:\n"
                        f"  INDICATIVO sugerido: {_ind_sug}\n"
                        + (f"  RESTRITIVO sugerido: {_res_sug}\n" if _res_sug else
                           "  RESTRITIVO: não obrigatório para este tipo\n")
                        + "  (ajuste se a imagem indicar produto para outra faixa)\n"
                    )
                    _prompt = (
                        "Você é um especialista em certificação INMETRO do Brasil. "
                        "Sua função é gerar descrições técnicas de brinquedos para uso em certificação oficial.\n\n"
                        "═══ BANCO DE DADOS INMETRO — ESTUDE ESTE PADRÃO ═══\n"
                        "Analise os exemplos abaixo e aprenda a gramática/estrutura exata:\n"
                        + _exs_txt +
                        "\n\n═══ PRODUTO A DESCREVER ═══\n"
                        f"Tipo identificado na foto: {_tipo or 'BRINQUEDO'}\n"
                        f"Medidas do produto: {_dim_str}\n"
                        f"Quantidade de peças: {_qtd or '1'}\n\n"
                        "═══ FAIXA ETÁRIA (Portaria INMETRO 302/2021) ═══\n"
                        + _faixa_hint +
                        "\n═══ DISTINÇÕES OBRIGATÓRIAS ═══\n"
                        "Antes de escrever, identifique EXATAMENTE o que está na foto:\n"
                        "  PIÃO = brinquedo que GIRA SOBRE UMA PONTA no chão/superfície\n"
                        "     Corpo pode ser cônico, hambúrguer, esférico com ponta, metálico — qualquer formato\n"
                        "     → Se tem PONTA NA BASE para girar = PIÃO\n"
                        "  BOLA GIRATÓRIA = bola que você APERTA COM A MÃO e gira enquanto segura\n"
                        "     Não tem ponta, não gira no chão — ex: Pressure Rotating Ball\n"
                        "  FIDGET SPINNER = disco PLANO com rolamentos\n"
                        "  VARINHA = bastão longo — NÃO inclui saia/fantasia a menos que apareça\n\n"
                        "═══ REGRAS ABSOLUTAS ═══\n"
                        "1. PORTUGUÊS BRASILEIRO:\n"
                        "   PIÃO (NUNCA PEONZA/TROMPO), BONECA (nunca doll)\n"
                        "   CARRINHO (nunca car), VARINHA (nunca wand)\n"
                        "   BOLA GIRATÓRIA (nunca Rotating Ball)\n"
                        "2. TUDO EM MAIÚSCULAS\n"
                        "3. Descreva APENAS o produto principal visível na imagem\n"
                        "   PIÃO = tem PONTA NA BASE para girar no chão (qualquer formato de corpo)\n"
                        "   BOLA GIRATÓRIA = bola que se APERTA COM A MÃO, sem ponta\n"
                        "   Se é só varinha → sem saia/fantasia\n"
                        "   Se é só pião → sem lançador/armas\n"
                        f"4. Inclua: MEDIDAS {_dim_str}\n"
                        "5. Inclua: MECANISMO [A PILHA / A CORDA / MANUAL / ELETRONICO / PRESSAO...]\n"
                        "6. Inclua: C/ [N] PEÇAS (se mais de 1)\n"
                        f"7. Inclua: INDICATIVO {_ind_sug}  (ajuste se necessário)\n"
                        + (f"8. Inclua: RESTRITIVO {_res_sug}  (obrigatório — peças pequenas)\n"
                           if _res_sug else
                           "8. Omita RESTRITIVO (não necessário para este tipo)\n") +
                        "9. Material: DE PLÁSTICO / DE METAL / DE MADEIRA\n"
                        "10. Siga a estrutura dos exemplos EXATAMENTE\n"
                        "11. LIMITE: máximo 200 caracteres no total\n"
                        "    Use abreviações se necessário (padrão INMETRO):\n"
                        "    INDICATIVO→IND.  RESTRITIVO→REST.  PRODUZIDO→PROD.\n"
                        "    ANOS→A  MESES→MES.  INJEÇÃO→INJ.  PLÁSTICO→PLAST.\n"
                        "    CONTROLE→CONT.  REMOTO→REM.  VELOCIDADE→VEL.  MEDIDAS→MED.\n\n"
                        "Retorne APENAS a descrição técnica completa, sem explicações, sem aspas."
                    )
                    _content: list = []
                    if _img_bytes:
                        import base64 as _b64v
                        _b6 = _b64v.b64encode(_img_bytes).decode()
                        _mt = "image/png" if _img_bytes[:4] == b'\x89PNG' else "image/jpeg"
                        _content.append({"type": "image",
                                          "source": {"type": "base64",
                                                     "media_type": _mt, "data": _b6}})
                    _content.append({"type": "text", "text": _prompt})
                    _r = _client.messages.create(
                        model="claude-sonnet-4-6", max_tokens=400,
                        messages=[{"role": "user", "content": _content}]
                    )
                    _desc = _r.content[0].text.strip().upper()
                    # Pós-processamento: corrige palavras em espanhol/inglês escapadas
                    _desc = _desc.replace('PEONZA', 'PIÃO').replace('PERINOLA', 'PIÃO')
                    _desc = _desc.replace('TROMPO', 'PIÃO').replace('PIAO ', 'PIÃO ')
                    return _abreviar_desc(_desc)
                except Exception:
                    return None

            # ---- Geração automática: 4 etapas + adaptação visual + faixas etárias + limite 200 chars ----
            _file_key = f"gd_v8_{_arq_gd.name}_{len(_dados_gd)}"
            if _file_key not in st.session_state:
                _rows_out = []
                _prog = st.progress(0, text="Gerando…")
                for _di, _d in enumerate(_dados_gd):
                    _prog.progress((_di+1)/max(len(_dados_gd),1),
                                   text=f"Produto {_di+1}/{len(_dados_gd)}: {_d['REF']}…")
                    if not _d['_precisa']:
                        _rows_out.append({
                            '_ri': _d['_ri'], 'REF': _d['REF'], 'MARCA': _d['MARCA'],
                            'DESC': _d['DESC_EXIST'], 'ORIGEM': 'já preenchida',
                            'IMAGEM': None, 'TIPO_IA': ''
                        })
                        continue

                    _dims, _unid = _parse_med(_d['MED'])
                    _data_idx  = _d['_ri'] - _data_row0
                    _img_b     = _imgs_gd.get(_data_idx)
                    _img_uri   = _img_para_uri(_img_b) if _img_b else None
                    _tipo_prod = ''

                    # ETAPA 1 — busca exata/parcial por referência no DB
                    _base, _orig = _buscar_ref(_d['REF'])

                    if not _base:
                        # ETAPA 2 — Claude identifica o TIPO do produto (chamada curta, visão)
                        _tipo_prod = _claude_tipo(_img_b, _d['NOME'], _api_key_gd) or ''

                        # ETAPA 3 — busca DB pelo tipo identificado pela IA
                        if _tipo_prod:
                            _base, _orig = _buscar_tipo_db(_tipo_prod)

                    # ETAPA 3b — fallback sem API: busca pelo NOME original
                    # (funciona quando o nome tem palavras em português/inglês rastreáveis)
                    if not _base and not _api_key_gd and _d['NOME']:
                        _nome_words = [
                            w for w in str(_d['NOME']).upper().split()
                            if len(w) > 3 and w.isascii()
                        ]
                        for _nw in _nome_words[:3]:
                            try:
                                _q_fb = pd.read_sql_query(
                                    "SELECT nome, COUNT(*) AS cnt FROM sistema5_itens "
                                    "WHERE nome IS NOT NULL AND UPPER(nome) LIKE ? "
                                    "GROUP BY UPPER(TRIM(nome)) ORDER BY cnt DESC LIMIT 1",
                                    conn, params=[f'%{_nw}%']
                                )
                                if not _q_fb.empty:
                                    _base = _q_fb.iloc[0]['nome']
                                    _orig = f'banco (nome: {_nw})'
                                    break
                            except Exception:
                                pass

                    if _base:
                        # Detecta se a base tem componentes extras que não aparecem na imagem
                        _EXTRAS = {'ARMA', 'ARMAS', 'LANÇA', 'LANCA', 'SAIA', 'ASINHA',
                                   'FANTASIA', 'ROUPA', 'TIARA', 'COROA', 'ESPADA',
                                   'MASCARA', 'CAPA', 'CHAPEU'}
                        _base_up = _base.upper()
                        _tipo_up = (_tipo_prod or '').upper()
                        # Se a base tem palavras extras E o tipo identificado não inclui elas
                        _tem_extra = any(
                            ex in _base_up and ex not in _tipo_up
                            for ex in _EXTRAS
                        )
                        _orig_banco = _orig or 'banco'
                        if _tem_extra and _api_key_gd and _img_b:
                            # ETAPA 3c — adapta a base removendo o que não está na foto
                            _desc_adapt = _claude_adaptar_base(
                                _img_b, _base_up, _tipo_prod, _dims, _unid, _api_key_gd
                            )
                            if _desc_adapt:
                                _desc_final = _desc_adapt
                                _orig = _orig_banco + ' adaptado'
                            else:
                                _desc_final = _subst_med(_base_up, _dims, _unid) if _dims else _base_up
                        else:
                            # Base compatível: troca só as MEDIDAS
                            _desc_final = _subst_med(_base_up, _dims, _unid) if _dims else _base_up
                    else:
                        # ETAPA 4 — Claude gera do zero com exemplos relevantes
                        _exs = _buscar_exemplos_db(_tipo_prod)
                        _desc_gerada = _claude_gerar(
                            _img_b, _d['NOME'], _tipo_prod, _dims, _unid, _d['QTD'], _exs, _api_key_gd
                        )
                        if _desc_gerada:
                            _desc_final = _desc_gerada
                            if _dims and 'MEDIDAS' not in _desc_final:
                                _desc_final = _subst_med(_desc_final, _dims, _unid)
                            _orig = 'claude vision'
                        else:
                            _desc_final = (
                                '[REVISAR] PRODUTO DESCONHECIDO'
                                + (f', MEDIDAS {_dims} {_unid}' if _dims else '')
                            )
                            _orig = 'revisar'

                    _rows_out.append({
                        '_ri': _d['_ri'], 'REF': _d['REF'], 'MARCA': _d['MARCA'],
                        'DESC': _desc_final, 'ORIGEM': _orig or 'banco',
                        'IMAGEM': _img_uri, 'TIPO_IA': _tipo_prod
                    })

                _prog.empty()
                st.session_state['gd_resultado']  = _rows_out
                st.session_state['gd_bytes_orig'] = _bytes_gd_arq
                st.session_state[_file_key]        = True

            # ---- Resultado ----
            _res_gd = st.session_state.get('gd_resultado')
            if _res_gd:
                _df_res = pd.DataFrame(_res_gd)
                # banco = ref exata/parcial + banco+ia (tipo encontrado no DB via Claude)
                _n_banco  = int(_df_res['ORIGEM'].str.contains('banco', na=False).sum())
                _n_claude = int(_df_res['ORIGEM'].str.contains('claude vision', na=False).sum())
                _n_rev    = int(_df_res['ORIGEM'].str.contains('revisar', na=False).sum())
                _mc1,_mc2,_mc3,_mc4 = st.columns(4)
                _mc1.metric("Total", len(_df_res))
                _mc2.metric("Do banco", _n_banco,
                            help="Ref exata, ref parcial ou produto similar encontrado no DB")
                _mc3.metric("Via Claude AI", _n_claude,
                            help="IA identificou o tipo e gerou descrição sem base no banco")
                _mc4.metric("Revisar", _n_rev,
                            help="API não configurada ou produto não identificado")

                if _n_rev > 0 and not _api_key_gd:
                    st.warning(
                        f"⚠️ **{_n_rev}** produto(s) ficaram como [REVISAR] porque a chave API Claude "
                        "não está configurada. Com a chave, o sistema identifica o tipo do produto "
                        "na foto, busca similares no banco e gera a descrição automaticamente."
                    )
                elif _n_rev > 0:
                    st.warning(
                        f"⚠️ **{_n_rev}** produto(s) não identificados. Edite a descrição manualmente."
                    )

                # Garante coluna TIPO_IA existe
                if 'TIPO_IA' not in _df_res.columns:
                    _df_res['TIPO_IA'] = ''
                # Coluna com contagem de caracteres
                _df_res['CHARS'] = _df_res['DESC'].str.len()
                _n_long = int((_df_res['CHARS'] > 200).sum())
                if _n_long > 0:
                    st.warning(f"⚠️ {_n_long} descrição(ões) acima de 200 caracteres — edite antes de baixar.")
                st.info("💡 DESC é editável. CHARS mostra o tamanho — máximo 200. TIPO IA = o que Claude identificou na foto.")
                _df_edit = st.data_editor(
                    _df_res[['IMAGEM','REF','MARCA','TIPO_IA','DESC','CHARS','ORIGEM']],
                    use_container_width=True, num_rows="fixed", key="gd_editor",
                    column_config={
                        'IMAGEM':  st.column_config.ImageColumn("Foto", width="small"),
                        'TIPO_IA': st.column_config.TextColumn("Tipo IA", disabled=True,
                                                                help="Tipo identificado pelo Claude na foto"),
                        'CHARS':   st.column_config.NumberColumn("Chars", disabled=True,
                                                                  help="Nº de caracteres — máximo 200"),
                        'ORIGEM':  st.column_config.TextColumn(disabled=True),
                        'REF':     st.column_config.TextColumn("Referência", disabled=True),
                        'MARCA':   st.column_config.TextColumn(disabled=True),
                    }
                )

                # Gera o Excel original com a coluna DESCRIÇÃO preenchida
                _col_desc_pos = _col_pos.get('DESC')
                if _col_desc_pos:
                    _wb_out = _lwb_gd(BytesIO(st.session_state.get('gd_bytes_orig', _bytes_gd_arq)))
                    _ws_out = _wb_out.active
                    for _row_r in _df_edit.itertuples():
                        _ri_excel = _res_gd[_row_r.Index]['_ri']
                        _ws_out.cell(_ri_excel, _col_desc_pos).value = _row_r.DESC
                    _buf_orig = BytesIO()
                    _wb_out.save(_buf_orig)
                    st.download_button(
                        "⬇️ Baixar arquivo original com DESCRIÇÃO preenchida",
                        _buf_orig.getvalue(),
                        _arq_gd.name.replace('.xlsx','_descricoes.xlsx').replace('.xls','_descricoes.xls'),
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="dl_gd_orig"
                    )
                else:
                    _buf_gd = BytesIO()
                    _df_edit[['REF','MARCA','DESC','ORIGEM']].to_excel(
                        _buf_gd, index=False, engine='openpyxl')
                    st.download_button(
                        "⬇️ Baixar descrições geradas (Excel)",
                        _buf_gd.getvalue(), "descricoes_geradas.xlsx",
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="dl_gd_xlsx"
                    )
                st.caption(
                    "🔵 banco = base do banco com medidas trocadas  |  "
                    "🟢 claude vision = identificado pela IA  |  "
                    "🔴 revisar = sem API configurada"
                )

        except Exception as _e_gd_up:
            st.error(f"Erro ao processar arquivo: {_e_gd_up}")
            import traceback as _tb_gd_up
            st.code(_tb_gd_up.format_exc())


# ==========================================
# PÁGINA: FUNCIONALIDADES
# ==========================================
if _is_active("funcionalidades"):
    st.title("📘 Funcionalidades")
    st.caption("Guia do sistema: o que cada tela faz, como usar passo a passo e quais regras o sistema aplica. Atualizado com todas as telas do menu.")

    with st.expander("🗺️ Visão geral e fluxo de trabalho", expanded=True):
        st.markdown("""
O **C XML BR Engine** reúne, em um só lugar, o trabalho com certificados **IP-BRI**, registros de fábricas, XML, confirmações, descrições técnicas e **etiquetas** (gerar e conferir).

**Menu lateral, por grupo**
- **Principal:** Início, PDF → XML, XML Rápido, Certificados, Registros
- **Operações:** Confirmação, Pesquisa, Sistema 5, Gerar Descrições
- **Etiquetas:** Gerar Etiquetas, Gerar por Lote, Conferir Etiquetas, Conferir em Lote
- **Análise:** IP-BRI Pendentes, Cobertura, Correção Códigos, Qualidade Desc.
- **Ajuda:** Funcionalidades (esta tela)

**Legenda usada nas conferências:** ✅ tudo certo · ⚠️ confira manualmente · ❌ divergência real.
""")

    with st.expander("🏠 Início", expanded=False):
        st.markdown("""
Tela de abertura. Mostra **quatro contadores** do banco (Certificados, Itens, Registros e Itens do Sistema 5), um **card para cada tela** (o que ela é, as principais funções e o botão **Abrir**, que leva direto a ela) e as instruções de backup.
""")

    with st.expander("📄 PDF → XML", expanded=False):
        st.markdown("""
**O que faz:** lê um certificado IP-BRI em PDF, mostra os itens, **grava/atualiza o certificado no banco** e gera os XMLs.

**Importante:** assim que o PDF é enviado o sistema já grava ou atualiza o banco. **Não existe botão de confirmar.**

**O que é lido do PDF**
- **Certificado:** IP-BRI, CE-BRI, Produto, Data de Emissão, REV (se não achar, assume REV 0) e FAMÍLIA (os dígitos depois do último hífen do IP-BRI, sem zeros à esquerda).
- **Itens:** todas as tabelas de todas as páginas. Só entra linha com 6 ou mais colunas, ordem de 3 a 4 dígitos e código de barras válido. Se nada for encontrado, aparece o erro "Nenhum item encontrado".

**Regra de REV ao salvar (a chave é o IP-BRI)**
- **IP-BRI novo:** salva certificado e itens ("Novo certificado salvo").
- **REV igual ou menor que a do banco, e o certificado já tem itens:** não altera nada ("REV menor ou igual. Banco não alterado.").
- **REV igual ou menor, mas o certificado estava sem itens:** insere os itens (auto-correção de dado incompleto).
- **REV maior:** compara os itens antigos e novos pelo MODELO, registra no histórico o que mudou (item novo, item removido, MARCA/NOME/CODIGO alterados), substitui os itens e mostra "Atualizado REV x → y".

**Verificações na tela:** avisa se não existe registro vinculado (CE-BRI + Família) na tabela Registros, se há códigos de barras duplicados no PDF e se o IP-BRI não foi encontrado (nesse caso gera o XML, mas **não salva** no banco).

**Saída:** botão **Baixar XMLs** (`resultado_xml.zip`) com 3 arquivos, em ISO-8859-1: `xml_virgula.xml`, `xml_ponto.xml` e `xml_sem_caractere.xml` — só mudam no final do campo Modelo (`,`, `.` ou nada). O nome do produto é limitado a **200 caracteres**, com abreviações automáticas (por exemplo MECANISMO SIMPLES vira MEC.SIMPL.) e corte final se ainda passar.

**Limites:** um PDF por vez; o PDF precisa ter tabelas legíveis.
""")

    with st.expander("⚡ XML Rápido", expanded=False):
        st.markdown("""
**O que faz:** gera XML de certificados **INNAC** (formato de tabela diferente). **Não grava nada no banco.**

**Como usar:** envie **um ou vários PDFs**. Cada PDF aparece em um quadro com IP-BRI, CE-BRI, Data de Emissão e Revisão, a tabela de itens e os 3 XMLs (vírgula, ponto, sem caractere).

**Conferências:** compara a **quantidade de produtos declarada no PDF** com a **extraída** (✅ quando batem, ⚠️ quando diverge) e avisa descrições com mais de 200 caracteres, que são abreviadas no XML (com abreviações próprias do INNAC).

**Leitura:** só entram códigos com 8 ou mais dígitos; códigos repetidos no mesmo PDF são descartados (fica o primeiro).

**Saída:** um ZIP por PDF e, com 2 ou mais PDFs, o **Resumo do lote** e o botão **Baixar Todos** (`todos_xml_innac.zip`).
""")

    with st.expander("🗄️ Banco de Certificados", expanded=False):
        st.markdown("""
**O que faz:** consulta e gestão do banco de certificados.

- **Cartões no topo:** Certificados, Itens, Marcas distintas e Último cadastro.
- **Backup do Banco:** importar um `.db` (substitui **todo** o banco, com confirmação) e baixar o backup atualizado.
- **Exportar banco completo:** `banco_completo.csv`.
- **Enviar certificado para o banco:** mesmo leitor do PDF → XML, mas aqui o salvamento é **manual**, no botão **Salvar / Atualizar banco**. Usa as mesmas regras de REV.
- **Pesquisar item:** por Referência/Modelo ou por Código de Barras (busca por trecho), com os dados do certificado e do registro. Baixa CSV.
- **Itens Repetidos:** códigos de barras que aparecem mais de uma vez no banco inteiro. Baixa CSV.
- **Filtro geral por Marca:** lista os itens da marca e baixa CSV.
- **Histórico por IP-BRI:** cada criação, atualização, REV ignorada, item novo, item removido e campo alterado. Baixa CSV.
- **Remover Certificado:** exige digitar o **IP-BRI exato** e marcar a confirmação; apaga o certificado e os itens dele (o histórico e os registros permanecem).
""")

    with st.expander("📋 Registros", expanded=False):
        st.markdown("""
**O que faz:** cadastra, por cliente (base), o vínculo **CE-BRI + Família → número de Registro**, agrupado por **fábrica**. Outras telas usam esses dados (Confirmação, Pesquisa, Rotulagem...).

**Enviar Excel de Registros**
1. Informe o **Nome da Base / Cliente** (o envio só libera depois disso).
2. Escolha **como salvar**:
   - **Substituir tudo desta base:** apaga os registros daquela base e recadastra do zero (só aquela base; as outras não são afetadas).
   - **Mesclar:** não apaga nada. Fábricas já cadastradas mantêm o endereço; entram só famílias/CE-BRI ainda não cadastrados. Os que já existem **não são alterados** (para mudar um número use "Editar registro de um item").
3. Envie o Excel. **Cada aba é uma fábrica.** Renomeie a fábrica e informe o endereço (no modo Mesclar, o nome precisa bater exatamente com a fábrica já cadastrada).
4. Confira a prévia e clique em salvar.

**Como o Excel é lido:** procura o cabeçalho com FAMÍLIA e REGISTRO; só aceita registro no formato número/número (ex.: 004273/2023). O **CE-BRI vem do nome da aba** (`CE-BRI-...`).

**Outras seções**
- **Editar registro de um item específico:** Cliente → Família; só o número do Registro é editável.
- **Backup dos Registros / Banco:** importar `.db` (substitui o banco inteiro) e baixar CSV dos registros.
- **Visualizar Bases:** uma tabela por fábrica, com CSV.
- **Editar endereço de fábrica já salva:** altera só o **endereço** (o CE-BRI é somente leitura) e propaga para o Sistema 5.
- **Sincronizar endereços do Sistema 5 com Registros:** copia endereço **e CE-BRI** dos Registros para as fábricas e itens do Sistema 5.
- **Corrigir CE-BRIs inconsistentes:** para fábricas com `- CE-BRI-` no nome, acerta o CE-BRI nas tabelas Registros e Sistema 5.
- **Excluir registros de um cliente:** exige confirmação; não afeta certificados nem Sistema 5.
""")

    with st.expander("✅ Confirmação", expanded=False):
        st.markdown("""
**O que faz:** preenche automaticamente um Excel de confirmação usando o banco (Sistema 5 primeiro, certificados depois) e devolve o mesmo Excel preenchido.

**Cores da planilha (por faixa de cor, não precisa ser o tom exato)**
- 🟢 **Verde** = referência (MODELO) a buscar.
- 🟡 **Amarelo** = campo a preencher.
- 🔵 **Azul** = cabeçalho da coluna (diz qual campo vai nas células amarelas abaixo).

**Campos que preenche:** MARCA, MODELO, NOME, CODIGO, IP_BRI, CE_BRI, REGISTRO, ENDERECO, FAMILIA, ITEM, TIPO_PROCESSO, DATA_PROCESSO, ARQUIVO_ORIGEM e IP_PROCESSO.

**Ordem de busca:** 1º **Sistema 5** (processo mais recente; usa a data do processo e, se não houver, a do upload); se não achar, **certificado oficial** (maior revisão). O IP-BRI vem do certificado oficial; se não houver, do cadastro manual da família; se não houver, usa o número da família. O REGISTRO vem da tabela Registros (CE-BRI + Família).

**Filtro rigoroso de referência (opcional):** desligado, "0122" também casa com "0122-18"; ligado, sufixo numérico é rejeitado. "DT-103" nunca casa com "DT-1039".

**Mais de um candidato:** quando a mesma referência existe em **marcas diferentes**, o sistema pede para você escolher a marca correta antes de gerar. Com a mesma marca, usa o primeiro pela prioridade padrão.

**Avisos:** referências verdes não encontradas; **BLOCOS DE MONTAR** sem a quantidade de peças ("C/ N PÇS") no nome; código de barras diferente do cadastrado no Sistema 5. O NOME é limitado a 200 caracteres (com abreviações) e o CODIGO é gravado como texto (não perde zero).

**Saída:** baixar pelo navegador ou **Salvar direto no PC** (abre a janela do Windows; funciona quando o sistema roda na própria máquina).

**Ferramentas na tela:** Testar referência antes de preencher; Diagnosticar uma referência específica; Corrigir datas de processos já cadastrados.
""")

    with st.expander("🔍 Pesquisa Avançada", expanded=False):
        st.markdown("""
Consulta cruzada, só leitura:
- **IP-BRI → Registro:** digite o IP-BRI (com ou sem `IP-BRI-`) e veja registro, fábrica, endereço, REV, produto e data de emissão.
- **Registro → IP-BRI:** digite o registro (ex.: 003889/2023) e veja o(s) IP-BRI, a fábrica e o fabricante.

A busca é por **"começa com"** e o resultado pode ser baixado em CSV.
""")

    with st.expander("📦 Sistema 5", expanded=False):
        st.markdown("""
**O que faz:** guarda processos que **ainda não têm certificado IP-BRI oficial** (inclusões, manutenções, recertificações), com seus itens. A Confirmação consulta o Sistema 5 primeiro.

**Categorias:** SISTEMA 5 NOVO PROJETO, SISTEMA 5 PROPRIOS e SISTEMA 5 FOCUS. O cliente padrão de Novo Projeto (BOLSA) e de Focus (FOCUS) pode ser editado; em Próprios você escolhe ou cria o cliente.

**Enviar processos:** Excels individuais ou um **ZIP** com vários (acima de 80 MB avisa que demora; acima de 150 MB pede lotes menores).

**O sistema lê o NOME do arquivo**
- **IP do processo** (obrigatório), ex.: `IP-0094-26`. Sem IP no nome o arquivo é rejeitado.
- **Tipo:** MANUT = Manutenção, RECERT = Recertificação, INICIAL, INCLUS = Inclusão, senão Outros (dá para trocar por arquivo).
- **Data:** DD-MM-AA ou AAAA, guardada como AAAA-MM-DD. É ela que define o "processo mais recente".
- **Fábrica:** código como `F01` liga automaticamente ao CE-BRI e endereço dos Registros.

**Como o Excel é lido:** cada **aba é uma família** (número no nome da aba; abas com DESCONSIDERADO são ignoradas). Cabeçalho com MODELO, MARCA, CODIGO e NOME. Preserva zero à esquerda do código, ignora linhas de rodapé e remove duplicados (família + modelo + código).

**Revisão antes de salvar:** um cartão por arquivo (tipo e data editáveis, prévia dos itens, incluir ou não, substituir processo existente) e botão **Salvar N processo(s)**.

**Ferramentas:** Pesquisa Global; baixar lista de fábricas; limpar itens DESCONSIDERADOS; Verificador de descrições sem medidas; Mover processos em lote para outra fábrica; Excluir processos em lote por IP; navegação Categoria → Cliente → Fábrica → Processo, com exclusão individual e por fábrica (sempre com confirmação).
""")

    with st.expander("✍️ Gerar Descrições", expanded=False):
        st.markdown("""
**O que faz:** gera a descrição técnica do produto no padrão do banco, com limite de **200 caracteres**, e sugere **cliente, categoria, fábrica e família** com base no Sistema 5. Exemplo: `BRINQUEDO CARRINHO DE PLÁSTICO PVC, PRODUZIDO POR INJEÇÃO, MEDIDAS 30X20X10 CM, MECANISMO SIMPLES, INDICATIVO +3ANOS, RESTRITIVO -3ANOS`.

**Quatro formas de usar**
- **📸 Descrever por Foto** (usa IA): envie a foto e informe as medidas; a IA identifica o tipo e o sistema busca produtos parecidos. **Precisa da chave da Anthropic.**
- **🔍 Descrever Sem IA — Template Manual:** preencha tipo, material, mecanismo, processo, medidas, peças e faixa etária. Sem custo. Se existir família parecida no banco, usa um exemplo real trocando só medidas, peças e faixa etária.
- **📋 Lote Sem IA:** planilha com Tipo, Medidas, Qtd e Material; devolve um Excel com descrição, família, fábrica, categoria e cliente sugeridos. Mecanismo e processo saem fixos (SIMPLES e INJEÇÃO).
- **📊 Modo Planilha:** para a planilha de pedido com cabeçalho azul e fotos embutidas. Procura a referência no banco; se não achar, a IA identifica pela foto (se houver chave). Devolve o **mesmo Excel** com a coluna DESCRIÇÃO preenchida, editável antes de baixar.

**Regras:** ordem fixa dos campos; "C/ N PÇS" só quando há mais de uma peça; faixa etária sugerida por tipo de produto; abreviações automáticas acima de 200 caracteres; produto não reconhecido fica marcado **[REVISAR]**.

**Atenção:** o sistema **não mede o produto** (as medidas vêm da planilha ou são digitadas). A faixa etária é sugestão e deve ser revisada. Sem a chave da Anthropic só funcionam os modos sem IA e a busca por referência.
""")

    with st.expander("🎨 Gerar Etiquetas", expanded=False):
        st.markdown("""
**O que faz:** gera o Word das etiquetas a partir do Excel: monta o **selo** (com o registro do item), o **código de barras**, os **textos** de ATENÇÃO, INDICAÇÃO e ADVERTÊNCIA e os dados do importador.

**Cadastros necessários (abas da própria tela)**
- **👤 Clientes (importadores):** apelido, razão social, CNPJ, endereço e SAC (obrigatórios: apelido, razão social e CNPJ). A origem é digitada na hora de gerar.
- **📌 Modelos de selo:** 4 modelos Word (Amarelo, Preto e Branco, Compacto Colorido, Compacto Preto e Branco). O sistema troca o número de registro do modelo pelo do item e converte o selo em imagem.
- **📝 Textos padrão da etiqueta:** por tipo de etiqueta e categoria. `**texto**` vira negrito e `{IDADE}` é trocado pela idade do produto. Há um botão para importar os 23 textos padrão.
- **🖼️ Assets Genéricos:** imagens do **chorão -3 anos**, **chorão -18 meses** e **pilha/bateria**.
- **🎨 Logos de clientes:** opcional.

**Como gerar (aba 🏭 Gerar etiquetas)**
1. Escolha o cliente, a origem e se há solicitante.
2. Informe a **Data de Fabricação** e o **Lote** (ex.: 202612).
3. Envie o Excel. O **número de registro vem da coluna REGISTRO do Excel.**
4. Para cada item o sistema já sugere o tipo, a idade, as peças e os textos; ajuste o que precisar.
5. Clique em gerar. A barra mostra o andamento; a geração espera todos os selos ficarem prontos. Baixe o Word (para PDF, abra no Word e use "Salvar como PDF").

**Tipos de etiqueta:** Padrão, C/ Pilha, Maquiagem e Massa de Modelar.

**Regras aplicadas**
- **Idade e restritivo** são lidos do nome do item no Excel. O restritivo entra no texto de ATENÇÃO.
- **Chorão:** -3 anos quando a idade é em ANOS. Em produtos +18 meses, usa o chorão -18 meses quando há restritivo -18 (ou "sem restrição" com a coluna CORDA marcada); "sem restrição" e sem corda não leva chorão.
- **ATENÇÃO vem em branco por padrão** quando o produto é "SEM RESTRIÇÃO" (ou +18 meses) e não tem pilha; com pilha, vem o texto sem "partes pequenas". Você pode trocar o texto em cada item.
- **Etiqueta C/ Pilha:** referência, nome e código de barras ficam na coluna esquerda e a imagem da pilha acompanha a ADVERTÊNCIA.
- **Acabamento:** quando a coluna da direita tem pouco texto, o sistema distribui respiros e aumenta o código de barras para a etiqueta ficar equilibrada. Etiqueta já cheia não muda.
- **Conta e ordem:** em "Tem solicitante?" escolha **Conta e ordem**. O CNPJ do solicitante é preenchido e entra o aviso "Importação por conta e ordem de terceiros, conforme determina a instrução normativa (SFR) Nº 1.861 de 27 de dezembro de 2018." (no fim da coluna esquerda; na etiqueta C/ Pilha, embaixo do código de barras).
- **Selos:** são convertidos pelo LibreOffice e guardados em cache; na segunda vez com o mesmo registro é instantâneo.

**🏷️ Rotulagem (aba ao lado):** igual à geração normal, mas cada item pode ter um cliente/solicitante diferente, e todos saem em um único Word. Aqui o registro ainda é buscado na base de Registros (fábrica + família).

**Editor visual (opcional):** o botão "Mostrar editor visual" permite arrastar logo e pilha e ajustar o tamanho da etiqueta. Vem desligado para a tela ficar leve.
""")

    with st.expander("🗂️ Gerar por Lote", expanded=False):
        st.markdown("""
**O que faz:** com **um Excel que tem a coluna LOTE**, gera **um Word para cada lote**, com o nome do lote e só as etiquetas dele. Usa o mesmo motor da Gerar Etiquetas.

**Como usar**
1. Escolha o cliente, a origem e o solicitante (inclui a opção **Conta e ordem**).
2. Informe a **Data de Fabricação** (a mesma para todos os arquivos) e o **Lote impresso na etiqueta** (a data, ex.: 202612). Em branco, o sistema usa ano+mês da data de fabricação.
3. Envie o Excel. O sistema mostra quantos lotes existem e o nome de cada arquivo.
4. Revise a **tabela editável** (tipo, selo, peças, idade e unidade). Já vem preenchida pelas mesmas regras da Gerar Etiquetas.
5. Clique em gerar e baixe o **ZIP** com todos os Words, ou um lote por vez.

**Pontos importantes**
- A coluna **LOTE** do Excel só **separa os arquivos**. O campo "Lote:" impresso na etiqueta é a data informada.
- Coluna opcional **SELO**: escreva *amarelo*, *preto e branco*, *compacto colorido* ou *compacto preto e branco* em cada linha. Maiúsculas, acentos e abreviações como P&B são aceitos; texto em branco ou não reconhecido usa o selo padrão e aparece em aviso.
- Itens sem lote vão para o arquivo `SEM_LOTE.docx`.
- O registro vem do Excel. Logo do cliente e editor visual não existem nesta tela.
""")

    with st.expander("🏷️ Conferir Etiquetas (conferência)", expanded=False):
        st.markdown("""
**O que faz:** confere se cada etiqueta do **Word** bate com o **Excel (ORDER LIST)**.

**Como usar:** envie o Excel e o Word (uma tabela por etiqueta) e veja o resultado de cada etiqueta.

**Como o sistema acha os dados:** o cabeçalho do Excel é achado pela cor azul (`#00CCFF` ou `#00B0F0`) ou pela palavra REFERENCIA. Cada etiqueta é ligada ao Excel pela **referência**; se não existir no Excel, dá ❌ "Referência não encontrada".

**Checagens feitas em cada etiqueta**
1. **Marca** — igual à do Excel (marca não lida na etiqueta vira ⚠️).
2. **Indicativo de idade** — do nome do Excel. Se o Excel tem e a etiqueta não, dá ❌.
3. **Restritivo de idade** — idem.
4. **Imagem do chorão** — obrigatória quando o restritivo é -3 anos, -36 meses ou -18 meses. Avisa quando a etiqueta tem chorão e o Excel não pede.
5. **Pilha/bateria** — quando o nome tem PILHA (ou "à/com/por bateria"), exige a **imagem da pilha** e o bloco **ADVERTÊNCIA** falando de pilha/bateria. Avisa se a etiqueta tem pilha e o Excel não indica.
6. **Código de barras** — lido da imagem da etiqueta e comparado com o do Excel.
7. **Número de registro** — lido do selo por OCR e comparado com o do Excel. Diferença de 1 dígito vira ⚠️ (provável erro de leitura).
8. **Ortografia** — só nos textos de ATENÇÃO, INDICAÇÃO, ADVERTÊNCIA e na linha de referência; vira ⚠️.
9. **Data de fabricação** — precisa ser o **mês e ano atuais**. Data não encontrada vira ⚠️.
10. **Quantidade** — compara com a coluna QUANTIDADE, PEÇAS ou QTD do Excel.
11. **Peças no nome** — o "C/ N PÇS" do nome (Excel e etiqueta) precisa bater com a Quantidade impressa na etiqueta.

**O sistema não fica calado:** se o nome do Excel tem INDICATIVO ou RESTRITIVO mas o valor não pôde ser lido, aparece ⚠️ pedindo conferência manual.

**Como reconhece as imagens:** chorão e pilha são identificados pela imagem **idêntica** à cadastrada em Assets Genéricos; sem correspondência vale a regra antiga (JPEG pequeno = chorão, PNG pequeno = pilha). Ler o código de barras **não** conta como pilha.

**Resultado:** ✅ / ⚠️ / ❌ por etiqueta, **Prova real** (código de barras e registro do Excel × da etiqueta lado a lado), aviso de referências **duplicadas** no Word e filtro Todas / Apenas com erro / Apenas OK. Quando há erro corrigível (data, registro, indicativo, restritivo) dá para baixar um **Word com correções automáticas**.

**Requisitos:** LibreOffice (converte a imagem do código de barras) e Tesseract (lê o registro). Excel `.xls` antigo é convertido automaticamente. O **Modo debug** mostra os detalhes técnicos.
""")

    with st.expander("📑 Conferir em Lote (vários Word)", expanded=False):
        st.markdown("""
**O que faz:** confere **vários Word de uma vez** contra um ou mais Excel, com **exatamente as mesmas regras** da Conferir Etiquetas.

**Como usar:** envie o(s) Excel e todos os Word, marque (se quiser) "Gerar também o Word corrigido" e clique em **Conferir**. A barra mostra o arquivo em andamento.

**O que aparece**
- **Resumo por arquivo:** etiquetas, ✅, ⚠️, ❌, duplicadas e a situação de cada Word. O **lote impresso** (a data) é lido de dentro das etiquetas.
- **Detalhes:** "Todos os arquivos" lista cada etiqueta com problema (com o nome do arquivo); ou escolha um arquivo. Mostra erros, avisos e a Prova real.
- **Entre arquivos:** referências repetidas em mais de um Word e itens do Excel sem etiqueta em nenhum arquivo.
- **Conferência por lote:** quando o Excel tem a coluna **LOTE** preenchida, compara o nome de cada Word com o lote e aponta etiquetas **faltando** no arquivo do lote, etiquetas de **outro lote**, arquivo sem lote correspondente e lote sem arquivo.
- **Relatório em Excel** (abas Resumo, Por lote, Detalhes e Só problemas) e, se marcado, um ZIP com os Words corrigidos.

**Sem a coluna LOTE:** cada Word continua sendo conferido etiqueta por etiqueta; só não há a conferência "cada etiqueta no arquivo certo".

**Reaproveitamento:** se você acrescentar um arquivo depois, os já conferidos não são refeitos. O botão **Limpar resultados** zera tudo.
""")

    with st.expander("⏳ IP-BRI Pendentes", expanded=False):
        st.markdown("""
**O que faz:** acha as famílias do Sistema 5 (CE-BRI + Família) que **ainda não têm IP-BRI**, nem em certificado oficial nem em cadastro manual, e permite cadastrar o IP-BRI.

**Seções**
- **Famílias pendentes:** tabela e CSV.
- **Cadastrar IP-BRI de uma família pendente:** escolha a família e digite o IP-BRI (aceita "1550-26" e vira `IP-BRI-1550-26`).
- **Cadastro manual direto:** CE-BRI + Família + IP-BRI.
- **IP-BRI manuais já cadastrados:** tabela e CSV.
- **Editar ou excluir:** altera o IP-BRI e a observação, ou exclui (a exclusão exige confirmação e a família volta para a lista de pendentes).

**Regra:** o sistema **bloqueia o mesmo IP-BRI em outro vínculo**. O cadastro manual só liga CE-BRI + Família ao IP-BRI; não cria certificado nem itens.
""")

    with st.expander("📊 Painel de Cobertura", expanded=False):
        st.markdown("""
**O que faz:** visão por cliente → fábrica → CE-BRI → família → itens.

- **5 contadores:** Clientes, Fábricas, Famílias em Registros, Famílias no Sistema 5 e Pendentes de IP-BRI.
- **Resumo por fábrica** e **Detalhamento por família**, com filtros em cascata (Cliente, Fábrica, CE-BRI). Cada família mostra o **status do IP-BRI: OFICIAL, MANUAL ou PENDENTE**.
- **Itens de uma família:** lista os itens do **Sistema 5** da família escolhida.
- Todas as tabelas têm botão de CSV.
""")

    with st.expander("🔧 Correção de Códigos de Barras", expanded=False):
        st.markdown("""
**O que faz:** audita códigos que podem ter **perdido o zero à esquerda** (comum quando o Excel trata o código como número).

**Critério de suspeito:** código com **menos de 13 dígitos** ou terminado em **".0"**. Roda separado para o **Sistema 5** e para os **Certificados oficiais**, com CSV de suspeitos.

**Como corrigir (item por item):** escolha o item e **digite o código correto** (8 a 14 dígitos) ou use **Completar com zero à esquerda até 13, 14 ou 12**.

**Atenção:** cada clique **grava na hora e não tem desfazer**. O sistema nunca corrige em massa.
""")

    with st.expander("🔎 Qualidade das Descrições", expanded=False):
        st.markdown("""
**O que faz:** confere a **ordem** das descrições (campo nome) dos itens do **Sistema 5**. Somente leitura: não altera nada.

**Como usar:** escolha Cliente, Família e o máximo de registros, e clique em **Verificar agora**.

**O que é conferido**
- VARIADOS e SORTIDOS depois de PRODUZIDO POR.
- MEDIDAS antes de PRODUZIDO POR e MECANISMO antes de MEDIDAS.
- INDICATIVO antes de MECANISMO.
- Presença de PRODUZIDO POR, MEDIDAS, MECANISMO, INDICATIVO e de RESTRITIVO ou SEM RESTRIÇÃO.

**Saída:** resumo por tipo de erro, detalhamento com filtro e relatório em Excel.
""")

    with st.expander("💾 Backup e segurança dos dados", expanded=False):
        st.markdown("""
O banco de dados é o arquivo **`certificados.db`**, na pasta do sistema. Os dados ficam salvos nele.

- **Gerar backup:** menu lateral → **⬇️ GERAR E BAIXAR BACKUP ZIP** → **💾 Baixar backup gerado**. O ZIP traz o banco (`backup_db/certificados_...db`), planilhas CSV (banco completo, registros, certificados, itens, histórico) e um LEIA-ME.
- **Restaurar:** menu lateral → **Restaurar backup** → envie o arquivo **`.db`** (extraia do ZIP) e confirme. **Isso substitui o banco inteiro.** As telas Certificados e Registros também têm importar/baixar o `.db`.
- **Boa prática:** gerar o backup no fim do dia e guardar em local seguro. Depois das 18h o menu lembra disso.
""")

    with st.expander("⚙️ Regras técnicas gerais", expanded=False):
        st.markdown("""
- **LibreOffice e Tesseract** são localizados automaticamente (PATH, Program Files, pasta local do sistema).
- **Excel `.xls` antigo** é convertido para `.xlsx` quando necessário.
- **Cabeçalhos de Excel:** achados pela cor azul (`#00CCFF` / `#00B0F0`) ou pelo texto (REFERENCIA, FAMILIA...). A cor das células de dados não é usada.
- **Conversão de selos e códigos de barras:** usam o LibreOffice e guardam o resultado em cache para não repetir trabalho.
- **Todas as tabelas** (certificados, itens, registros, Sistema 5, histórico, IP-BRI manuais, clientes e textos de etiqueta, modelos de selo, assets) ficam no mesmo arquivo SQLite, o que permite o backup e a restauração completos.
""")
