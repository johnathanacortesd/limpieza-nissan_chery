import streamlit as st
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from excel_io import load_dossier_workbook
import datetime
import io
import re
import html
import unicodedata
import joblib
import numpy as np
import nltk
from pathlib import Path
from difflib import SequenceMatcher
from functools import lru_cache
from collections import defaultdict

# ──────────────────────────────────────────────────────────────────────────────
# CONFIGURACIÓN DE PÁGINA
# ──────────────────────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Dossier Intelligence · Procesador",
    page_icon="📰",
    layout="wide",
    initial_sidebar_state="collapsed"
)

st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@300;400;500;600;700&family=DM+Mono:wght@400;500&display=swap');

    html, body, [class*="css"] { font-family: 'DM Sans', sans-serif; }
    .stApp { background-color: #F7F9F8; }
    #MainMenu, footer, header { visibility: hidden; }
    .block-container { padding-top: 2rem; padding-bottom: 3rem; max-width: 1600px; padding-left: 2.5rem; padding-right: 2.5rem; }
    [data-testid="stTabs"] code { white-space: normal; word-break: break-word; }
    [data-testid="stTabs"] table { display: block; overflow-x: auto; }

    .app-header {
        background: linear-gradient(135deg, #0D4F3C 0%, #1A7A5E 60%, #22A37A 100%);
        border-radius: 12px; padding: 1.1rem 1.8rem; margin-bottom: 1.2rem;
        position: relative; overflow: hidden; display: flex; align-items: center; gap: 1.2rem;
    }
    .app-header::before {
        content: ''; position: absolute; top: -30px; right: -30px;
        width: 120px; height: 120px; background: rgba(255,255,255,0.06); border-radius: 50%;
    }
    .app-header p { color: rgba(255,255,255,0.9); font-size: 0.92rem; font-weight: 500; margin: 0; }
    .app-header .badge {
        display: inline-block; background: rgba(255,255,255,0.15); color: #fff;
        font-size: 0.7rem; font-weight: 600; letter-spacing: 0.08em; text-transform: uppercase;
        padding: 0.2rem 0.6rem; border-radius: 20px; border: 1px solid rgba(255,255,255,0.25);
        white-space: nowrap; flex-shrink: 0;
    }

    .card {
        background: #FFFFFF; border: 1px solid #E8EFEC; border-radius: 12px;
        padding: 1.6rem 1.8rem; margin-bottom: 1.2rem;
        box-shadow: 0 1px 4px rgba(13,79,60,0.06);
    }
    .card-title {
        font-size: 0.8rem; font-weight: 600; letter-spacing: 0.1em; text-transform: uppercase;
        color: #1A7A5E; margin-bottom: 1rem;
    }

    .metrics-row { display: flex; gap: 1rem; margin: 1.5rem 0; }
    .metric-card {
        flex: 1; background: #FFFFFF; border: 1px solid #E8EFEC; border-radius: 12px;
        padding: 1.4rem 1.6rem; text-align: center; box-shadow: 0 1px 4px rgba(13,79,60,0.06);
    }
    .metric-card .metric-value {
        font-size: 2.2rem; font-weight: 700; color: #0D4F3C; line-height: 1;
        margin-bottom: 0.4rem; font-family: 'DM Mono', monospace;
    }
    .metric-card .metric-label { font-size: 0.78rem; color: #6B8F82; font-weight: 500; letter-spacing: 0.03em; }
    .metric-card.accent .metric-value { color: #1A7A5E; }
    .metric-card.muted  .metric-value { color: #9BB5AC; }

    .success-banner {
        background: linear-gradient(135deg, #0D4F3C, #1A7A5E); border-radius: 12px;
        padding: 1.2rem 1.8rem; display: flex; align-items: center; gap: 1rem;
        margin: 1.5rem 0; box-shadow: 0 2px 12px rgba(13,79,60,0.2);
    }
    .success-banner .icon { font-size: 1.6rem; line-height: 1; }
    .success-banner .text strong { display: block; color: #FFFFFF; font-size: 1rem; font-weight: 700; margin-bottom: 0.15rem; }
    .success-banner .text span { color: rgba(255,255,255,0.72); font-size: 0.85rem; }

    .step { display: flex; align-items: flex-start; gap: 1rem; margin-bottom: 0.8rem; }
    .step-num {
        min-width: 28px; height: 28px; background: #1A7A5E; color: white; border-radius: 50%;
        display: flex; align-items: center; justify-content: center;
        font-size: 0.78rem; font-weight: 700; margin-top: 1px;
    }
    .step-text { color: #2D5A4A; font-size: 0.9rem; line-height: 1.6; }

    [data-testid="stFileUploader"] {
        background: #FFFFFF; border: 2px dashed #B2D4C8; border-radius: 12px;
        padding: 0.5rem; transition: border-color 0.2s;
    }
    [data-testid="stFileUploader"]:hover { border-color: #1A7A5E; }

    .stButton > button[kind="primary"] {
        background: linear-gradient(135deg, #0D4F3C, #1A7A5E); color: white;
        border: none; border-radius: 10px; padding: 0.7rem 2rem;
        font-family: 'DM Sans', sans-serif; font-size: 0.95rem; font-weight: 600;
        letter-spacing: 0.01em; transition: all 0.2s;
        box-shadow: 0 2px 8px rgba(13,79,60,0.25); width: 100%; height: 48px;
    }
    .stButton > button[kind="primary"]:hover {
        background: linear-gradient(135deg, #0A3D2E, #156A50);
        box-shadow: 0 4px 14px rgba(13,79,60,0.35); transform: translateY(-1px);
    }
    .stButton > button[kind="primary"]:disabled { background: #C5D9D4; box-shadow: none; transform: none; }

    .stDownloadButton > button {
        background: #FFFFFF; color: #0D4F3C; border: 2px solid #1A7A5E;
        border-radius: 10px; padding: 0.65rem 1.8rem;
        font-family: 'DM Sans', sans-serif; font-size: 0.9rem; font-weight: 600;
        transition: all 0.2s; width: 100%; height: 48px;
    }
    .stDownloadButton > button:hover {
        background: #F0F7F4; box-shadow: 0 2px 10px rgba(13,79,60,0.15); transform: translateY(-1px);
    }

    .stWarning { background: #FFF8ED; border: 1px solid #F5C97A; border-radius: 10px; }
    .stError   { background: #FEF2F2; border: 1px solid #FCA5A5; border-radius: 10px; }
    .stProgress > div > div > div { background: linear-gradient(90deg, #1A7A5E, #22A37A); border-radius: 4px; }
    .streamlit-expanderHeader { background: #F7F9F8; border-radius: 8px; font-weight: 500; color: #0D4F3C; }
    [data-testid="stDataFrame"] { border-radius: 10px; overflow: hidden; border: 1px solid #E8EFEC; }
    hr { border: none; border-top: 1px solid #E8EFEC; margin: 1.5rem 0; }
    .stSpinner > div { border-top-color: #1A7A5E !important; }

    .file-status {
        display: flex; align-items: center; gap: 0.6rem; padding: 0.7rem 1rem;
        border-radius: 8px; font-size: 0.87rem; font-weight: 500; margin-top: 0.5rem;
    }
    .file-status.ok      { background: #F0F7F4; color: #0D4F3C; border: 1px solid #B2D4C8; }
    .file-status.missing { background: #FFF8ED; color: #92400E; border: 1px solid #F5C97A; }

    .results-header {
        font-size: 1.1rem; font-weight: 700; color: #0D4F3C;
        margin: 1.8rem 0 1rem 0; padding-bottom: 0.5rem; border-bottom: 2px solid #E8EFEC;
    }
</style>
""", unsafe_allow_html=True)

# NLTK stopwords
try:
    nltk.data.find('corpora/stopwords')
except LookupError:
    with st.spinner("Descargando recursos de lenguaje por primera vez..."):
        nltk.download('stopwords')

# ──────────────────────────────────────────────────────────────────────────────
# CONSTANTES
# ──────────────────────────────────────────────────────────────────────────────
SIMILARITY_THRESHOLD_TITULOS = 0.93

FINAL_ORDER = [
    "ID Noticia", "Fecha", "Hora", "Medio", "Tipo de Medio", "Sección - Programa",
    "Región", "Título", "Autor - Conductor", "Nro. Pagina", "Dimensión",
    "Duración - Nro. Caracteres", "CPE", "Tier", "Audiencia", "Tono", "Tema",
    "Temas Generales - Tema", "Resumen - Aclaracion", "Link Nota",
    "Link (Streaming - Imagen)", "Menciones - Empresa", "ID Original Retenido"
]

TIPO_MEDIO_MAP = {
    'online': 'Internet', 'internet': 'Internet',
    'diario': 'Prensa',
    'am': 'Radio', 'fm': 'Radio', 'radio': 'Radio',
    'aire': 'Televisión', 'cable': 'Televisión', 'tv': 'Televisión',
    'television': 'Televisión', 'televisión': 'Televisión',
    'revista': 'Revistas', 'revistas': 'Revistas',
}

# ──────────────────────────────────────────────────────────────────────────────
# CARGA DE MODELOS PKL
# ──────────────────────────────────────────────────────────────────────────────
@st.cache_resource
def load_ml_models():
    try:
        sentiment_pipeline = joblib.load('pipeline_sentimiento.pkl')
        topic_pipeline     = joblib.load('pipeline_tema.pkl')
        return sentiment_pipeline, topic_pipeline
    except FileNotFoundError as e:
        st.error(
            f"**Error Crítico:** No se encontró `{e.filename}`. "
            "Asegúrate de que `pipeline_sentimiento.pkl` y `pipeline_tema.pkl` "
            "estén en la misma carpeta que esta app."
        )
        st.stop()

# ──────────────────────────────────────────────────────────────────────────────
# CONFIGURACIÓN VÍA GOOGLE SHEETS (CSV PÚBLICO)
# ──────────────────────────────────────────────────────────────────────────────
# En Google Sheets: Archivo > Compartir > Publicar en la web > eliges la hoja
# ("Regiones", "Internet", "Menciones" o "Mapa_Temas") > formato CSV > copias
# la URL resultante y la guardas en .streamlit/secrets.toml (o en la config de
# Secrets de Streamlit Cloud) así:
#
# REGIONES_CSV_URL   = "https://docs.google.com/spreadsheets/d/e/2PACX-xxxx/pub?gid=0&single=true&output=csv"
# INTERNET_CSV_URL   = "https://docs.google.com/spreadsheets/d/e/2PACX-xxxx/pub?gid=111&single=true&output=csv"
# MENCIONES_CSV_URL  = "https://docs.google.com/spreadsheets/d/e/2PACX-xxxx/pub?gid=222&single=true&output=csv"
# MAPA_TEMAS_CSV_URL = "https://docs.google.com/spreadsheets/d/e/2PACX-xxxx/pub?gid=333&single=true&output=csv"
#
# Cada hoja debe tener 2 columnas: la primera con el valor original (medio,
# mención, etc.) y la segunda con el valor mapeado (región, medio normalizado,
# mención mapeada o tema final). Se mantiene el mismo orden de columnas que
# usaba el archivo Configuracion.xlsx anterior, con encabezados en la
# primera fila de cada hoja.
REQUIRED_CSV_SECRETS = [
    "REGIONES_CSV_URL",
    "INTERNET_CSV_URL",
    "MENCIONES_CSV_URL",
    "MAPA_TEMAS_CSV_URL",
]

@st.cache_data(ttl=300, show_spinner=False)
def load_config_from_sheets():
    """
    Carga region_map, internet_map, mention_map y final_topic_map desde hojas
    de Google Sheets publicadas como CSV (en vez de Configuracion.xlsx).
    Lanza RuntimeError si faltan URLs en st.secrets o si alguna hoja no puede
    leerse, para que el llamador pueda mostrar un st.error() adecuado.
    """
    missing = [k for k in REQUIRED_CSV_SECRETS if k not in st.secrets]
    if missing:
        raise RuntimeError(
            "Faltan estas claves en Secrets (.streamlit/secrets.toml): "
            + ", ".join(missing)
        )

    try:
        df_regiones = pd.read_csv(st.secrets["REGIONES_CSV_URL"])
        df_internet = pd.read_csv(st.secrets["INTERNET_CSV_URL"])
        df_menciones = pd.read_csv(st.secrets["MENCIONES_CSV_URL"])
        df_mapa_temas = pd.read_csv(st.secrets["MAPA_TEMAS_CSV_URL"])
    except Exception as e:
        raise RuntimeError(f"No se pudo leer alguna hoja de Google Sheets: {e}")

    region_map = pd.Series(
        df_regiones.iloc[:, 1].values,
        index=df_regiones.iloc[:, 0].astype(str).str.lower().str.strip()
    ).to_dict()

    internet_map = pd.Series(
        df_internet.iloc[:, 1].values,
        index=df_internet.iloc[:, 0].astype(str).str.lower().str.strip()
    ).to_dict()

    # Igual que antes: claves normalizadas de forma estricta para evitar
    # fallos por espacios/guiones distintos.
    mention_map = {}
    for _, row in df_menciones.iterrows():
        key = row.iloc[0]
        val = row.iloc[1]
        if pd.notna(key) and pd.notna(val):
            mention_map[normalize_key(str(key))] = str(val).strip()

    final_topic_map = pd.Series(
        df_mapa_temas.iloc[:, 1].values,
        index=df_mapa_temas.iloc[:, 0].astype(str).str.strip()
    ).to_dict()

    return region_map, internet_map, mention_map, final_topic_map


@st.cache_data(ttl=300, show_spinner=False)
def load_voceros_from_sheets():
    """
    Hoja OPCIONAL de voceros (clave VOCEROS_CSV_URL en Secrets): columna A
    Marca (como queda en Menciones - Empresa), columna B nombre del vocero.
    Si no está configurada o falla, devuelve {} y se usan solo los voceros
    fijos de VOCEROS_POR_MARCA.
    """
    url = st.secrets.get("VOCEROS_CSV_URL") if hasattr(st, "secrets") else None
    if not url:
        return {}
    try:
        df_voc = pd.read_csv(url)
    except Exception:
        return {}
    voceros = {}
    for _, row in df_voc.iterrows():
        marca, nombre = row.iloc[0], row.iloc[1] if len(row) > 1 else None
        if pd.notna(marca) and pd.notna(nombre) and str(nombre).strip():
            voceros.setdefault(str(marca).strip(), []).append(str(nombre).strip())
    return voceros

# ──────────────────────────────────────────────────────────────────────────────
# UTILIDADES DE TEXTO Y NÚMEROS
# ──────────────────────────────────────────────────────────────────────────────
def normalize_key(s):
    """
    Normaliza de manera estricta cadenas de texto utilizadas como claves de búsqueda.
    Elimina variaciones de mayúsculas, espacios adicionales (incluyendo non-breaking spaces)
    y estandariza los diferentes tipos de guiones.
    """
    if not isinstance(s, str):
        return ""
    s = html.unescape(s)
    # Reemplazar guiones especiales (en-dash \u2013, em-dash \u2014, etc.) por guion estándar
    s = re.sub(r'[\u2010-\u2015\u2212]', '-', s)
    # Reemplazar múltiples espacios y espacios de no-ruptura (\xa0) por un único espacio común
    s = re.sub(r'\s+', ' ', s)
    return s.lower().strip()


def get_col(df, *names, default=''):
    """
    FIX / ROBUSTEZ: busca una columna del DataFrame probando varios nombres
    candidatos, de forma flexible (ignorando mayúsculas/minúsculas, espacios
    extra, \\xa0, y variaciones de guiones vía normalize_key).

    Esto evita que un encabezado del Excel de entrada con una capitalización,
    un espacio, o un punto distinto (ej. "Empresa rel." vs "Empresa Rel ")
    haga que df.get(...) no encuentre la columna y devuelva silenciosamente
    una serie vacía por defecto (el bug de "Menciones - Empresa" venía de acá).
    """
    normalized_cols = {normalize_key(c): c for c in df.columns}
    for name in names:
        if name in df.columns:
            return df[name]
        key = normalize_key(name)
        if key in normalized_cols:
            return df[normalized_cols[key]]
    return pd.Series([default] * len(df), index=df.index)


def convert_html_entities(text):
    if not isinstance(text, str):
        return text
    # Hasta 3 pasadas por si la entidad viene doblemente codificada
    # ("&amp;#xF3;" -> "&#xF3;" -> "ó").
    for _ in range(3):
        decoded = html.unescape(text)
        if decoded == text:
            break
        text = decoded
    for bad, good in {
        '\u201c': '"', '\u201d': '"', '\u2018': "'", '\u2019': "'",
        'Â': '', 'â': '', '€': '', '™': '', '\x9d': '', '\xa0': ' ',
    }.items():
        text = text.replace(bad, good)
    return text

def clean_text(text):
    if not isinstance(text, str):
        return text
    return convert_html_entities(text).strip()

def clean_title(title):
    if not isinstance(title, str):
        return ""
    return convert_html_entities(title)

def clean_title_for_output(title):
    if not isinstance(title, str):
        return ""
    title = convert_html_entities(title)
    title = title.replace('\n', ' ').replace('\r', ' ')
    # El título NO se recorta: ni en "|" ni en " - " ni en nada similar; el
    # texto tras esos separadores es parte del título (regla del usuario,
    # 2026-10-21). Solo se decodifican entidades y se aplanan saltos de línea.
    return title.strip()

def normalize_title_for_comparison(title):
    if not isinstance(title, str):
        return ""
    cleaned_title = clean_title_for_output(title)
    abbreviations = {'tm': 'transporte masivo'}
    for abbr, full_text in abbreviations.items():
        cleaned_title = re.sub(fr'\b{abbr}\b', full_text, cleaned_title, flags=re.IGNORECASE)
    normalized_title = re.sub(r'\W+', ' ', cleaned_title).lower().strip()
    return normalized_title

def corregir_resumen(text):
    if not isinstance(text, str):
        return text
    text = convert_html_entities(text)
    text = re.sub(r'(<br\s*/?>|\[\.\.\.\]|\s+)', ' ', text).strip()
    m = re.search(r'[A-Z]', text)
    if m:
        text = text[m.start():]
    # El resumen termina en un solo punto, nunca en "..." ni "…" (regla del
    # usuario, 2026-11-09): se quitan puntos suspensivos, puntos y signos
    # sueltos del final (",", ";", ":", "-") y se cierra con ".".
    text = re.sub(r'[\s.…,;:\-–—]+$', '', text)
    if text:
        text += '.'
    return text

def _texto_o_vacio(valor) -> str:
    """Celda como texto; vacía si es None, NaN o los textos 'None' / 'nan'."""
    if valor is None or (isinstance(valor, float) and np.isnan(valor)):
        return ''
    texto = str(valor)
    return '' if texto.strip().lower() in ('none', 'nan') else texto


_RE_HASHTAGS_FINALES = re.compile(r'(?:\s*#\w+)+\s*$')


def resumen_desde_titulo(titulo) -> str:
    """Resumen de respaldo para una nota sin cuerpo: el título sin los hashtags
    del final ("El secreto de la Toyota Sienna 2027 #Novedades #Toyota")."""
    titulo = clean_title_for_output(titulo)
    sin_hashtags = _RE_HASHTAGS_FINALES.sub('', titulo).strip()
    return sin_hashtags or titulo.replace('#', '').strip()


def clean_cuerpo(text):
    if not isinstance(text, str) or not text.strip():
        return text
    text = convert_html_entities(text)
    text = re.sub(r'<br\s*/?>', '\n', text, flags=re.IGNORECASE)
    text = re.sub(r'<[^>]+>', '', text)
    return text.strip()

def preprocess_text_for_topic(text):
    if not isinstance(text, str):
        return ""
    try:
        from nltk.corpus import stopwords
        stop_words = set(stopwords.words('spanish'))
    except Exception:
        stop_words = set([
            'de','la','que','el','en','y','a','los','del','se','las','por',
            'un','para','con','no','una','su','al','lo'
        ])
    tokens = re.findall(r'\b\w+\b', text.lower())
    return " ".join(t for t in tokens if t not in stop_words)

def parse_numeric(val):
    """
    Parsea de forma exacta los valores numéricos sin aproximar. 
    Mantiene la precisión de decimales originales si existen, resolviendo de forma segura 
    los separadores de miles y decimales de diferentes regiones.
    """
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return val
    s = str(val).strip()
    if not s:
        return None

    # Limpieza de caracteres comunes de moneda y espacios
    s = s.replace('$', '').replace(' ', '')

    # Si no tiene puntos ni comas, es un número entero simple
    if '.' not in s and ',' not in s:
        try:
            f = float(s)
            return int(f) if f.is_integer() else f
        except ValueError:
            return None

    # Si contiene tanto puntos como comas
    if ',' in s and '.' in s:
        if s.rfind(',') > s.rfind('.'):
            # Formato latino/europeo: 1.234,56 -> 1234.56
            s = s.replace('.', '').replace(',', '.')
        else:
            # Formato anglosajón: 1,234.56 -> 1234.56
            s = s.replace(',', '')
    elif ',' in s:
        # Solo tiene comas
        if s.count(',') > 1:
            s = s.replace(',', '')
        else:
            # Una sola coma. Ej: "1,234" (miles) o "12,34" (decimal)
            parts = s.split(',')
            if len(parts[-1]) == 3: 
                s = s.replace(',', '')
            else: 
                s = s.replace(',', '.')
    elif '.' in s:
        # Solo tiene puntos
        if s.count('.') > 1:
            s = s.replace('.', '')
        else:
            # Un solo punto. Ej: "1.234" (miles) o "12.34" (decimal)
            parts = s.split('.')
            if len(parts[-1]) == 3: 
                s = s.replace('.', '')
            else:
                pass # Se mantiene el punto decimal estándar

    try:
        f = float(s)
        return int(f) if f.is_integer() else f
    except ValueError:
        return None

# Parámetros de rastreo que no cambian la nota a la que apunta la URL.
_TRACKING_PARAMS = {'fbclid', 'gclid', 'dclid', 'msclkid', 'mc_cid', 'mc_eid',
                    'igshid', 'ref', 'ref_src', 'amp', 'outputtype'}

def normalize_url(url) -> str:
    """Normaliza una URL para comparar si dos enlaces apuntan a la misma nota.

    Conserva el query string: en muchos medios (Joomla `index.php?...&id=32884`,
    `Validar.aspx?n=61836227`) es lo único que distingue una nota de otra.
    Solo se descartan el fragmento (#...), el `www.`, el esquema http/https y
    los parámetros de rastreo (utm_*, fbclid, ...); los demás se ordenan.
    """
    if not isinstance(url, str):
        return ""
    url = url.strip()
    if not url.lower().startswith('http'):
        return ""
    url = url.split('#', 1)[0]
    base, _, query = url.partition('?')
    base = base.lower()
    base = re.sub(r'^https?://(www\.)?', '', base).rstrip('/')
    params = []
    for part in query.split('&'):
        if not part:
            continue
        key = part.split('=', 1)[0].lower()
        if key.startswith('utm_') or key in _TRACKING_PARAMS:
            continue
        params.append(part)
    if params:
        return base + '?' + '&'.join(sorted(params))
    return base

def extract_link_from_cell(cell):
    if cell.hyperlink and cell.hyperlink.target:
        return str(cell.hyperlink.target).strip()
    return cell.value

# ──────────────────────────────────────────────────────────────────────────────
# LECTURA Y NORMALIZACIÓN DEL DOSSIER
# ──────────────────────────────────────────────────────────────────────────────
def read_and_normalize_dossier(wb_sheet, region_map, internet_map):
    headers = [cell.value for cell in wb_sheet[1] if cell.value is not None]
    raw_rows = []

    for row in wb_sheet.iter_rows(min_row=2):
        if all(c.value is None for c in row):
            continue
        row_data = {}
        for i, h in enumerate(headers):
            if i >= len(row):
                row_data[h] = None
                continue
            cell = row[i]
            row_data[h] = extract_link_from_cell(cell)
        raw_rows.append(row_data)

    df = pd.DataFrame(raw_rows)

    # ── Tipo de Medio ──────────────────────────────────────────────────────────
    if 'Tipo de Medio' in df.columns:
        df['Tipo de Medio'] = (
            df['Tipo de Medio'].astype(str).str.lower().str.strip()
            .map(TIPO_MEDIO_MAP)
            .fillna(df['Tipo de Medio'].astype(str).str.strip())
        )
    else:
        df['Tipo de Medio'] = 'Otro'

    is_av       = df['Tipo de Medio'].isin(['Radio', 'Televisión'])
    is_grafica  = df['Tipo de Medio'].isin(['Prensa', 'Internet', 'Revistas'])
    is_internet = df['Tipo de Medio'] == 'Internet'
    is_print    = df['Tipo de Medio'].isin(['Prensa', 'Revistas'])
    is_bcast    = df['Tipo de Medio'].isin(['Radio', 'Televisión'])

    # ── Región ────────────────────────────────────────────────────────
    if 'Medio' in df.columns:
        df['Región'] = (
            df['Medio'].astype(str).str.lower().str.strip()
            .map(region_map)
            .fillna('N/A')
        )
    else:
        df['Medio'] = 'N/A'
        df['Región'] = 'N/A'

    # ── Mapeo internet sobre Medio ─────────────────────────────────────────────
    if 'Medio' in df.columns:
        df.loc[is_internet, 'Medio'] = (
            df.loc[is_internet, 'Medio']
            .astype(str).str.lower().str.strip()
            .map(internet_map)
            .fillna(df.loc[is_internet, 'Medio'])
        )

    # ── Campos de identidad / texto ────────────────────────────────────────────
    df['ID Noticia']         = df.get('NoticiaId', df.get('ID Noticia', pd.Series(dtype=str)))
    df['Fecha']              = pd.to_datetime(df.get('Fecha', pd.Series(dtype=str)), dayfirst=True, errors='coerce').dt.normalize()
    df['Hora']               = df.get('Hora', pd.Series(dtype=str))
    df['Sección - Programa'] = df.get('Sección - Programa', pd.Series(dtype=str)).astype(str).apply(clean_text)

    titulo_col = 'Título' if 'Título' in df.columns else 'Titulo'
    df['Título'] = df.get(titulo_col, pd.Series(dtype=str)).astype(str).apply(clean_title)

    df['Autor - Conductor']       = df.get('Autor - Conductor', pd.Series(dtype=str)).astype(str).apply(clean_text)
    df['Nro. Pagina']             = df.get('Nro. Pagina', pd.Series(dtype=str))

    dim_col = 'Dimensioncm2' if 'Dimensioncm2' in df.columns else 'Dimensión'
    df['Dimensión']               = df.get(dim_col, pd.Series(dtype=str))
    df['Duración - Nro. Caracteres'] = df.get('Duración - Nro. Caracteres', pd.Series(dtype=str))

    # ── Dimensión ↔ Duración para AV ──────────────────────────────────────────
    df.loc[is_av, 'Dimensión']                 = df.loc[is_av, 'Duración - Nro. Caracteres']
    df.loc[is_av, 'Duración - Nro. Caracteres'] = 0

    # ── CPE ────────────────────────────────────────────────────────────────────
    # FIX: búsqueda flexible de columna (antes df.get exacto podía fallar por
    # diferencias de mayúsculas/espacios en el encabezado de origen)
    cpe_av      = get_col(df, 'CPE', default=np.nan)
    cpe_grafica = get_col(df, 'Valor de Nota', default=np.nan)
    df['CPE']   = np.where(is_av, cpe_av, np.where(is_grafica, cpe_grafica, np.nan))

    df['Tier']     = df.get('Tier',     pd.Series(dtype=str))
    df['Audiencia'] = df.get('Audiencia', pd.Series(dtype=str))
    df['Tono']     = ''
    df['Tema']     = ''
    df['Temas Generales - Tema'] = ''

    # ── Resumen ────────────────────────────────────────────────────────────────
    cuerpo_col = 'CuerpoEs' if 'CuerpoEs' in df.columns else 'Resumen - Aclaracion'
    cuerpo_cleaned = df.get(cuerpo_col, pd.Series([''] * len(df))).apply(_texto_o_vacio).apply(clean_cuerpo)
    # Ninguna nota queda sin resumen (regla del usuario, 2026-12-14: la
    # 62496850, un video de MSN, venía sin CuerpoEs ni resumen). Si CuerpoEs
    # está vacío se usa el Resumen - Aclaracion de origen y, si tampoco hay,
    # el título sin hashtags.
    if cuerpo_col != 'Resumen - Aclaracion' and 'Resumen - Aclaracion' in df.columns:
        resumen_origen = df['Resumen - Aclaracion'].apply(_texto_o_vacio).apply(clean_cuerpo)
        cuerpo_cleaned = cuerpo_cleaned.where(cuerpo_cleaned.str.strip() != '', resumen_origen)
    cuerpo_cleaned = cuerpo_cleaned.where(cuerpo_cleaned.str.strip() != '', df['Título'].apply(resumen_desde_titulo))
    df['Resumen - Aclaracion'] = cuerpo_cleaned.apply(corregir_resumen)
    # Texto completo, para armar luego el extracto de cada marca (ver
    # aplicar_extracto_marca). No sale en el Excel.
    df[COL_CUERPO] = cuerpo_cleaned

    # ── Links ──────────────────────────────────────────────────────────────────
    # Fuente para "Link Nota":
    #   - Medios AV (AM/FM/Aire/Cable/Radio/Televisión) -> columna "URL Nota AV"
    #     (o "Link Nota AV"), reemplazando el dominio .com.ar por .com.co
    #   - Medios gráficos (Internet/Prensa/Revistas, es decir Diario/Online/Revista)
    #     -> columna "URL (Streaming - Imagen)"
    #
    # Fuente para "Link (Streaming - Imagen)" (solo aplica a Internet/Online):
    #   - columna "Link Nota" del archivo de entrada, que ya trae el hipervínculo
    #     incrustado en la celda (extract_link_from_cell ya extrajo la URL real).
    #
    # FIX PRINCIPAL: antes se leía por error de una columna "URL Nota" que no es
    # la fuente correcta; el dato real está en la columna de entrada "Link Nota".
    url_nota_av    = get_col(df, 'URL Nota AV', 'Link Nota AV', default='')
    url_streaming  = get_col(df, 'URL (Streaming - Imagen)', default='')
    url_nota_raw   = get_col(df, 'Link Nota', default='')  # FIX: era 'URL Nota'

    link_nota_final    = []
    link_stream_final  = []

    for val_av, val_str, val_url_nota, av_row, int_row, print_row, bcast_row in zip(
        url_nota_av, url_streaming, url_nota_raw, is_av, is_internet, is_print, is_bcast
    ):
        raw_val_av = str(val_av).strip() if pd.notna(val_av) else ""
        raw_val_str = str(val_str).strip() if pd.notna(val_str) else ""
        raw_val_url_nota = str(val_url_nota).strip() if pd.notna(val_url_nota) else ""

        # Link Nota
        if av_row:
            # Reemplazar dominio .com.ar por .com.co para medios audiovisuales (Radio/Televisión)
            if raw_val_av and "news.globalnews.com.ar" in raw_val_av:
                raw_val_av = raw_val_av.replace("news.globalnews.com.ar", "news.globalnews.com.co")
            link_nota_final.append(raw_val_av if raw_val_av else None)
        else:
            link_nota_final.append(raw_val_str if raw_val_str else None)

        # Link (Streaming - Imagen) — solo Internet
        if int_row:
            link_stream_final.append(raw_val_url_nota if raw_val_url_nota else None)
        else:
            link_stream_final.append(None)

    df['Link Nota']                = link_nota_final
    df['Link (Streaming - Imagen)'] = link_stream_final

    # ── Menciones ──────────────────────────────────────────────────────────────
    # FIX: uso de get_col (búsqueda flexible de encabezado) en lugar de df.get
    # exacto, para que "Empresa rel." se encuentre aunque el encabezado real
    # tenga mayúsculas, un espacio extra, o un punto distinto.
    menciones_av      = get_col(df, 'Menciones - Empresa', default='').fillna('').astype(str).apply(clean_text)
    menciones_grafica = get_col(df, 'Empresa rel.', 'Empresa Rel.', 'Empresa Relacionada', default='').fillna('').astype(str).apply(clean_text)
    df['Menciones - Empresa'] = np.where(is_av, menciones_av, np.where(is_grafica, menciones_grafica, menciones_av))

    return df

# ──────────────────────────────────────────────────────────────────────────────
# EXPANSIÓN POR ; EN MENCIONES
# ──────────────────────────────────────────────────────────────────────────────
def expand_menciones(df):
    rows_expanded = []
    for _, row in df.iterrows():
        menciones = [m.strip() for m in str(row['Menciones - Empresa']).split(';') if m.strip()]
        if not menciones:
            d = row.to_dict()
            d['Menciones - Empresa'] = ''
            rows_expanded.append(d)
        else:
            for m in menciones:
                d = row.to_dict()
                d['Menciones - Empresa'] = m
                rows_expanded.append(d)
    return pd.DataFrame(rows_expanded).reset_index(drop=True)

# ──────────────────────────────────────────────────────────────────────────────
# MAPEO DE MENCIONES
# ──────────────────────────────────────────────────────────────────────────────
# La plataforma etiqueta las menciones corregidas de una marca con el sufijo
# " - Corrección" (p. ej. "JMC - Corrección", "Chevrolet - Corrección",
# "BYD - Corrección"); la marca real es el texto anterior al sufijo.
# Excepción del usuario (2026-10-26, dossier origen): "General Motors -
# Corrección" NO es una marca distinta de Chevrolet, es la misma marca, así
# que tanto esa mención como "Chevrolet - Corrección" quedan como Chevrolet.
# Sin esta unificación, are_duplicates() las rechaza en su primera
# comparación (Menciones - Empresa distinta) y la misma noticia contaría dos
# veces.
# Marcas agregadas por el usuario (2026-10-30): menciones de la forma
# "<marca> - Nissan" que quedan como la marca sola (p. ej. "Geely - Nissan"
# -> "Geely"). Son entradas explícitas, no un sufijo genérico: cualquier otra
# marca con ese patrón que aparezca después hay que agregarla aquí.
# Metrokia (2026-10-30) es alias de Kia: tanto "Metrokia" como
# "Metrokia - Nissan" quedan como Kia.
_RE_SUFIJO_CORRECCION = re.compile(r'\s*-\s*correcci[oó]n\s*$', re.IGNORECASE)
_ALIAS_MARCA = {
    # Clave normalizada (ver normalize_key) -> marca final.
    'general motors': 'Chevrolet',
    # "JMC - General" es JMC (regla del 2026-11-30).
    'jmc - general': 'JMC',
    'geely - nissan': 'Geely',
    'kia - nissan': 'Kia',
    'metrokia': 'Kia',
    'metrokia - nissan': 'Kia',
    'jetour - nissan': 'Jetour',
    'volvo - nissan': 'Volvo',
    'avatr - nissan': 'AVATR',
    'zeekr - nissan': 'Zeekr',
    'changan - nissan': 'Changan',
    'deepal - nissan': 'Deepal',
    'xpeng - nissan': 'Xpeng',
    'farizon - nissan': 'Farizon',
    'icaur - nissan': 'iCAUR',
}


def quitar_sufijo_correccion(mencion):
    """Quita el sufijo ' - Corrección' de una mención, si lo trae."""
    return _RE_SUFIJO_CORRECCION.sub('', str(mencion).strip()).strip()


def apply_mention_map(df, mention_map):
    """
    Aplica el mapeo a la columna Menciones - Empresa de manera flexible,
    evaluando la versión normalizada del texto para evitar fallos por espacios o guiones.

    Si la mención no está en el mapa y trae el sufijo " - Corrección", se
    devuelve la marca sin el sufijo (p. ej. "JMC - Corrección" -> "JMC"),
    para que ninguna marca quede con la etiqueta de la plataforma.
    Después de eso se aplica _ALIAS_MARCA, así "General Motors" (con o sin
    sufijo, venga o no del mapa de Sheets) termina como "Chevrolet", y las
    menciones "<marca> - Nissan" de _ALIAS_MARCA terminan como la marca sola
    (p. ej. "Geely - Nissan" -> "Geely"). El mapa de Sheets sigue mandando
    primero: si trae una fila para la mención, esa es la candidata que luego
    pasa por _ALIAS_MARCA.
    """
    if 'Menciones - Empresa' in df.columns:
        def _mapear(x):
            if pd.isna(x) or str(x).strip() == '':
                return x
            original = str(x).strip()
            mapeada = mention_map.get(normalize_key(original))
            candidata = mapeada if mapeada is not None else quitar_sufijo_correccion(original)
            return _ALIAS_MARCA.get(normalize_key(candidata), candidata)

        df['Menciones - Empresa'] = df['Menciones - Empresa'].apply(_mapear)
    return df

def aplicar_extracto_marca(df, voceros_extra=None):
    """Resumen - Aclaracion = las frases de CuerpoEs que nombran la marca de la
    fila (Menciones - Empresa), con la frase anterior y la siguiente. Va después
    de expand_menciones y apply_mention_map: cada fila ya tiene una sola marca.
    Ese extracto es lo que ven el modelo PKL y las reglas. Ver extracto_marca."""
    if COL_CUERPO not in df.columns or 'Menciones - Empresa' not in df.columns:
        return df
    df = df.copy()
    voceros = preparar_voceros(voceros_extra)
    df['Resumen - Aclaracion'] = [
        corregir_resumen(extracto_marca(cuerpo, marca, voceros)) if isinstance(cuerpo, str) and cuerpo.strip() else resumen
        for cuerpo, marca, resumen in zip(df[COL_CUERPO], df['Menciones - Empresa'], df['Resumen - Aclaracion'])
    ]
    return df

# ──────────────────────────────────────────────────────────────────────────────
# DETECCIÓN DE DUPLICADOS (CON RASTREO DE ID ORIGINAL)
# ──────────────────────────────────────────────────────────────────────────────
def calculate_title_quality_score(title: str) -> int:
    if not isinstance(title, str):
        return -999
    score = 100
    score -= len(re.findall(r'&[#\w]+;', title)) * 10
    score -= title.count('??') * 5
    score -= title.count('\x9d') * 5
    if len(title) > 250: score -= 5
    if len(title) < 15:  score -= 20
    if '\n' in title:    score -= 15
    if '|' in title:     score -= 5
    return int(score)

def are_duplicates(row1: pd.Series, row2: pd.Series, title_similarity_threshold=0.93, date_proximity_days=1) -> bool:
    menc1 = str(row1.get('Menciones - Empresa', '')).strip().lower()
    menc2 = str(row2.get('Menciones - Empresa', '')).strip().lower()
    if menc1 != menc2:
        return False

    medio1 = str(row1.get('Medio', '')).strip().lower()
    medio2 = str(row2.get('Medio', '')).strip().lower()
    if medio1 != medio2:
        return False

    tipo1 = str(row1.get('Tipo de Medio', '')).strip()
    tipo2 = str(row2.get('Tipo de Medio', '')).strip()
    if tipo1 != tipo2:
        return False

    # El enlace incrustado en "Link (Streaming - Imagen)" manda: con la misma
    # mención y el mismo medio, enlace distinto => notas distintas (aunque el
    # título se parezca) y enlace igual => duplicada (aunque el título cambie).
    url_col = 'Link (Streaming - Imagen)'
    url1 = normalize_url(row1.get(url_col, ''))
    url2 = normalize_url(row2.get(url_col, ''))
    if url1 and url2:
        return url1 == url2

    fecha1 = row1.get('Fecha')
    fecha2 = row2.get('Fecha')
    if pd.isna(fecha1) or pd.isna(fecha2):
        return False

    t1 = pd.to_datetime(fecha1)
    t2 = pd.to_datetime(fecha2)

    if tipo1 == 'Internet':
        if abs((t1 - t2).days) > date_proximity_days:
            return False
    else:
        if t1.date() != t2.date():
            return False

    if tipo1 in ['Radio', 'Televisión']:
        hora1 = str(row1.get('Hora', '')).strip()
        hora2 = str(row2.get('Hora', '')).strip()
        if hora1 and hora2 and hora1 != hora2:
            return False

    if tipo1 == 'Internet':
        link_nota_1 = normalize_url(row1.get('Link Nota', ''))
        link_nota_2 = normalize_url(row2.get('Link Nota', ''))
        if link_nota_1 and link_nota_2 and link_nota_1 == link_nota_2:
            return True

    titulo1 = normalize_title_for_comparison(row1.get('Título', ''))
    titulo2 = normalize_title_for_comparison(row2.get('Título', ''))

    if not titulo1 or not titulo2:
        return False

    if titulo1 == titulo2:
        return True

    if len(titulo1) > 15 and len(titulo2) > 15:
        if titulo1 in titulo2 or titulo2 in titulo1:
            return True

    similarity = SequenceMatcher(None, titulo1, titulo2).ratio()
    if similarity >= title_similarity_threshold:
        return True

    return False

def detect_duplicates(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy().reset_index(drop=True)
    df['original_index'] = df.index
    df['title_quality']  = df['Título'].apply(calculate_title_quality_score)

    df.sort_values(
        by=['title_quality', 'Fecha', 'original_index'],
        ascending=[False, True, True],
        inplace=True,
        na_position='last'
    )

    duplicate_indices = set()
    duplicate_to_original_id = {}
    grouping_keys     = ['Medio', 'Menciones - Empresa']

    for _, group in df.groupby(grouping_keys, dropna=False):
        if len(group) < 2:
            continue

        group_rows = group.to_dict('records')

        for i in range(len(group_rows)):
            current = group_rows[i]
            current_orig_idx = current['original_index']
            if current_orig_idx in duplicate_indices:
                continue

            for j in range(i + 1, len(group_rows)):
                compare = group_rows[j]
                compare_orig_idx = compare['original_index']
                if compare_orig_idx in duplicate_indices:
                    continue

                if are_duplicates(pd.Series(current), pd.Series(compare), title_similarity_threshold=SIMILARITY_THRESHOLD_TITULOS):
                    duplicate_indices.add(compare_orig_idx)
                    # Registra el ID Noticia del registro original retenido
                    duplicate_to_original_id[compare_orig_idx] = current.get('ID Noticia')

    df['is_duplicate'] = df['original_index'].isin(duplicate_indices)

    # Asigna el ID del registro retenido únicamente para las duplicadas
    df['ID Original Retenido'] = df['original_index'].map(duplicate_to_original_id)

    df.sort_values('original_index', inplace=True)
    df.drop(columns=['original_index', 'title_quality'], inplace=True)
    return df.reset_index(drop=True)

# ──────────────────────────────────────────────────────────────────────────────
# CLASIFICACIÓN PKL (Tono + Tema)
# ──────────────────────────────────────────────────────────────────────────────
LABEL_MAP_TONO = {1: 'Positivo', 0: 'Neutro', -1: 'Negativo',
                  '1': 'Positivo', '0': 'Neutro', '-1': 'Negativo'}

def segunda_opcion_tema(topic_pipeline, textos):
    """Tema que el modelo daría si no pudiera elegir Proyecciones - Balances.

    Proyecciones - Balances solo vale con vocero de la marca (ver
    aplicar_reglas_tono_tema); cuando el modelo lo predice y no hay vocero, la
    nota toma este tema. Usa decision_function (LinearSVC) o predict_proba.
    """
    textos = pd.Series(textos)
    respaldo = pd.Series(['Mención'] * len(textos), index=textos.index)
    if textos.empty:
        return respaldo
    try:
        if hasattr(topic_pipeline, 'decision_function'):
            puntajes = np.asarray(topic_pipeline.decision_function(textos))
        else:
            puntajes = np.asarray(topic_pipeline.predict_proba(textos))
        clases = np.asarray(topic_pipeline.classes_)
    except Exception:
        return respaldo
    if puntajes.ndim != 2 or puntajes.shape[1] != len(clases):
        return respaldo
    validas = ~np.isin(clases, list(SUBTEMAS_PROYECCIONES))
    if not validas.any():
        return respaldo
    puntajes = np.where(validas, puntajes, -np.inf)
    return pd.Series(clases[puntajes.argmax(axis=1)], index=textos.index)


def classify_with_pkl(df, sentiment_pipeline, topic_pipeline, final_topic_map, progress_bar):
    df = df.copy()
    mask_unique = ~df['is_duplicate']
    df_valid = df[mask_unique].copy()

    if df_valid.empty:
        df['Tono'] = ''
        df['Temas Generales - Tema'] = ''
        df['Tema'] = ''
        return df

    df_valid['_texto_ia'] = (
        df_valid['Título'].fillna('') + ' ' + df_valid['Resumen - Aclaracion'].fillna('')
    )

    progress_bar.progress(60, text="Paso 5 / 7 — Clasificando tono con modelo PKL...")
    preds_sent = sentiment_pipeline.predict(df_valid['_texto_ia'])
    df_valid['Tono'] = [LABEL_MAP_TONO.get(p, str(p).title()) for p in preds_sent]

    progress_bar.progress(72, text="Paso 6 / 7 — Clasificando temas con modelo PKL...")
    df_valid['_resumen_procesado'] = df_valid['_texto_ia'].apply(preprocess_text_for_topic)
    df_valid['Temas Generales - Tema'] = topic_pipeline.predict(df_valid['_resumen_procesado'])
    df_valid[COL_SUBTEMA_ALTERNATIVO] = segunda_opcion_tema(topic_pipeline, df_valid['_resumen_procesado'])

    df_valid['_titulo_norm'] = df_valid['Título'].apply(normalize_title_for_comparison)
    for col in ('Temas Generales - Tema', COL_SUBTEMA_ALTERNATIVO):
        df_valid[col] = df_valid.groupby('_titulo_norm')[col].transform(
            lambda x: x.mode()[0] if not x.mode().empty else x
        )

    df_valid['Tema'] = (
        df_valid['Temas Generales - Tema'].astype(str).str.strip()
        .map(final_topic_map)
        .fillna('Indefinido')
    )

    df_valid.drop(columns=['_texto_ia', '_resumen_procesado', '_titulo_norm'], inplace=True)

    df[COL_SUBTEMA_ALTERNATIVO] = ''
    df.update(df_valid[['Tono', 'Temas Generales - Tema', 'Tema', COL_SUBTEMA_ALTERNATIVO]])

    mask_dup = df['is_duplicate']
    if mask_dup.any():
        df.loc[mask_dup, 'Tono']                    = 'Duplicada'
        df.loc[mask_dup, 'Temas Generales - Tema']  = '-'
        df.loc[mask_dup, 'Tema']                    = '-'

    return df

# ──────────────────────────────────────────────────────────────────────────────
# REGLAS DE NEGOCIO SOBRE TONO / TEMA (después del PKL)
# ──────────────────────────────────────────────────────────────────────────────
# Reglas del usuario (2026-11-18). Se aplican solo a las notas no duplicadas y
# reemplazan lo que dio el modelo PKL. Orden de prioridad:
#   0. Menciones - Empresa Kia y la nota nombra el "Kia Center" (arena de
#      Orlando) -> Tono "No aplica", Tema "Kia Center", Subtema "-".
#   0a. Vocero de la marca de la fila que participa en la nota (habla o
#      aparece con su cargo, ver vocero_participa) -> Proyecciones - Balances,
#      aunque la nota hable de un sorteo, accidente o delito: sí aplica (regla
#      del 2026-12-20). Un programa propio de la marca ("Ford Academy")
#      también hace que aplique. Juan Carlos López va antes (regla 3).
#   0b. Calificación alta de seguridad (Latin/Euro NCAP, IIHS: 4-5 estrellas)
#        -> Tono "Positivo", Tema "Human", Subtema "Premios y Reconocimientos".
#   1. Accidente (de tránsito, choque, volcamiento, atropello, incendio,
#      emergencia natural...) -> Tono "No aplica", Tema "Accidentes", Subtema "-".
#   2. Robo / hurto / atentado / agresión / delito
#        -> Tono "No aplica", Tema "Orden público", Subtema "-".
#   2b. Sorteo / lotería / concurso (Baloto, rifas...)
#        -> Tono "No aplica", Tema "Sorteos", Subtema "-".
#   3. Nota que menciona a Juan Carlos López:
#        - Menciones - Empresa Nissan o Chery -> Tono "No aplica",
#          Tema "Juan Carlos López", Subtema "-".
#        - AVATR, Changan o Deepal -> Tono "Positivo", Tema "Indefinido",
#          Subtema "Proyecciones - Balances".
#   4. Menciones - Empresa Chery y el Resumen - Aclaracion no nombra a Chery
#      (regla del 2026-11-22) -> Tono "No aplica", Tema "Changan/Deepal",
#      Subtema "-". Ver chery_sin_mencion().
#   4b. Menciones - Empresa Nissan, el resumen no dice Nissan y sí nombra a
#      José Clopatofsky, New Holland, Grupo Vardí o "sedán" -> Tono "No
#      aplica", Tema según el caso, Subtema "-". Ver tema_nissan_sin_mencion().
#   5. Vocero de la marca de la fila (Menciones - Empresa) en Título o
#      Resumen: una PERSONA de la marca (CEO, presidente, gerente, director,
#      vocero; "representante", "jefe", "líder" y los plurales solo con nombre)
#        -> Subtema "Proyecciones - Balances" y su Tema según Mapa_Temas
#           (Indefinido); el Tono del PKL se conserva. Ver detecta_vocero().
#   0c. La mención no es de la marca: MG como miligramos o Mayor General,
#      "volvó" (errata de volvió) por Volvo, Nikola Tesla -> No aplica / el caso / -.
#      Ver tema_no_es_la_marca.
#   1b. Si la marca solo sale en contenido relacionado ("Lea también"), no se
#      aplican Accidentes ni Orden público: el hecho es de la otra noticia.
#   5b. Nissan en radio que el modelo manda a Deportes / Mención / Influencers
#      -> Positivo / Activaciones locales de marca.
#   7. Comparación entre marcas en el título o el resumen ("Hyundai Ioniq 5
#      supera a Nissan Ariya") -> solo el Tono: Positivo para la que gana,
#      Neutro para la que pierde. Ver tono_comparacion.
#   6. El modelo PKL predijo "Proyecciones - Balances" pero no hay vocero de
#      la marca (regla del 2026-11-22: "Autofinanciera... según su
#      vicepresidente" no es Proyecciones de Chevrolet)
#        -> Subtema = segunda opción del modelo (segunda_opcion_tema) y su Tema
#           según Mapa_Temas; el Tono se conserva.
# Accidentes y delitos se detectan por palabras clave, sin tildes ni
# mayúsculas. Hay palabras "fuertes" (accidente, choque, volcamiento,
# robo, hurto...) y "de apoyo" (murió, heridos, capturado...):
#   - Título: basta una palabra fuerte.
#   - Resumen: accidente con 2 palabras fuertes distintas (3 señales en total);
#     orden público con 4 fuertes (6 en total). Ver es_accidente / es_delito.
# Accidentes incluye las emergencias naturales que dañan vehículos
# (desbordamientos, deslizamientos, "vehículos inundados") y los siniestros
# graves aunque no digan "vial" (2026-11-22).
# Antes de buscar se quitan frases de producto que no son noticias de un
# accidente o un delito ("pruebas de choque", "evitar accidentes",
# "alerta de colisión", "protección ante un accidente", "sistema antirrobo"...).
SUBTEMA_COL = 'Temas Generales - Tema'
SUBTEMAS_PROYECCIONES = {'Proyecciones - Balances', 'Proyecciones -Balances'}
# Columna interna (no sale en el Excel): segunda opción del modelo de temas.
COL_SUBTEMA_ALTERNATIVO = '_subtema_alternativo'

_ACCIDENTE_FUERTES = [
    r'accidentes?', r'siniestros? vial(?:es)?', r'choques?', r'choco',
    r'chocaron', r'colisiono', r'colisionaron', r'volcamientos?', r'se volco', r'volco',
    r'atropell\w*', r'arrollad[oa]s?', r'arrollo', r'se estrell\w*', r'estrello',
    r'(?:rodo|cayo|cayeron|rodaron) (?:a|por) un (?:abismo|precipicio)', r'tragedia vial',
    r'piques? ilegal(?:es)?',
    # Verbos que faltaban (base Competencia, 14 dic. 2026: "murió tras perder
    # el control y estrellar el vehículo Tesla"; "terminó chocando contra un muro").
    r'estrell(?:ar|arse|aron|ado|ada|ados|adas|andose)', r'choc(?:ar|ando|ado|ada)',
    r'(?:fuerte|grave|aparatoso|violento|tragico|terrible) (?:choque|colision)',
    r'perdi\w* el control (?:del|de su|de la) (?:vehiculo|carro|automovil|camioneta|moto|motocicleta|bus|camion|tesla)',
    # Siniestros sin la palabra "vial" (base Competencia, 22 nov. 2026: "un
    # motociclista sufrió un grave siniestro... invadiera el carril").
    r'(?:grave|aparatoso|tragico|fatal|terrible|fuerte) siniestro|sufri\w* un siniestro',
    r'invadi\w* (?:el |su |otro |un )?carril', r'(?:envuelt|consumid)[oa]s? (?:en|por las) llamas',
    # Emergencias naturales que afectan vehículos (inundación de la quebrada
    # La Presidenta en El Poblado, misma base). "Inundación" sola no basta: hay
    # notas de consejos ("cómo saber si un usado estuvo inundado").
    r'desbordamientos?', r'se desbordo', r'avalanchas? de (?:lodo|tierra|piedras|agua)', r'deslizamientos? de tierra',
    r'emergencia invernal', r'ola invernal', r'creciente subita', r'vendavales?',
    r'tras (?:las |los |la |el |fuertes )?(?:inundaciones|granizadas?)',
    r'(?:reportaron|quedaron|resultaron|terminaron|fueron) (?:\w+ ){0,2}(?:inundad|arrastrad|sepultad)\w*',
    # Incendios (regla del 2026-11-22: van a Accidentes, no a Orden público).
    r'incendios?', r'se incendi\w*', r'incendiad[oa]s?', r'conflagracion', r'calcinad[oa]s?',
    r'(?:quedo|quedaron|termino|terminaron|ardio|ardieron) en llamas',
    # Hundimientos y socavones (regla del 2026-11-30: van a Accidentes).
    # "Hundimiento" solo cuenta si es del terreno o la vía, para no tomar
    # "hundimiento de las ventas" o "del mercado".
    r'socavon(?:es)?',
    r'hundimientos? (?:de|del|en) (?:la |el |una |un )?(?:banca|via|calzada|terreno|tierra|carretera|pavimento|suelo|puente|vehiculo|carro|bus|camion)',
    r'se hundi\w* (?:la |el |una |un )?(?:banca|via|calzada|terreno|tierra|carretera|pavimento|suelo|puente|vehiculo|carro|bus|camion)',
]
_ACCIDENTE_APOYO = [
    r'perdio la vida', r'perdieron la vida', r'(?:resulto|resultaron|quedo|quedaron) herid[oa]s?',
    r'herid[oa]s?', r'murio', r'murieron', r'muert[oa]s?', r'fallecid[oa]s?', r'transito',
    r'via\b', r'carretera', r'motociclistas?', r'peaton(?:es)?', r'conductor(?:a|es)?',
    r'accidentad[oa]s?', r'fallece', r'fallecio',
    r'en llamas', r'bomberos', r'inundaci\w*', r'inundad[oa]s?', r'lluvias?',
    r'quebradas?', r'damnificad[oa]s?', r'afectaciones', r'danos materiales', r'emergencias?',
    r'precipitaciones', r'hundimientos?', r'se hundio',
]
_DELITO_FUERTES = [
    r'robos?', r'roban', r'robaron', r'robar', r'robaba', r'robando', r'hurtar', r'hurtaba', r'hurtando', r'robad[oa]s?', r'hurtos?', r'hurtad[oa]s?', r'hurtaron',
    r'delitos?', r'delincuen\w*', r'ladron(?:es)?', r'atracos?', r'atracad\w*', r'asaltos?',
    r'asaltaron', r'fleteo', r'extorsion\w*', r'secuestr\w*', r'homicidios?', r'sicari\w*',
    r'bandas? (?:criminal(?:es)?|delincuencial(?:es)?)', r'receptacion', r'contrabando',
    r'estafas?', r'estafador\w*',
    # Orden público en sentido amplio (base revisada de noviembre de 2026):
    r'desaparecid[oa]s?', r'desaparicion(?:es)?', r'atentados?', r'asesinat\w*', r'asesin[oa]s?',
    r'balead[oa]s?', r'balacera', r'sin vida', r'tras las rejas', r'ataque armado',
    r'(?:hombres|sujetos|grupos?|delincuentes) armad[oa]s', r'gaula', r'masacre', r'amenazas? de muerte', r'capturad[oa]s?', r'capturaron',
    # Agresiones y riñas (regla del 2026-12-14: "Investigan brutal agresión
    # contra motociclista tras incidente de tránsito" es Orden público).
    r'crimen(?:es)?', r'le dispar(?:o|aron)', r'disparos', r'punalad\w*',
    # Base revisada del 7 al 13 dic. 2026: "Joven atacado con un destornillador",
    # "Falsa alarma por sospecha de carro bomba".
    r'atacad[oa]s? (?:con|a) (?:un |una )?(?:arma|cuchillo|machete|destornillador|navaja|piedra|palo|bate|bala|tiros|golpes)',
    r'carros? bombas?', r'artefactos? explosivos?',
    r'agresion(?:es)?', r'agredid[oa]s?', r'agredi(?:o|eron)', r'golpizas?', r'rinas?',
    r'apunalad[oa]s?', r'acuchillad[oa]s?', r'brutal ataque',
]
_DELITO_APOYO = [
    r'captura', r'desmantel\w*', r'policia', r'fiscalia', r'carcel', r'prision',
    r'incaut\w*', r'denuncia\w*', r'autopartes', r'judicializ\w*', r'recompensa',
    r'victimas?', r'liberacion',
]
_FRASES_NEUTRAS = [
    r'pruebas? de (?:choque|impacto|colision)', r'crash ?tests?', r'latin ?ncap', r'euro ?ncap',
    r'(?:evitar|evita|evitan|prevenir|previene|previenen|reducir|reduce|reducen|mitigar|mitiga|prevencion de|riesgo de)'
    r' (?:los |las |un |una )?(?:accidentes?|choques?|colisiones?)',
    r'(?:alerta|aviso|advertencia|frenado|asistente|sistema|mitigacion) (?:de|ante|contra)'
    r' (?:\w+ ){0,2}(?:colision\w*|choques?|impactos?)',
    r'antirrobo', r'contra robos?', r'seguro contra \w+',
    # Recalls y equipos: "riesgo de incendio", "sistema contra incendios".
    r'(?:riesgos?|peligro|prevencion|prevenir|evitar|extintor\w*|extincion|sistemas?|resistencia|propagacion)'
    r' (?:de|del|contra|al|a) (?:un |los |las )?(?:posibles? )?(?:incendios?|fuego)',
    r'contra (?:incendios?|el fuego)',
    # Pruebas y argumentos de seguridad: "protección ante un accidente de gran impacto".
    r'(?:ante|en caso de|frente a|para) (?:un |una )?(?:posible |eventual )?(?:accidentes?|choques?|colision\w*|impactos?)',
]
_RE = lambda ps: [re.compile(r'\b' + p + r'\b') for p in ps]
_RE_ACC_F, _RE_ACC_A = _RE(_ACCIDENTE_FUERTES), _RE(_ACCIDENTE_APOYO)
_RE_DEL_F, _RE_DEL_A = _RE(_DELITO_FUERTES), _RE(_DELITO_APOYO)
_RE_NEUTRAS = re.compile(r'\b(?:' + '|'.join(_FRASES_NEUTRAS) + r')\b')
_RE_JUAN_CARLOS_LOPEZ = re.compile(r'\bjuan carlos lopez\b')

# Sorteos, loterías y concursos (regla del 2026-11-22) -> No aplica / Sorteos / -.
# Mismo esquema: en el título basta una palabra fuerte; en el resumen, 2
# fuertes distintas y 3 señales en total.
_SORTEO_FUERTES = [
    r'baloto', r'miloto', r'colorloto', r'loterias?', r'sorte(?:o|os|a|an|ara|aran|aron|ando)',
    r'rifas?', r'rifara', r'rifaran', r'rifo', r'concursos?', r'premio mayor', r'super astro',
    r'acumulado del \w+', r'raspa y gana', r'(?:boleta|boleto|billete) ganador\w*',
]
_SORTEO_APOYO = [
    r'ganador(?:a|es|as)?', r'acumulado', r'premios?', r'boletas?', r'boletos?', r'participantes?',
    r'participa\w*', r'inscri\w*', r'resultados?', r'numeros?', r'millones', r'chance',
]
_RE_SORT_F, _RE_SORT_A = _RE(_SORTEO_FUERTES), _RE(_SORTEO_APOYO)
TEMA_SORTEOS = 'Sorteos'


def es_sorteo(titulo, resumen) -> bool:
    return _es_tema(titulo, resumen, _RE_SORT_F, _RE_SORT_A, min_fuertes=2, min_total=3)


# Kia Center: arena de Orlando; la nota no es de la marca (regla del 2026-11-22).
_RE_KIA_CENTER = re.compile(r'\bkia (?:center|centre)\b')
TEMA_KIA_CENTER = 'Kia Center'


def menciona_kia_center(*textos) -> bool:
    return any(_RE_KIA_CENTER.search(_texto_plano(t)) for t in textos)


# Calificaciones de seguridad (regla del 2026-12-14: "Euro NCAP calificó con
# 5 estrellas de seguridad a 12 vehículos" no es Accidentes): Latin/Euro NCAP,
# IIHS... con 4 o 5 estrellas o máxima nota -> Positivo / Human / Premios y
# Reconocimientos. Una nota de 0 a 3 estrellas no entra aquí.
SUBTEMA_PREMIOS = 'Premios y Reconocimientos'
_RE_ENTE_SEGURIDAD = re.compile(r'\b(?:(?:latin|euro|asean|china|global|bharat|a|k|j)? ?ncap|iihs|top safety pick)\b')
_RE_NOTA_ALTA = re.compile(
    r'\b(?:(?:5|cinco|4|cuatro) estrellas|(?:maxima|mejor|perfecta) (?:calificacion|puntuacion|nota)'
    r'|top safety pick)\b')


def es_premio_seguridad(titulo, resumen) -> bool:
    texto = _texto_plano(titulo) + ' . ' + _texto_plano(resumen)
    return bool(_RE_ENTE_SEGURIDAD.search(texto) and _RE_NOTA_ALTA.search(texto))


_MARCAS_JCL_NO_APLICA = {'nissan', 'chery'}
_MARCAS_JCL_POSITIVO  = {'avatr', 'changan', 'deepal'}


# Textos sacados de PDF traen "de" pegado a la palabra siguiente ("Gerente
# deMercadeo de BYD"); se separa solo cuando sigue una mayúscula.
_RE_DE_PEGADO = re.compile(r'\b(de|del)(?=[A-Z][a-z])')


@lru_cache(maxsize=50000)
def _texto_plano(texto) -> str:
    """Minúsculas, sin tildes y con espacios simples, para buscar palabras clave."""
    if not isinstance(texto, str):
        return ''
    texto = unicodedata.normalize('NFKD', texto)
    texto = ''.join(c for c in texto if not unicodedata.combining(c))
    texto = _RE_DE_PEGADO.sub(r'\1 ', texto)
    return re.sub(r'\s+', ' ', texto.lower()).strip()


def _es_tema(titulo, resumen, fuertes, apoyo, min_fuertes, min_total) -> bool:
    titulo = _RE_NEUTRAS.sub(' ', _texto_plano(titulo))
    if any(p.search(titulo) for p in fuertes):
        return True
    resumen = _RE_NEUTRAS.sub(' ', _texto_plano(resumen))
    n_fuertes = sum(1 for p in fuertes if p.search(resumen))
    n_apoyo = sum(1 for p in apoyo if p.search(resumen))
    return n_fuertes >= min_fuertes and n_fuertes + n_apoyo >= min_total


# Umbrales para el RESUMEN, calibrados con la base revisada "Base Nissan - 09
# al 15 de noviembre" (2026): con menos exigencia se marcaban como accidente u
# orden público notas buenas (campañas de seguridad de Volvo, fin de la
# Cybertruck, resúmenes de noticieros que nombran un choque de pasada).
def es_accidente(titulo, resumen) -> bool:
    return _es_tema(titulo, resumen, _RE_ACC_F, _RE_ACC_A, min_fuertes=2, min_total=3)


# Captura + robo en el resumen basta para Orden público (regla del
# 2026-11-30, base Mazda: "Agentes de la Policía capturaron... a un hombre
# sorprendido cuando intentaba hurtar una camioneta Mazda"). Antes solo
# sumaba 2 palabras fuertes y el modelo la mandaba a Accidentes.
_RE_CAPTURA = re.compile(r'\b(?:captur\w*|detenid[oa]s?|arrestad[oa]s?|aprehendid[oa]s?)\b')
_RE_ROBO = re.compile(r'\b(?:rob(?:o|os|ar|aba|aban|ando|aron|ad[oa]s?)|hurt\w*|atrac\w*|asalt\w*)\b')


def es_delito(titulo, resumen) -> bool:
    if _es_tema(titulo, resumen, _RE_DEL_F, _RE_DEL_A, min_fuertes=3, min_total=4):
        return True
    texto = _RE_NEUTRAS.sub(' ', _texto_plano(resumen))
    return bool(_RE_CAPTURA.search(texto) and _RE_ROBO.search(texto))


def menciona_juan_carlos_lopez(*textos) -> bool:
    return any(_RE_JUAN_CARLOS_LOPEZ.search(_texto_plano(t)) for t in textos)


# ── Voceros de marca ─────────────────────────────────────────────────────────
# Una nota va a "Proyecciones - Balances" cuando habla un vocero de la MISMA
# marca que trae la fila en Menciones - Empresa. Dos formas de detectarlo:
#   a) Por nombre: VOCEROS_POR_MARCA (abajo) más la hoja opcional de Google
#      Sheets VOCEROS_CSV_URL (columna A Marca, columna B Vocero).
#      Un nombre conocido no cuenta si la nota lo presenta con cargo en OTRA
#      marca ("Carlos Vargas, gerente de Toyota") o como ex ("exgerente").
#   b) Por cargo FUERTE en singular ligado a la marca, aunque no haya nombre:
#      "gerente general de Nissan Colombia", "el CEO de Chery",
#      "director de mercadeo de Nissan", "Nissan, a través de su presidente".
#   c) Por persona + cualquier cargo de la marca: "Ana Ruiz, representante de
#      Chery", "el jefe de producto de Nissan, Pedro Gil".
#   Entre cargo y marca solo caben palabras de área o región (sin comas ni
#   puntos), para que "el presidente de Fenalco en el evento de Nissan" o "el
#   presidente de Colombia en la planta de Renault" no cuenten. Tampoco cuentan
#   "representante" ni los plurales sin nombre (casi siempre son la empresa
#   distribuidora o un grupo), ni los ex cargos ("expresidente", "el entonces
#   CEO"), ni empresas o modelos tomados por nombre ("Auto Vardí", "Toyota Hilux").
SUBTEMA_VOCEROS = 'Proyecciones - Balances'
# Voceros conocidos en Colombia y CEO globales (investigación en prensa, noviembre de 2026;
# fuentes y cargos en voceros_marcas.xlsx). La clave es la marca como queda en
# Menciones - Empresa. Juan Carlos López (Changan / Deepal / AVATR, Grupo
# Vardí) no va aquí: tiene su propia regla, que va antes.
VOCEROS_POR_MARCA = {
    # Colombia (gerentes, presidentes, voceros locales) + Global (CEO y
    # presidentes de la casa matriz).
    'nissan': ['Leonardo Gutiérrez', 'Carlos Vargas', 'Ricardo Toro', 'Mauricio Salazar',
               'Carlos Felipe Caicedo', 'Iván Espinosa'],
    'chery': ['María Cristina Castro', 'David Huertas', 'Carlos Urrego', 'Yin Tongyue', 'Paola Vivas'],
    'renault': ['Juan Camilo Vélez', 'Paula Vargas García', 'Carlos Trivelin', 'François Provost',
                'Fabrice Cambolive', 'Marcela Pérez', 'Juan David Colorado', 'Camilo Arango', 'Sara Betancur'],
    'chevrolet': ['Juan David Rosero', 'Thomas Owsianski', 'Mary Barra', 'Mark Reuss'],
    'toyota': ['Hiroshi Yonenaga', 'Kenta Kon', 'Koji Sato', 'Akio Toyoda'],
    'kia': ['Jorge Neira', 'Carolina Suárez', 'Ho Sung Song', 'Song Ho-sung', 'Soohang Chang', 'Andrés Plata', 'Camila Márquez', 'Jaime Martínez'],
    'hyundai': ['Adriana Casadiego', 'José Muñoz', 'Euisun Chung', 'Chung Eui-sun', 'Andrea Saldívar', 'Xavier Martinet'],
    'volkswagen': ['Jessica Passos', 'Jessica Rossini dos Passos', 'Juan Felipe Bedoya',
                   'Oliver Blume', 'Thomas Schäfer', 'Nathalie Ortiz'],
    'byd': ['Juan Luis Mesa', 'Juan Pablo Molano', 'Marco Pastrana', 'Wang Chuanfu', 'Stella Li', 'Wolfgang Egger', 'Maritza Rincón'],
    # Tesla: toda nota de Tesla donde aparezca Musk va a Proyecciones - Balances.
    'tesla': ['Karen Scarpetta', 'Elon Musk', 'Musk', 'Ashok Elluswamy'],
    'mg': ['Paola Ruiz', 'Ricardo Salazar'],
    'geely': ['Diego Zárate', 'Li Shufu', 'Gan Jiayue', 'Gui Shengyue'],
    'farizon': ['Felipe Negret'],
    'ford': ['José Llanos', 'Jim Farley', 'Guillermo Lastra'],
    'volvo': ['Alberto Telch', 'Ángela Bolívar', 'Håkan Samuelsson', 'Klaus Zellmer', 'Luis Pinto'],
    'suzuki': ['Verónica Borrero', 'Juan José Orozco', 'Juan David Uribe', 'Toshihiro Suzuki'],
    'xpeng': ['Nicolás Muñoz', 'He Xiaopeng', 'Brian Gu', 'Zhao Deli'],
    'zeekr': ['José Luis Porras', 'An Conghui', 'Gan Jiayue', 'Sebastián Gómez'],
    'jmc': ['Noel Ardila'],
    'jetour': ['Juan Diego Galindo', 'Andrés Felipe Naranjo'],
    'mazda': ['Ángela López', 'Ángela Patricia López', 'Jorge Enrique Wilson', 'Masahiro Moro', 'Miguel Barbeyto', 'Ryuichi Umeshita'],
    # Cristhian Camelo: director de mercadeo de AVATR, Deepal, NEVO y Changan Colombia.
    'changan': ['Zhu Huarong', 'Cristhian Camilo Camelo', 'Cristhian Camelo', 'Cristian Camilo Camelo'],
    'deepal': ['Deng Chenghao', 'Cristhian Camilo Camelo', 'Cristhian Camelo', 'Cristian Camilo Camelo'],
    'avatr': ['Zhu Huarong', 'Chen Zhuo', 'Cristhian Camilo Camelo', 'Cristhian Camelo', 'Cristian Camilo Camelo'],
    'icaur': ['Paola Vivas', 'Hernán Novoa'],
}
# Nombres con que aparece cada marca en el texto (sin tildes, minúsculas),
# incluido su distribuidor cuando representa solo a esa marca. Los grupos con
# varias marcas (Grupo Vardí, Astara, Inchcape, Porsche Colombia, Autocom) no
# se ponen: un "gerente de Astara" no dice de qué marca habla.
_NOMBRES_MARCA_EN_TEXTO = {
    'nissan': ['nissan', 'dinissan'],
    'chery': ['chery', 'auto vardi', 'autovardi'],
    'renault': ['renault', 'sofasa'],
    'chevrolet': ['chevrolet', 'general motors', 'gm', 'colmotores'],
    'kia': ['kia', 'metrokia'],
    'volkswagen': ['volkswagen', 'vw'],
    'toyota': ['toyota', 'automotores toyota'],
    'mg': ['mg', 'mg motor'],
}
# Marcas (y algunos modelos) que aparecen en los dossiers. Sirven para dos
# cosas: (1) una palabra de esta lista nunca es parte del nombre de una
# persona ("Toyota Hilux, líder del segmento" no es un vocero), y (2) si un
# vocero conocido de una marca aparece presentado con cargo en OTRA marca
# ("Carlos Vargas, gerente de Toyota"), no cuenta para la primera.
_OTRAS_MARCAS = {
    'audi', 'bmw', 'mercedes', 'benz', 'porsche', 'peugeot', 'citroen', 'fiat', 'jeep', 'ram',
    'dodge', 'mitsubishi', 'subaru', 'honda', 'lexus', 'jac', 'foton', 'dfsk', 'haval', 'gwm',
    'omoda', 'jaecoo', 'exeed', 'seat', 'cupra', 'mini', 'jaguar', 'isuzu', 'hino', 'stellantis',
    'dongfeng', 'baic', 'great', 'wall', 'leapmotor', 'gac', 'aion', 'hongqi', 'opel', 'skoda',
    'lynk', 'polestar', 'smart', 'rivian', 'lucid', 'nio', 'xiaomi', 'huawei', 'seres', 'kaiyi',
    'astara', 'inchcape', 'vardi', 'autogermana', 'praco', 'didacol', 'derco', 'andemos', 'fenalco',
    'andi', 'asopartes', 'ferrari', 'lamborghini', 'maserati', 'nevo',
}
_MODELOS = {
    'hilux', 'frontier', 'kicks', 'versa', 'sentra', 'march', 'qashqai', 'leaf', 'patrol', 'tiggo',
    'arrizo', 'duster', 'logan', 'sandero', 'stepway', 'koleos', 'kwid', 'captur', 'kardian',
    'onix', 'tracker', 'spark', 'captiva', 'corolla', 'yaris', 'fortuner', 'prado', 'sportage',
    'picanto', 'seltos', 'sonet', 'tucson', 'creta', 'kona', 'polo', 'nivus', 'taos', 'tiguan',
    'amarok', 'dolphin', 'seal', 'yuan', 'atto', 'shark', 'cybertruck', 'cybercab', 'mustang',
    'ranger', 'bronco', 'raptor', 'escape', 'territory', 'swift', 'vitara', 'jimny', 'cx',
}
_PALABRAS_DE_EMPRESA = {
    'auto', 'autos', 'automotores', 'automotriz', 'motor', 'motors', 'grupo', 'group', 'holding',
    'corporacion', 'compania', 'company', 'distribuidora', 'distribuidor', 'importadora',
    'importador', 'inversiones', 'comercial', 'comercializadora', 'industrias', 'industria',
    'vehiculos', 'concesionario', 'concesionarios', 'sas', 'ltda', 'international', 'internacional',
    'latam', 'mobility', 'movilidad', 'energy', 'cars', 'trucks', 'tecnologia', 'centro', 'camara',
    'asociacion', 'ministerio', 'gobierno', 'alcaldia', 'gobernacion', 'fundacion', 'banco',
    'universidad', 'superintendencia', 'superfinanciera', 'policia', 'fiscalia', 'concejo',
    'congreso', 'senado', 'revista', 'diario', 'noticias', 'canal', 'radio', 'electric', 'electrico',
    'financial', 'services', 'service', 'solutions', 'bank', 'capital', 'leasing', 'renting', 'seguros',
}


@lru_cache(maxsize=None)
def _alias_todas_las_marcas() -> frozenset:
    alias = set(_OTRAS_MARCAS)
    for marca in VOCEROS_POR_MARCA:
        alias.add(marca)
    for nombres in _NOMBRES_MARCA_EN_TEXTO.values():
        alias.update(nombres)
    return frozenset(alias)


# ── Cargos ───────────────────────────────────────────────────────────────────
# FUERTES: cargo en singular que señala a UNA persona concreta ("el CEO de
# Chery", "la gerente general de Kia", "Nissan, a través de su presidente",
# "un directivo de Toyota"). Cuentan aunque la nota no diga el nombre.
# "Directiva" no va aquí: "la junta directiva de Toyota" es un órgano, no una persona.
_CARGOS_FUERTES = (
    r'(?:ceo|cfo|coo|cmo|cto|presidente|presidenta|vicepresidente|vicepresidenta|gerente|'
    r'director|directora|directivo|vocero|vocera|country manager|managing director|general manager|'
    r'chairman)'
)
# DÉBILES: solo cuentan con un nombre de persona pegado ("Ana Ruiz,
# representante de Chery"). Sin nombre no dicen quién habla: "representante
# de Chery" casi siempre es la empresa distribuidora ("Auto Vardí,
# representante de Chery en Colombia") y los plurales ("los directivos de
# Nissan", "sus voceros") no son una persona.
_CARGOS_DEBILES = (
    r'(?:representantes?|voceros|voceras|gerentes|directores|directoras|directivos|directivas?|'
    r'jefes?|jefas?|lider(?:es)?|ejecutivos?|ejecutivas?|fundador(?:a|es)?|cofundador(?:a|es)?)'
)
_CARGOS = r'(?:' + _CARGOS_FUERTES + r'|' + _CARGOS_DEBILES + r')'
# Cargo que ya no ocupa: "expresidente", "ex gerente", "el antiguo CEO",
# "el entonces presidente". No es vocero actual de la marca.
_NO_VIGENTE = (
    r'(?<!\bex )(?<!\bex-)(?<!antiguo )(?<!antigua )(?<!anterior )(?<!entonces )'
    r'(?<!former )(?<!otrora )(?<!difunto )(?<!difunta )(?<!fallecido )(?<!fallecida )'
)
# "El presidente de Colombia (en la planta de Renault)" no es un vocero.
_NO_ES_PRESIDENTE_DE_PAIS = (
    r'(?! (?:de|del) (?:la republica|colombia|mexico|peru|chile|ecuador|venezuela|argentina|brasil|'
    r'panama|estados unidos|ee ?uu|francia|china|japon|corea|alemania|el pais|pais|gobierno|'
    r'el gobierno|la camara|el senado|el congreso|el concejo)\b)'
)
_ADJ_CARGO = (
    r'(?: (?:general|comercial|ejecutiv[oa]|regional|global|mundial|nacional|local|adjunt[oa]|'
    r'senior|interin[oa]|encargad[oa]|corporativ[oa]|financier[oa]|tecnic[oa]|operativ[oa]))*'
)
# Entre el cargo y la marca solo pueden ir palabras de un área, un país o una
# región ("director de mercadeo y ventas de Nissan", "presidente para
# Colombia y la región Andina de Renault", "vicepresidente del centro de
# diseño de Xpeng"). Antes se aceptaban 5 palabras cualesquiera, y así "el
# presidente de Fenalco en el evento de Nissan" o "el presidente de Colombia
# visitó la planta de Renault" contaban como vocero.
_AREAS = (
    r'(?:(?:mercadeo|marketing|ventas?|posventa|postventa|servicio|producto|comunicacion|'
    r'comunicaciones|prensa|marca|comercial|operacion|operaciones|finanzas|planeacion|estrategia|'
    r'desarrollo|negocio|nuevo|unidad|division|area|vehiculo|electrico|electrificacion|movilidad|'
    r'sostenibilidad|ingenieria|diseno|centro|tecnologia|innovacion|experiencia|cliente|relacion|'
    r'relaciones|publica|asunto|corporativo|gubernamental|recurso|humano|talento|red|distribucion|'
    r'flota|camion|bus|buse|pesado|liviano|lujo|premium|calidad|compra|exportacion|importacion|'
    r'manufactura|produccion|planta|logistica|repuesto|sintesis|tecnica|tecnico|junta|directiva|'
    r'consejo|administracion|comite|digital|conectividad|software|inteligencia|artificial|'
    r'transformacion|mercado|alianza|legal|juridica|gestion|proyecto|programa|cadena|suministro|'
    r'abastecimiento|evento|patrocinio|publicidad|medio|canal|retail|renting|financiacion|credito|'
    r'seguro|financiero|financiera|relacionamiento|territorio|zona|sostenible|accesorio|'
    r'concesionarios|pais|region|andina|colombia|latinoamerica|america|latina|sudamerica|'
    r'suramerica|centroamerica|caribe|mexico|peru|ecuador|chile|venezuela|panama|europa|asia|'
    r'china|mundo|internacional|global|general|ejecutiv[oa])(?:e?s)?)'
)
_HUECO = (r'(?: (?:de|del|para|en|y|e) (?:la |el |los |las )?' + _AREAS
          + r'(?: ' + _AREAS + r'){0,3}){0,4}')
_ENTIDAD = (r'(?:(?:la marca|la compania|la empresa|el grupo|la automotriz|la fabricante|'
            r'la ensambladora|la firma|la filial|la casa matriz)(?: \w+)? )?')


def _cadena_cargos(cargo_inicial: str) -> str:
    """'presidente y director general', 'gerente general y vocero'..."""
    return (_NO_VIGENTE + r'\b' + cargo_inicial + r'\b' + _NO_ES_PRESIDENTE_DE_PAIS + _ADJ_CARGO
            + r'(?:,? (?:y|e) ' + _CARGOS + r'\b' + _ADJ_CARGO + r')*')


def _alt_marca(marca: str) -> str:
    nombres = _NOMBRES_MARCA_EN_TEXTO.get(marca, [marca])
    return r'(?:' + '|'.join(re.escape(n) for n in nombres) + r')\b'


def _lista_de_marcas(marca: str) -> str:
    """Otras marcas antes de la de la fila, en una lista con comas: 'director de mercadeo
    de AVATR, Deepal, NEVO y Changan' cuenta para las cuatro. Sin coma no ('el CEO de
    Tesla y Nissan anunciaron...' no es cargo en Nissan)."""
    propias = set(_NOMBRES_MARCA_EN_TEXTO.get(marca, [marca]))
    otras = sorted((a for a in _alias_todas_las_marcas() if a not in propias), key=len, reverse=True)
    alt = r'(?:' + '|'.join(re.escape(a) for a in otras) + r')'
    return r'(?:(?:' + alt + r', ){1,5}(?:' + alt + r' (?:y|e) )?)?'


def _cargo_de_marca(marca: str, cargo_inicial: str) -> str:
    """Cargo + área/país + marca: 'gerente general de Nissan', 'CEO de la marca Chery'."""
    return (_cadena_cargos(cargo_inicial) + _HUECO
            + r' (?:(?:de|del|en|para) ' + _ENTIDAD + r')?' + _lista_de_marcas(marca) + _alt_marca(marca))


def _su_cargo(marca: str, cargo_inicial: str) -> str:
    """'Nissan Colombia, a través de su presidente', 'Toyota y su gerente general'."""
    return (r'\b' + _alt_marca(marca) + r'(?: \w+){0,2},? (?:a traves de |por medio de |segun |con |y |'
            r'junto a |de la mano de )?su (?:nuev[oa] |actual )?' + _cadena_cargos(cargo_inicial) + _HUECO)


@lru_cache(maxsize=None)
def _regex_marca(marca: str):
    """Cargo FUERTE ligado a la marca: cuenta como vocero aunque no haya nombre."""
    return re.compile(r'\b' + _cargo_de_marca(marca, _CARGOS_FUERTES)
                      + r'|' + _su_cargo(marca, _CARGOS_FUERTES))


# ── Nombre de persona + cargo + marca ────────────────────────────────────────
# Si una nota dice "Ana Pérez, gerente general de Nissan Colombia" (o "el
# gerente general de Nissan, Ana Pérez"), ese nombre queda como vocero de
# Nissan para TODO el dossier: así se marcan también las notas donde solo
# aparece "dijo Ana Pérez", aunque no repitan el cargo. Aquí sí cuentan los
# cargos débiles (representante, jefe, líder...), porque hay una persona.
_PALABRA_NOMBRE = r"[A-Z][a-z]+(?:[-'][A-Za-z][a-z]+)?"
_NOMBRE = (r'(' + _PALABRA_NOMBRE + r'(?: (?:de la |de los |de las |del |de |dos |da )?'
           + _PALABRA_NOMBRE + r'){1,3})')
_NO_SON_NOMBRES = {
    'el', 'la', 'los', 'las', 'en', 'de', 'del', 'por', 'para', 'con', 'segun', 'asi', 'este',
    'esta', 'desde', 'durante', 'tras', 'ademas', 'sin', 'sobre', 'entre', 'cuando', 'como',
    'colombia', 'bogota', 'medellin', 'cali', 'barranquilla', 'cartagena', 'bucaramanga',
    'pereira', 'santa', 'san', 'estados', 'unidos', 'america', 'latina', 'mexico', 'peru',
    'chile', 'ecuador', 'china', 'japon', 'corea', 'europa', 'grupo', 'salon', 'automovil',
    'corferias', 'premios', 'feria', 'evento', 'motor', 'motors', 'nuevo', 'nueva',
    # Rótulos que los medios ponen antes del nombre ("Declaración clave: ...").
    'oficial', 'declaracion', 'declaraciones', 'clave', 'destaco', 'destaca', 'testimonio',
    'testimonios', 'datos', 'dato', 'foto', 'video', 'fuente', 'entrevista', 'dijo', 'explico',
    # Palabras que abren una frase y quedan en mayúscula.
    'tambien', 'asimismo', 'igualmente', 'finalmente', 'hoy', 'ayer', 'actualmente', 'recientemente',
    'luego', 'despues', 'antes', 'mientras', 'aunque', 'pero', 'su', 'sus', 'al', 'lo', 'le', 'que',
    'una', 'un', 'uno', 'estos', 'estas', 'ese', 'esa', 'aqui', 'alli', 'hace', 'gracias',
    'presidente', 'presidenta', 'gerente', 'director', 'directora', 'vocero', 'vocera', 'ceo',
    'representante', 'jefe', 'lider', 'ingeniero', 'ingeniera', 'doctor', 'doctora',
}


@lru_cache(maxsize=50000)
def _texto_sin_tildes(texto) -> str:
    if not isinstance(texto, str):
        return ''
    texto = unicodedata.normalize('NFKD', texto)
    texto = ''.join(c for c in texto if not unicodedata.combining(c))
    return re.sub(r'\s+', ' ', _RE_DE_PEGADO.sub(r'\1 ', texto))


@lru_cache(maxsize=None)
def _regex_descubrir(marca: str):
    cargo_marca = r'(?i:(?:el |la |su |nuevo |nueva |actual )?' + _cargo_de_marca(marca, _CARGOS) + r')'
    su_cargo = r'(?i:' + _su_cargo(marca, _CARGOS) + r')'
    return re.compile(
        _NOMBRE + r'(?:,| [-–]) ' + cargo_marca                        # Ana Pérez, gerente de Nissan
        + r'|' + cargo_marca + r'(?i:(?: \w+){0,2})(?:,| [-–])? ' + _NOMBRE + r'\b'  # el gerente de Nissan, Ana Pérez
        + r'|' + su_cargo + r',? ' + _NOMBRE + r'\b'                   # Nissan, a través de su gerente, Ana Pérez
    )


def _limpiar_nombre(nombre: str) -> str:
    """Quita palabras que no son de nombre al inicio ("En Bogota Ana Perez" -> "Ana Perez")
    y devuelve '' si lo que queda no parece un nombre de persona (2+ palabras, sin
    palabras de empresa ni marcas: "Auto Vardi", "Toyota Hilux", "Grupo Vardi")."""
    palabras = nombre.split()
    # Fuera rótulos y restos de 1-2 letras al inicio ("Aa Felipe Negret", "Ma Lopez").
    while palabras and (palabras[0].lower() in _NO_SON_NOMBRES | {'dos', 'da'} or len(palabras[0]) <= 2):
        palabras.pop(0)
    nucleo = [w for w in palabras if w.lower() not in ('de', 'del', 'dos', 'da', 'la', 'los', 'las')]
    if len(nucleo) < 2:
        return ''
    prohibidas = _NO_SON_NOMBRES | _PALABRAS_DE_EMPRESA | _MODELOS | _alias_todas_las_marcas()
    if any(w.lower() in prohibidas or w.lower().split('-')[0] in prohibidas for w in nucleo):
        return ''
    return ' '.join(palabras)


@lru_cache(maxsize=None)
def _regex_solo_marca(marca: str):
    return re.compile(r'\b' + _alt_marca(marca))


def _nombres_con_cargo(marca: str, titulo, resumen) -> list:
    # Atajo: sin la marca escrita en el texto no puede haber "cargo de <marca>".
    if not _regex_solo_marca(marca).search(_texto_plano(titulo) + ' . ' + _texto_plano(resumen)):
        return []
    texto = _texto_sin_tildes(titulo) + ' . ' + _texto_sin_tildes(resumen)
    nombres = []
    for m in _regex_descubrir(marca).finditer(texto):
        nombre = _limpiar_nombre(next((g for g in m.groups() if g), '').strip())
        if nombre and nombre not in nombres:
            nombres.append(nombre)
    return nombres


def _pulir_nombre(nombre: str, conocidos: list, minusculas: set) -> str:
    """Arregla lo que se pega delante del nombre ("Trump Elon Musk", "Relevante Rafael
    Melo", "Portafolio Felipe Negret"): si contiene un vocero conocido de la marca, queda
    ese; si no, se quitan palabras iniciales que en el dossier se usan en minúscula
    (palabras comunes, no nombres), dejando al menos dos."""
    plano = _texto_plano(nombre)
    for conocido in sorted(conocidos, key=len, reverse=True):
        c = _texto_plano(conocido)
        if len(c.split()) >= 2 and re.search(r'\b' + re.escape(c) + r'\b', plano):
            return _texto_sin_tildes(conocido).strip()
        if re.search(r'\b' + re.escape(plano) + r'\b', c):
            return _texto_sin_tildes(conocido).strip()
    palabras = nombre.split()
    while len(palabras) > 2 and palabras[0].lower() in minusculas:
        palabras.pop(0)
    return ' '.join(palabras)


def descubrir_voceros(df, conocidos=None) -> dict:
    """{marca: [nombres]} hallados con cargo + marca en las notas no duplicadas."""
    hallados = {}
    if df.empty or 'Menciones - Empresa' not in df.columns:
        return hallados
    no_dup = ~df['is_duplicate'] if 'is_duplicate' in df.columns else pd.Series(True, index=df.index)
    conocidos_por_marca = {k: list(v) for k, v in VOCEROS_POR_MARCA.items()}
    for marca, nombres in (conocidos or {}).items():
        conocidos_por_marca.setdefault(_texto_plano(marca), []).extend(nombres)
    minusculas = None
    for marca_original, grupo in df[no_dup].groupby('Menciones - Empresa'):
        marca = _texto_plano(marca_original)
        if not marca:
            continue
        for _, fila in grupo.iterrows():
            for nombre in _nombres_con_cargo(marca, fila.get('Título', ''), fila.get('Resumen - Aclaracion', '')):
                if minusculas is None:  # palabras que el dossier escribe en minúscula
                    minusculas = set()
                    for col in ('Título', 'Resumen - Aclaracion'):
                        for t in df.loc[no_dup, col].dropna().astype(str):
                            minusculas.update(re.findall(r'\b[a-z]{3,}\b', _texto_sin_tildes(t)))
                nombre = _pulir_nombre(nombre, conocidos_por_marca.get(marca, []), minusculas)
                lista = hallados.setdefault(str(marca_original).strip(), [])
                if nombre not in lista:
                    lista.append(nombre)
    return hallados


def preparar_voceros(extra=None) -> dict:
    """{marca normalizada: [regex de nombres]} a partir de VOCEROS_POR_MARCA + extra."""
    combinados = {k: list(v) for k, v in VOCEROS_POR_MARCA.items()}
    for marca, nombres in (extra or {}).items():
        combinados.setdefault(_texto_plano(marca), []).extend(nombres)
    out = {}
    for marca, nombres in combinados.items():
        limpios = sorted({_texto_plano(n) for n in nombres if _texto_plano(n)})
        out[_texto_plano(marca)] = [re.compile(r'\b' + re.escape(n) + r'\b') for n in limpios]
    return out


# Lo que sigue a un nombre conocido: ", gerente de Toyota", ", expresidente de
# Nissan". El grupo 1 es "ex"/"antiguo"... y el grupo 2 la palabra que sigue
# a "de" (la entidad del cargo).
_RE_CARGO_TRAS_NOMBRE = re.compile(
    r'^,? (?:el |la |actual |nuev[oa] )?(ex ?-?|antigu[oa] |anterior |former |entonces )?'
    + _CARGOS + _ADJ_CARGO + r'(?:,? (?:y|e) ' + _CARGOS + _ADJ_CARGO + r')*' + _HUECO
    + r' (?:de|del|en|para) ' + _ENTIDAD + r'(\w+)'
)


def _nombre_cuenta(marca: str, texto: str, fin: int) -> bool:
    """False si el nombre viene presentado como ex-cargo o con cargo en OTRA marca."""
    m = _RE_CARGO_TRAS_NOMBRE.match(texto[fin:fin + 160])
    if not m:
        return True
    if m.group(1):
        return False
    entidad = m.group(2)
    propias = {n.split()[0] for n in _NOMBRES_MARCA_EN_TEXTO.get(marca, [marca])}
    if entidad in propias or entidad not in _alias_todas_las_marcas():
        return True
    # Cargo en una lista de marcas que incluye la de la fila ("de AVATR, Deepal y Changan").
    lista = re.match(r'(?:(?:,| y| e) [\w-]+){1,6}', texto[fin + m.end(2):fin + m.end(2) + 120])
    return bool(lista) and bool(set(re.findall(r'[\w-]+', lista.group())) & propias)


def detecta_vocero(marca, titulo, resumen, voceros=None) -> bool:
    marca = _texto_plano(marca)
    if not marca:
        return False
    voceros = voceros if voceros is not None else preparar_voceros()
    texto = _texto_plano(titulo) + ' . ' + _texto_plano(resumen)
    # 1. Vocero conocido (lista fija, hoja de Sheets o hallado en el dossier).
    for patron in voceros.get(marca, []):
        if any(_nombre_cuenta(marca, texto, m.end()) for m in patron.finditer(texto)):
            return True
    if not _regex_solo_marca(marca).search(texto):
        return False
    # 2. Cargo fuerte ligado a la marca ("el CEO de Chery").
    if _regex_marca(marca).search(texto):
        return True
    # 3. Persona con cualquier cargo de la marca ("Ana Ruiz, representante de Chery").
    return bool(_nombres_con_cargo(marca, titulo, resumen))


# ── Extracto por marca ───────────────────────────────────────────────────────
# Regla del usuario (2026-12-14): el Resumen - Aclaracion no es todo CuerpoEs,
# sino lo que la nota dice de la marca de la fila. Una nota de bolsa que
# habla de Broadcom, Micron y Nvidia y dice "Tesla perdió 14,97% en la
# semana..." queda, en la fila de Tesla, con esa frase y sus vecinas; así el
# modelo y las reglas analizan lo que toca a la marca y no el resto.
#   - Se toman las frases que nombran la marca (sus nombres en el texto, ver
#     _NOMBRES_MARCA_EN_TEXTO y _MENCIONES_EXTRA) más la anterior y la siguiente.
#   - Una "frase" muy larga (transcripciones de radio o TV sin puntos) se corta
#     a ~_VENTANA_CARACTERES alrededor de la mención.
#   - Si el texto es corto o no nombra la marca, queda completo (así siguen
#     funcionando "Chery sin mención" y "Nissan sin mención").
COL_CUERPO = '_cuerpo_completo'
_MENCIONES_EXTRA = {
    'chery': ['cherry', 'tiggo', 'arrizo', 'omoda', 'jaecoo'],
    'mercedes-benz': ['mercedes'],
    'mercedes benz': ['mercedes'],
}
_MAX_CARACTERES_TEXTO_CORTO = 500
_MAX_CARACTERES_EXTRACTO = 1800
_VENTANA_CARACTERES = 350
_RE_FIN_FRASE = re.compile(r'(?<=[.!?…])["”»\')]?\s+(?=["“«¿¡(]?[A-ZÁÉÍÓÚÑ0-9])|\s*\n+\s*')


@lru_cache(maxsize=None)
def _regex_mencion_marca(marca: str):
    marca = _texto_plano(marca)
    if not marca or marca in ('nan', 'none'):
        return None
    nombres = {marca, *_NOMBRES_MARCA_EN_TEXTO.get(marca, []), *_MENCIONES_EXTRA.get(marca, [])}
    alt = '|'.join(re.sub(r'(?:\\ |\\-|-)+', '[- ]?', re.escape(n))
                   for n in sorted(nombres, key=len, reverse=True))
    return re.compile(r'\b(?:' + alt + r')\b')


def _recortar(frase: str, patron) -> str:
    """Ventana de ~_VENTANA_CARACTERES alrededor de la primera mención de una frase larga."""
    if len(frase) <= 2 * _VENTANA_CARACTERES:
        return frase
    # Sin tildes letra por letra, para que las posiciones sigan valiendo.
    plano = ''.join(unicodedata.normalize('NFKD', c)[:1] or c for c in frase).lower()
    m = patron.search(plano)
    centro = m.start() if m else 0
    ini = max(0, centro - _VENTANA_CARACTERES)
    fin = min(len(frase), centro + _VENTANA_CARACTERES)
    if ini > 0:
        ini = frase.find(' ', ini) + 1 or ini
    if fin < len(frase):
        corte = frase.rfind(' ', ini, fin)
        fin = corte if corte > ini else fin
    return frase[ini:fin].strip()


def extracto_marca(cuerpo, marca, voceros=None) -> str:
    """Frases del cuerpo que nombran la marca, con sus vecinas (ver arriba).

    Con voceros (ver preparar_voceros), las frases donde habla una persona de
    la marca (detecta_vocero) van primero, con su anterior y su siguiente
    (regla del 2026-12-14: en la 62489841 la cita de José Luis Porras, Brand
    Manager de Zeekr en Colombia, quedaba al final del extracto)."""
    if not isinstance(cuerpo, str):
        return cuerpo
    texto = cuerpo.strip()
    patron = _regex_mencion_marca(str(marca or ''))
    if patron is None or len(texto) <= _MAX_CARACTERES_TEXTO_CORTO:
        return texto
    frases = [f.strip() for f in _RE_FIN_FRASE.split(texto) if f and f.strip()]
    con_marca = [i for i, f in enumerate(frases) if patron.search(_texto_plano(f))]
    con_persona = []
    if voceros is not None:
        con_persona = [i for i, f in enumerate(frases) if detecta_vocero(marca, '', f, voceros)]
    if not con_marca and not con_persona:
        return texto
    vecinas = lambda centros: sorted({j for i in centros for j in (i - 1, i, i + 1) if 0 <= j < len(frases)})
    de_persona = vecinas(con_persona)
    elegidas = de_persona + [j for j in vecinas(con_marca) if j not in de_persona]
    centrales = set(con_marca) | set(con_persona)
    partes, total = [], 0
    for j in elegidas:
        if j in centrales:
            frase = _recortar(frases[j], patron)
        elif len(frases[j]) > 2 * _VENTANA_CARACTERES:
            continue  # vecina larguísima (sin la marca): no aporta, se salta
        else:
            frase = frases[j]
        if total and total + len(frase) > _MAX_CARACTERES_EXTRACTO:
            break
        if frase and frase[-1] not in '.!?…:;»"”':
            frase += '.'
        partes.append(frase)
        total += len(frase) + 1
    return ' '.join(partes) or texto


# ── Posible contenido relacionado ────────────────────────────────────────────
# Regla del usuario (2026-12-14): se pinta la celda Tono de las notas donde
# la marca solo aparece en contenido de OTRA noticia, para revisarlas a mano.
# No cambia Tono, Tema ni Subtema. Si la marca está en el título, no se marca.
# Motivos (la marca, en TODAS sus líneas del cuerpo, cae en alguno):
#   - "Lea también", "Le puede interesar", "Relacionado", "Valora te
#     recomienda"... en la misma línea (antes de la marca) o solo, como
#     rótulo, en la línea de arriba.
#   - Titular suelto: línea de menos de 160 caracteres y 10 palabras o más,
#     sin punto final ("SpaceX y Tesla frenan sus planes de fusión..." en una
#     nota de empleo). Con menos palabras suele ser un pie de foto y sí aplica
#     ("Kia Seltos 1.6 T-GDi 180 CV Drive, prueba", nota 62450625).
# Los boletines de titulares sí aplican, aunque la marca no esté en el título:
# los de radio y televisión no se marcan nunca, y en internet una viñeta de
# titulares ("*Fuerte choque de un Tesla...") no es motivo (regla del 2026-12-14).
COL_RELACIONADO = '_posible_relacionado'
_RE_MARCADOR_RELACIONADO = re.compile(
    r'(?:^|\b)(?:(?:lea|lee|leer|vea|mire|mira) (?:tambien|ademas|mas)|(?:tambien )?(?:le|te) (?:puede|podria) interesar'
    r'|(?:noticias?|articulos?|contenidos?|notas?) relacionad[oa]s?|relacionad[oa]s?\s*:|^relacionad[oa]s?\b'
    r'|articulo relacionado|te recomendamos|te recomienda|recomendad[oa]s?\s*:|^recomendad[oa]s?$|ultimas noticias'
    r'|mas noticias|lo mas leido|siga leyendo|en otras noticias|otras noticias)')
_RE_FIN_DE_FRASE = re.compile(r'[.:;!?"»”)]\s*$')
_MOTIVOS_RELACIONADO = {
    'lea': 'marca solo en "Lea también" / "Relacionado"',
    'titular': 'marca solo en un titular suelto de otra noticia',
}


def posible_contenido_relacionado(titulo, cuerpo, marca):
    """Motivo (ver _MOTIVOS_RELACIONADO) si la marca solo sale en contenido de otra noticia; si no, None."""
    patron = _regex_mencion_marca(str(marca or ''))
    if patron is None or not isinstance(cuerpo, str) or not cuerpo.strip():
        return None
    titulo = _texto_plano(titulo)
    if patron.search(titulo):
        return None
    lineas = [_texto_plano(l) for l in re.split(r'\n+', cuerpo) if l.strip()]
    motivos = []
    for k, linea in enumerate(lineas):
        marca_en_linea = patron.search(linea)
        if not marca_en_linea:
            continue
        anterior = lineas[k - 1] if k else ''
        marcador_antes = any(m.end() <= marca_en_linea.start() and marca_en_linea.start() - m.end() < 220
                             for m in _RE_MARCADOR_RELACIONADO.finditer(linea))
        # La línea de arriba cuenta si es solo el rótulo ("RELACIONADO", "Lea también:").
        solo_rotulo = bool(_RE_MARCADOR_RELACIONADO.search(anterior)) and not _RE_MARCADOR_RELACIONADO.sub('', anterior).strip(' :.-|>»')
        if marcador_antes or solo_rotulo:
            motivos.append('lea')
        elif (len(linea) < 160 and len(linea.split()) >= 10 and not _RE_FIN_DE_FRASE.search(linea)
              and not re.match(r'\s*[*•►▪●]', linea)):
            motivos.append('titular')
        else:
            motivos.append(None)
    if motivos and all(motivos):
        return motivos[0]
    return None


def marcar_contenido_relacionado(df):
    """Columna interna COL_RELACIONADO con el motivo (texto) o '' para cada fila no duplicada."""
    df = df.copy()
    cuerpos = df[COL_CUERPO] if COL_CUERPO in df.columns else df.get('Resumen - Aclaracion', pd.Series('', index=df.index))
    no_dup = ~df['is_duplicate'] if 'is_duplicate' in df.columns else pd.Series(True, index=df.index)
    if 'Tipo de Medio' in df.columns:
        no_dup &= ~df['Tipo de Medio'].isin(['Radio', 'Televisión'])
    df[COL_RELACIONADO] = [
        _MOTIVOS_RELACIONADO.get(posible_contenido_relacionado(t, c, m), '') if nd else ''
        for t, c, m, nd in zip(df.get('Título', pd.Series('', index=df.index)), cuerpos,
                               df.get('Menciones - Empresa', pd.Series('', index=df.index)), no_dup)
    ]
    return df


# ── Lo aprendido de la base revisada del 7 al 13 de diciembre de 2026 ───────
# Menciones que no son de la marca -> Tono "No aplica", Tema = el caso, Subtema "-":
#   MG: "20, 40, 60 u 80 mg" (Miligramos) o el "MG" de Mayor General
#   (policía o ejército), sin palabras de carros en la nota.
#   Volvo: "se volvó en la escritura" (errata de "volvió") -> Volvó.
#   Tesla: "Nikola Tesla" en el título (un equipo o lugar con su nombre) y
#   ninguna otra mención de Tesla.
_RE_PALABRAS_CARRO = re.compile(
    r'\b(?:carros?|vehiculos?|autos?|automovil\w*|suv|camionetas?|electric[oa]s?|hibrid[oa]s?|motor|motores'
    r'|concesionari\w*|modelos?|mg ?\d|zs|hs|cyberster|marvel|gasolina|autonomia|baterias?)\b')
_RE_MILIGRAMOS = re.compile(r'\b(?:\d+(?:[.,]\d+)? ?mg|miligramos?)\b')
_RE_MAYOR_GENERAL = re.compile(r'\b(?:mayor general|mg\.? (?:de la |del )?(?:policia|ejercito)|brigadier general)\b')
_RE_MAYOR_GENERAL_ORIGINAL = re.compile(r'\bMG\.? [A-ZÁÉÍÓÚ][a-záéíóúñ]+')
_RE_CONTEXTO_FUERZA = re.compile(r'\b(?:policia|ejercito|militar\w*|comandante|fuerza publica|armada|operativos?|uniformados?)\b')
_RE_VOLVO_VERBO = re.compile(r'\b(?:(?:se|lo|la|le|me|nos|les|los|las|te) volvo|volvo a (?:\w+(?:ar|er|ir)))\b')
_RE_VOLVO = re.compile(r'\bvolvo\b')
_RE_NIKOLA_TESLA = re.compile(r'\bnikola tesla\b')
_RE_TESLA = re.compile(r'\btesla\b')


def tema_no_es_la_marca(marca, titulo, resumen):
    """Tema de No aplica cuando la mención no es de la marca (ver arriba), o None."""
    marca = _texto_plano(marca)
    texto = _texto_plano(titulo) + ' . ' + _texto_plano(resumen)
    if marca == 'mg' and not _RE_PALABRAS_CARRO.search(texto):
        if _RE_MILIGRAMOS.search(texto):
            return 'Miligramos'
        original = f'{titulo or ""} . {resumen or ""}'
        if _RE_MAYOR_GENERAL.search(texto) or (_RE_MAYOR_GENERAL_ORIGINAL.search(original)
                                               and _RE_CONTEXTO_FUERZA.search(texto)):
            return 'Mayor General'
    if marca == 'volvo':
        # Con tilde ("volvó") es la errata; sin tilde, solo si todas las veces es verbo.
        if re.search(r'\bvolv[óÓ]\b', f'{titulo or ""} {resumen or ""}') and not _RE_PALABRAS_CARRO.search(texto):
            return 'Volvó'
        if _RE_VOLVO.search(texto) and not _RE_VOLVO.search(_RE_VOLVO_VERBO.sub(' ', texto)):
            return 'Volvó'
    # Nikola Tesla solo si está en el título ("Nikola Tesla - TuRa Harksheide"):
    # una nota que lo nombra de pasada en el cuerpo se dejó como aplica en la
    # base revisada ("20 disputas legendarias que acabaron en los tribunales").
    if (marca == 'tesla' and _RE_NIKOLA_TESLA.search(_texto_plano(titulo))
            and not _RE_TESLA.search(_RE_NIKOLA_TESLA.sub(' ', texto))):
        return 'Nikola Tesla'
    return None


# Accidente en la frase que nombra la marca (base revisada del 7 al 13 dic.
# 2026, radio "Titulares": "12.Falleció conductora de vehículo eléctrico Tesla
# en accidente en el barrio El Poblado"): basta una palabra fuerte de
# accidente y una muerte o un herido en esa misma frase.
_RE_VICTIMA_ACCIDENTE = re.compile(
    r'\b(?:fallecio|fallecieron|murio|murieron|perdio la vida|perdieron la vida|resulto herid[oa]|resultaron herid[oa]s'
    r'|fallecid[oa]s?|dej\w* (?:\w+ ){0,3}(?:muert[oa]s?|herid[oa]s?|lesionad[oa]s?|fallecid[oa]s?))\b')


def accidente_en_frase_de_marca(marca, resumen) -> bool:
    patron = _regex_mencion_marca(str(marca or ''))
    if patron is None or not isinstance(resumen, str):
        return False
    for frase in _RE_FIN_FRASE.split(resumen):
        f = _RE_NEUTRAS.sub(' ', _texto_plano(frase))
        if patron.search(f) and _RE_VICTIMA_ACCIDENTE.search(f) and any(p.search(f) for p in _RE_ACC_F):
            return True
    return False


# Nissan en radio (base revisada del 7 al 13 dic. 2026): los segmentos que
# patrocina en programas deportivos ("Leemos las opiniones de los oyentes",
# "El juego del Bucaramanga") son Positivo / Activaciones locales de marca. Se
# corrige cuando el modelo los manda a Deportes, Mención o Influencers.
SUBTEMA_ACTIVACIONES = 'Activaciones locales de marca'
_SUBTEMAS_A_ACTIVACIONES_NISSAN_RADIO = {'Deportes', 'Mención', 'Influencers - Aliados'}


# Vocero que PARTICIPA en la nota (regla del 2026-12-20): aparece con su cargo
# en la marca ("Pablo Ortiz, Gerente Nacional de Posventa de Ford Colombia") o
# un vocero conocido habla ("dijo", "explicó", "según"...) cerca de su nombre.
# "La compañía dirigida por Elon Musk" o "los planes de Elon Musk" no cuentan.
_RE_VERBO_DECIR = re.compile(
    r'\b(?:dijo|dice|afirmo|afirma|explico|explica|senalo|senala|aseguro|asegura|comento|comenta|indico|indica'
    r'|declaro|declara|anuncio|anuncia|hablo|habla|sostuvo|destaco|destaca|agrego|agrega|manifesto|expreso'
    r'|resalto|precis[oa]|detall[oa]|reconocio|advirtio|subrayo|enfatizo|concluyo|segun|entrevista|conversamos'
    r'|en dialogo con|presento|presenta|lidero|encabezo)\b')


def vocero_participa(marca, titulo, resumen, voceros=None) -> bool:
    marca_p = _texto_plano(marca)
    if not marca_p or not detecta_vocero(marca_p, titulo, resumen, voceros):
        return False
    texto = _texto_plano(titulo) + ' . ' + _texto_plano(resumen)
    if _regex_solo_marca(marca_p).search(texto) and (_regex_marca(marca_p).search(texto)
                                                     or _nombres_con_cargo(marca_p, titulo, resumen)):
        return True
    voceros = voceros if voceros is not None else preparar_voceros()
    for patron in voceros.get(marca_p, []):
        for m in patron.finditer(texto):
            if _RE_VERBO_DECIR.search(texto[max(0, m.start() - 120):m.end() + 120]):
                return True
    return False


# Programas propios de una marca (regla del 2026-12-20): "Ford Academy",
# "Kia Academy", "Academia Renault"... La nota sí es de la marca.
def menciona_programa_marca(marca, titulo, resumen) -> bool:
    patron = _regex_mencion_marca(str(marca or ''))
    if patron is None:
        return False
    nombres = patron.pattern[len(r'\b(?:'):-len(r')\b')]
    programa = re.compile(r'\b(?:(?:' + nombres + r') (?:academy|academia|school|escuela|fundacion|foundation)'
                          r'|(?:academia|escuela|fundacion) (?:de |del )?(?:' + nombres + r'))\b')
    return bool(programa.search(_texto_plano(titulo) + ' . ' + _texto_plano(resumen)))


# ── Comparaciones entre marcas ───────────────────────────────────────────────
# Regla del usuario (2026-12-14): "Hyundai Ioniq 5 supera en maletero a
# Nissan Ariya" es Positivo para Hyundai (la que gana) y Neutro para Nissan
# (la que pierde). Solo cambia el Tono; Tema y Subtema se conservan, y no se
# toca una fila en "No aplica". Se mira el título y, si ahí no hay
# comparación, las frases del resumen que nombran la marca de la fila.
# Cuenta solo si al otro lado del verbo hay otra marca o modelo conocido
# ("Hyundai supera las expectativas" no es comparación).
_VERBO_GANA = (r'(?:supera|superan|supero|superaron|aventaja|aventajan|aventajo|(?:le |les )?gana|ganan|gano|vence|vencen|vencio'
               r'|derrota|derroto|bate|baten|batio|destrona|destrono|desbanca|desbanco|deja atras|dejo atras|se impone|se impuso'
               r'|(?:es|son|fue|resulto) (?:mejor|mejores|superior|superiores) (?:que|a)|(?:gana|gano) (?:\w+ ){0,2}(?:frente a|sobre))')
_VERBO_PIERDE = (r'(?:(?:es|son|fue|fueron|resulta|resulto) (?:superad|vencid|derrotad|aventajad|desbancad|destronad)[oa]s?'
                 r'|pierde (?:\w+ ){0,2}(?:frente a|ante|contra)|perdio (?:\w+ ){0,2}(?:frente a|ante|contra)|cae ante|cayo ante'
                 r'|(?:queda|quedo|esta) (?:por debajo de|detras de)|(?:es|son|fue) (?:peor|peores|inferior|inferiores) (?:que|a))')
_RE_COMPARACION = re.compile(r'\b(?:(?P<pierde>' + _VERBO_PIERDE + r')|(?P<gana>' + _VERBO_GANA + r'))\b')


@lru_cache(maxsize=None)
def _regex_otras_marcas() -> re.Pattern:
    nombres = sorted(_alias_todas_las_marcas() | _MODELOS, key=len, reverse=True)
    return re.compile(r'\b(?:' + '|'.join(re.escape(n) for n in nombres) + r')\b')


def _lado_en_comparacion(marca, frase):
    """'gana', 'pierde' o None para la marca de la fila en una frase ya sin tildes."""
    propia = _regex_mencion_marca(marca)
    if propia is None:
        return None
    for m in _RE_COMPARACION.finditer(frase):
        izq = re.split(r'[,;:|]', frase[:m.start()])[-1]
        der = re.split(r'[,;:.|]', frase[m.end():])[0]
        der = ' '.join(der.split()[:12])
        sin_propia_izq, sin_propia_der = propia.sub(' ', izq), propia.sub(' ', der)
        en_izq, en_der = bool(propia.search(izq)), bool(propia.search(der))
        if en_izq == en_der:
            continue
        otro_lado = sin_propia_der if en_izq else sin_propia_izq
        if not _regex_otras_marcas().search(otro_lado):
            continue
        sujeto_gana = m.group('gana') is not None
        return 'gana' if en_izq == sujeto_gana else 'pierde'
    return None


def tono_comparacion(marca, titulo, resumen):
    """'Positivo' si la marca de la fila gana la comparación, 'Neutro' si pierde; si no hay, None."""
    marca = str(marca or '')
    frases = [_texto_plano(titulo)] + [_texto_plano(f) for f in _RE_FIN_FRASE.split(str(resumen or '')) if f and f.strip()]
    for frase in frases:
        lado = _lado_en_comparacion(marca, frase)
        if lado:
            return 'Positivo' if lado == 'gana' else 'Neutro'
    return None


# ── Chery sin mención ────────────────────────────────────────────────────────
# Regla del usuario (2026-11-22): si la fila es de Chery y el Resumen -
# Aclaracion no nombra a Chery, la nota es en realidad de Changan / Deepal
# (Grupo Vardí) -> Tono "No aplica", Tema "Changan/Deepal", Subtema "-".
# Cuenta como mención "Chery", la errata frecuente "Cherry", sus modelos
# Tiggo y Arrizo y las marcas del grupo Chery Omoda y Jaecoo (2026-11-22). Si el resumen viene vacío se mira el título; si ambos están
# vacíos no se toca la fila.
TEMA_CHERY_SIN_MENCION = 'Changan/Deepal'
_RE_MENCION_CHERY = re.compile(r'\b(?:cherr?y|tiggo|arrizo|omoda|jaecoo)\b')


def chery_sin_mencion(titulo, resumen) -> bool:
    texto = _texto_plano(resumen) or _texto_plano(titulo)
    return bool(texto) and not _RE_MENCION_CHERY.search(texto)


# ── Nissan sin mención ───────────────────────────────────────────────────────
# Regla del usuario (2026-11-22): si la fila es de Nissan y el Resumen -
# Aclaracion no dice "Nissan" (ni "Dinissan"), según lo que sí nombre:
#   José Clopatofsky -> No aplica / José Clopatofsky / -
#   New Holland      -> No aplica / New Holland / -
#   Grupo Vardí      -> No aplica / Grupo Vardí / -
#   sedán / sedanes  -> No aplica / Sedanes / -
# En ese orden de prioridad. Si no nombra ninguno, la fila no se toca. Si el
# resumen viene vacío se mira el título, como en la regla de Chery.
_RE_MENCION_NISSAN = re.compile(r'\b(?:nissan|dinissan)\b')
_NISSAN_SIN_MENCION = [
    (re.compile(r'\bclopatof?sk[iy]\b'), 'José Clopatofsky'),
    (re.compile(r'\bnew holland\b'), 'New Holland'),
    (re.compile(r'\bgrupo vardi\b'), 'Grupo Vardí'),
    (re.compile(r'\bsedan(?:es)?\b'), 'Sedanes'),
]


def tema_nissan_sin_mencion(titulo, resumen):
    """Tema para una fila de Nissan cuyo resumen no dice Nissan, o None."""
    texto = _texto_plano(resumen) or _texto_plano(titulo)
    if not texto or _RE_MENCION_NISSAN.search(texto):
        return None
    return next((tema for patron, tema in _NISSAN_SIN_MENCION if patron.search(texto)), None)


def aplicar_reglas_tono_tema(df, final_topic_map=None, voceros_extra=None, descubrir=True):
    """Aplica las reglas de negocio de arriba sobre Tono, Tema y Subtema.

    Con descubrir=True suma los voceros hallados en el propio dossier (ver
    descubrir_voceros); quedan en df.attrs['voceros_descubiertos'].
    """
    df = df.copy()
    extra = {k: list(v) for k, v in (voceros_extra or {}).items()}
    descubiertos = descubrir_voceros(df, voceros_extra) if descubrir else {}
    for marca, nombres in descubiertos.items():
        extra.setdefault(marca, []).extend(nombres)
    voceros = preparar_voceros(extra)
    tema_voceros = (final_topic_map or {}).get(SUBTEMA_VOCEROS, 'Indefinido')
    if df.empty:
        return df
    no_dup = ~df['is_duplicate'] if 'is_duplicate' in df.columns else pd.Series(True, index=df.index)
    for idx in df.index[no_dup]:
        fila = df.loc[idx]
        titulo, resumen = fila.get('Título', ''), fila.get('Resumen - Aclaracion', '')
        marca = str(fila.get('Menciones - Empresa', '') or '').strip().lower()

        medio = str(fila.get('Tipo de Medio', '') or '')
        # Si la marca solo sale en contenido relacionado ("Lea también"...), el
        # accidente o el delito son de la otra noticia: no se aplican esas reglas
        # (la fila queda en naranja para revisarla; ver marcar_contenido_relacionado).
        cuerpo = fila.get(COL_CUERPO, resumen) if COL_CUERPO in df.columns else resumen
        relacionado = (medio not in ('Radio', 'Televisión')
                       and posible_contenido_relacionado(titulo, cuerpo, marca) is not None)
        tema_otro = tema_no_es_la_marca(marca, titulo, resumen)

        jcl = menciona_juan_carlos_lopez(titulo, resumen, fila.get('Autor - Conductor', ''))

        if marca == 'kia' and menciona_kia_center(titulo, resumen):
            valores = ('No aplica', TEMA_KIA_CENTER, '-')
        elif jcl and marca in _MARCAS_JCL_NO_APLICA:
            valores = ('No aplica', 'Juan Carlos López', '-')
        elif jcl and marca in _MARCAS_JCL_POSITIVO:
            valores = ('Positivo', 'Indefinido', 'Proyecciones - Balances')
        # Si un vocero de la marca participa en la nota (habla o aparece con su
        # cargo), la nota sí aplica aunque trate de un sorteo, un accidente o un
        # delito (regla del 2026-12-20: "Pablo Ortiz, Gerente Nacional de
        # Posventa de Ford Colombia" quedaba en No aplica / Sorteos).
        elif vocero_participa(marca, titulo, resumen, voceros):
            valores = (fila.get('Tono'), tema_voceros, SUBTEMA_VOCEROS)
        # Un programa propio de la marca ("Ford Academy") también hace que aplique:
        # no se usan las reglas de No aplica y queda lo del modelo.
        elif menciona_programa_marca(marca, titulo, resumen):
            valores = None
        elif tema_otro:
            valores = ('No aplica', tema_otro, '-')
        elif es_premio_seguridad(titulo, resumen):
            valores = ('Positivo', (final_topic_map or {}).get(SUBTEMA_PREMIOS, 'Human'), SUBTEMA_PREMIOS)
        elif not relacionado and (es_accidente(titulo, resumen) or accidente_en_frase_de_marca(marca, resumen)):
            valores = ('No aplica', 'Accidentes', '-')
        elif not relacionado and es_delito(titulo, resumen):
            valores = ('No aplica', 'Orden público', '-')
        elif es_sorteo(titulo, resumen):
            valores = ('No aplica', TEMA_SORTEOS, '-')
        elif marca == 'chery' and not jcl and chery_sin_mencion(titulo, resumen):
            valores = ('No aplica', TEMA_CHERY_SIN_MENCION, '-')
        elif marca == 'nissan' and not jcl and tema_nissan_sin_mencion(titulo, resumen):
            valores = ('No aplica', tema_nissan_sin_mencion(titulo, resumen), '-')
        elif detecta_vocero(marca, titulo, resumen, voceros):
            valores = (fila.get('Tono'), tema_voceros, SUBTEMA_VOCEROS)
        elif (marca == 'nissan' and medio == 'Radio'
              and str(fila.get(SUBTEMA_COL, '')).strip() in _SUBTEMAS_A_ACTIVACIONES_NISSAN_RADIO):
            valores = ('Positivo', (final_topic_map or {}).get(SUBTEMA_ACTIVACIONES, 'Indefinido'), SUBTEMA_ACTIVACIONES)
        else:
            valores = None
        if valores is None:
            if str(fila.get(SUBTEMA_COL, '')).strip() not in SUBTEMAS_PROYECCIONES:
                continue
            alternativo = str(fila.get(COL_SUBTEMA_ALTERNATIVO, '') or '').strip()
            if not alternativo or alternativo in SUBTEMAS_PROYECCIONES or alternativo == 'nan':
                alternativo = 'Mención'
            valores = (fila.get('Tono'), (final_topic_map or {}).get(alternativo, 'Indefinido'), alternativo)
        df.loc[idx, ['Tono', 'Tema', SUBTEMA_COL]] = valores
    # Comparaciones entre marcas: solo el Tono (ver tono_comparacion).
    for idx in df.index[no_dup]:
        if str(df.at[idx, 'Tono']).strip() in ('No aplica', 'Duplicada'):
            continue
        tono = tono_comparacion(df.at[idx, 'Menciones - Empresa'] if 'Menciones - Empresa' in df.columns else '',
                                df.at[idx, 'Título'] if 'Título' in df.columns else '',
                                df.at[idx, 'Resumen - Aclaracion'] if 'Resumen - Aclaracion' in df.columns else '')
        if tono:
            df.at[idx, 'Tono'] = tono
    df.attrs['voceros_descubiertos'] = descubiertos
    return df

# ──────────────────────────────────────────────────────────────────────────────
# GENERACIÓN DEL EXCEL DE SALIDA
# ──────────────────────────────────────────────────────────────────────────────
def to_excel(df):
    cols   = [c for c in FINAL_ORDER if c in df.columns]
    df_out = df[cols].copy()

    wb  = Workbook()
    ws  = wb.active
    ws.title = 'Resultado'

    # Se define font_link en negro y sin subrayado
    font_link     = Font(color='000000', underline=None)
    font_header   = Font(bold=True)
    align_left    = Alignment(horizontal='left')
    date_fmt      = 'DD/MM/YYYY'
    fmt_thousands = '#,##0'
    fmt_currency  = '"$"#,##0'

    NUM_COLS = {
        'ID Noticia', 'Nro. Pagina', 'Dimensión', 'Duración - Nro. Caracteres',
        'CPE', 'Tier', 'Audiencia', 'ID Original Retenido'
    }

    ws.append(cols)
    for i, col_name in enumerate(cols, start=1):
        ws.cell(row=1, column=i).font = font_header

    # Tono en naranja claro = posible contenido relacionado (ver
    # marcar_contenido_relacionado). Sin comentario: solo el color (2026-12-14).
    fill_relacionado = PatternFill(fill_type='solid', start_color='F8CBAD', end_color='F8CBAD')
    col_tono = cols.index('Tono') + 1 if 'Tono' in cols else None
    motivos = df[COL_RELACIONADO] if COL_RELACIONADO in df.columns else pd.Series('', index=df.index)

    for idx, row in df_out.iterrows():
        out_row = []
        link_map = {}

        for ci, col_name in enumerate(cols, start=1):
            val = row[col_name]

            if col_name == 'Fecha':
                if pd.notna(val):
                    cv = val.to_pydatetime() if isinstance(val, pd.Timestamp) else val
                else:
                    cv = None

            elif col_name in NUM_COLS:
                # parse_numeric mantiene la precisión real (ej. flotantes con decimales)
                cv = parse_numeric(val)

            elif col_name in ('Link Nota', 'Link (Streaming - Imagen)'):
                if pd.notna(val) and isinstance(val, str) and val.startswith('http'):
                    cv = 'Link'
                    link_map[ci] = val
                else:
                    cv = val if pd.notna(val) else None

            else:
                cv = None if (isinstance(val, float) and np.isnan(val)) else val
                if cv is not None and not isinstance(cv, (int, float, datetime.datetime, datetime.date)):
                    cv = str(cv)

            out_row.append(cv)

        ws.append(out_row)
        cur_row = ws.max_row
        motivo = motivos.get(idx, '')
        if col_tono and isinstance(motivo, str) and motivo:
            celda = ws.cell(row=cur_row, column=col_tono)
            celda.fill = fill_relacionado

        # Aplicar formatos numéricos, de fecha y estilos específicos de celda sin alterar el valor nativo
        for ci, col_name in enumerate(cols, start=1):
            cell = ws.cell(row=cur_row, column=ci)

            # Formato de Fecha
            if col_name == 'Fecha':
                if isinstance(cell.value, (datetime.datetime, datetime.date)):
                    cell.number_format = date_fmt

            # Formato visual numérico nativo de Excel (conservando la precisión exacta por detrás)
            elif cell.value is not None and isinstance(cell.value, (int, float)):
                if col_name in ('Nro. Pagina', 'Dimensión', 'Duración - Nro. Caracteres', 'Tier', 'Audiencia'):
                    cell.number_format = fmt_thousands
                elif col_name == 'CPE':
                    cell.number_format = fmt_currency

        # Hipervínculos
        for ci, url in link_map.items():
            cell = ws.cell(row=cur_row, column=ci)
            cell.hyperlink = url
            cell.font      = font_link
            cell.alignment = align_left

    # Anchos de columna
    for i, col_name in enumerate(cols, start=1):
        letter = ws.cell(row=1, column=i).column_letter
        if col_name in ('Título', 'Resumen - Aclaracion'):
            ws.column_dimensions[letter].width = 50
        elif 'Link' in col_name:
            ws.column_dimensions[letter].width = 15
        else:
            ws.column_dimensions[letter].width = 20

    # Alineación (regla del usuario, 2026-12-14): todo centrado en vertical y a
    # la izquierda; las tres primeras columnas (ID Noticia, Fecha, Hora),
    # centradas también en horizontal. Incluye el encabezado.
    align_centro = Alignment(horizontal='center', vertical='center')
    align_izq_medio = Alignment(horizontal='left', vertical='center')
    for fila in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=len(cols)):
        for cell in fila:
            cell.alignment = align_centro if cell.column <= 3 else align_izq_medio

    out_buf = io.BytesIO()
    wb.save(out_buf)
    return out_buf.getvalue()

# ──────────────────────────────────────────────────────────────────────────────
# INTERFAZ PRINCIPAL
# ──────────────────────────────────────────────────────────────────────────────

# Inicializar session_state
for _k in ("result_1", "result_2"):
    if _k not in st.session_state:
        st.session_state[_k] = None

st.markdown("""
<div class="app-header">
    <div class="badge">Media Intelligence · PKL</div>
    <p>Limpieza, normalización y clasificación automática de dossiers · v1.0</p>
</div>
""", unsafe_allow_html=True)

# Diseño en dos columnas (2026-12-20): a la izquierda los pasos, la carga y el
# botón; a la derecha la guía en pestañas (qué hace la app, Tono en naranja y
# configuración), para aprovechar el ancho y evitar el scroll. En pantallas
# angostas Streamlit apila las columnas.
col_main, col_info = st.columns([1, 1], gap="large")

with col_main:
    st.markdown("""
    <div class="card">
        <div class="card-title">Cómo usar esta herramienta</div>
        <div class="step">
            <div class="step-num">1</div>
            <div class="step-text">Sube el dossier de la <strong>Marca</strong>, el de la
            <strong>Competencia</strong> o los dos (.xlsx exportados de la plataforma). Cada uno se
            procesa por separado y da su propio Excel.</div>
        </div>
        <div class="step">
            <div class="step-num">2</div>
            <div class="step-text">Haz clic en <strong>▶ Procesar</strong>. Al terminar verás cuántas
            filas quedaron, cuántas son duplicadas y cuántas tienen el Tono en naranja.</div>
        </div>
        <div class="step">
            <div class="step-num">3</div>
            <div class="step-text">Descarga el Excel y revisa primero las celdas de <strong>Tono en
            naranja</strong> (posible contenido relacionado) y las notas en <strong>No aplica</strong>.</div>
        </div>
    </div>
    """, unsafe_allow_html=True)


    # Uploaders
    st.markdown('<div class="card-title">Carga de Dossiers</div>', unsafe_allow_html=True)

    col_up1, col_up2 = st.columns(2)

    with col_up1:
        st.markdown("**Dossier 1 · Marca**")
        file_1 = st.file_uploader(
            "Dossier Marca",
            type=["xlsx"],
            accept_multiple_files=False,
            label_visibility="collapsed",
            key="uploader_1",
        )
        if file_1:
            st.markdown(
                f'<div class="file-status ok">✓ {file_1.name}</div>',
                unsafe_allow_html=True,
            )
        else:
            st.markdown(
                '<div class="file-status missing">⚠ Sin archivo</div>',
                unsafe_allow_html=True,
            )

    with col_up2:
        st.markdown("**Dossier 2 · Competencia** *(opcional)*")
        file_2 = st.file_uploader(
            "Dossier Competencia",
            type=["xlsx"],
            accept_multiple_files=False,
            label_visibility="collapsed",
            key="uploader_2",
        )
        if file_2:
            st.markdown(
                f'<div class="file-status ok">✓ {file_2.name}</div>',
                unsafe_allow_html=True,
            )
        else:
            st.markdown(
                '<div class="file-status missing">⚠ Sin archivo</div>',
                unsafe_allow_html=True,
            )


    files_loaded = [(file_1, "Marca", "result_1"), (file_2, "Competencia", "result_2")]
    files_loaded = [(f, lbl, key) for f, lbl, key in files_loaded if f is not None]
    n_files = len(files_loaded)

    start_clicked = st.button(
        f"▶  Procesar {n_files} dossier{'s' if n_files != 1 else ''}",
        disabled=n_files == 0,
        type="primary",
    )


with col_info:
    st.markdown('<div class="card-title">Guía</div>', unsafe_allow_html=True)
    tab_hace, tab_naranja, tab_config = st.tabs(["⚙️ Qué hace", "🟧 Tono en naranja", "📋 Configuración"])
    with tab_hace:
        with st.container(height=520, border=False):
            st.markdown("""
            1. **Normaliza** fechas, medios, región, tipo de medio, links, CPE y audiencia.
            2. **Una fila por marca:** si una nota trae varias marcas en Menciones, sale una fila
               para cada una, con la marca ya limpia ("JMC - Corrección" → JMC, "General Motors" → Chevrolet).
            3. **Resumen por marca:** el Resumen - Aclaracion de cada fila son las frases del texto
               completo (CuerpoEs) que nombran su marca, con la frase de antes y la de después. Si
               habla un vocero de la marca, su frase va primero. Si el texto es corto o no nombra la
               marca, queda completo; si la nota no trae texto, se usa el título. Ninguna fila queda
               sin resumen.
            4. **Duplicadas:** marca como *Duplicada* las notas repetidas de la misma marca.
            5. **Tono y Subtema** con el modelo entrenado, analizando el título y ese resumen.
            6. **Reglas que corrigen al modelo:**
               - **No aplica / Accidentes:** choques, volcamientos, atropellos, incendios,
                 inundaciones, socavones.
               - **No aplica / Orden público:** robos, hurtos, capturas, agresiones, homicidios,
                 ataques, carros bomba.
               - **No aplica / Sorteos**, **Kia Center** (la arena de Orlando) y **Juan Carlos López**.
               - **No aplica** cuando la mención no es de la marca: Chery sin nombrar a Chery
                 (Changan/Deepal), Nissan sin nombrar a Nissan (José Clopatofsky, New Holland,
                 Grupo Vardí, Sedanes), MG como miligramos o Mayor General, "volvó" por Volvo,
                 Nikola Tesla.
               - **Proyecciones - Balances** solo si habla un vocero de la marca de la fila (por
                 nombre o por cargo); si no, la nota toma el siguiente tema del modelo. Si el vocero
                 participa en la nota (habla o aparece con su cargo), la nota **sí aplica** aunque
                 trate de un sorteo, un accidente o un delito. Lo mismo con un programa propio de la
                 marca, como **Ford Academy**.
               - **Positivo / Premios y Reconocimientos:** Latin NCAP, Euro NCAP o IIHS con 4 o 5 estrellas.
               - **Comparaciones:** "Hyundai Ioniq 5 supera a Nissan Ariya" → Positivo para la que
                 gana, Neutro para la que pierde.
               - **Nissan en radio** (segmentos con los oyentes) → Positivo / Activaciones locales de marca.
            7. **Excel de salida:** todo centrado en vertical y a la izquierda; ID Noticia, Fecha y
               Hora, centradas.
            """)

    with tab_naranja:
        with st.container(height=520, border=False):
            st.markdown("""
            La celda **Tono** se pinta de naranja cuando la marca de la fila **solo aparece en
            contenido de otra noticia**. Es un aviso para revisar si es *contenido relacionado*: la
            clasificación no cambia y la celda no lleva comentario.

            Se pinta en dos casos:

            1. **"Lea también" o contenido relacionado:** la marca va después de rótulos como "Lea
               también", "Relacionado", "Le puede interesar", "Vea también", "Otras noticias" o
               "Valora te recomienda", en la misma línea o con el rótulo solo en la línea de arriba.
               *Ejemplo:* "RELACIONADO. Denuncian robo a un Tesla en La Macarena…" dentro de una nota
               sobre un robo a un banco.
            2. **Robapantalla de otra nota:** un titular de otra noticia metido en medio del texto
               (10 palabras o más, sin punto final y sin viñeta).
               *Ejemplo:* "Tesla rebaja el precio de sus carros en Colombia…" dentro de una nota sobre
               la prima navideña.

            **Nunca se pintan:** notas con la marca en el título, notas de radio y televisión,
            boletines de titulares (aunque la marca salga en una viñeta), pies de foto cortos
            ("Kia Seltos 1.6 T-GDi 180 CV Drive, prueba") ni notas donde la marca aparece al menos
            una vez fuera de esos casos.

            Además, una nota en naranja no se manda a Accidentes ni a Orden público: el accidente o
            el delito son de la otra noticia.
            """)

    with tab_config:
        with st.container(height=520, border=False):
            st.markdown("""
            La configuración ya **no** se lee desde `Configuracion.xlsx`, sino desde 4 hojas de
            Google Sheets publicadas como CSV. Cada URL se guarda en Secrets con estas claves:

            - **Regiones** → `REGIONES_CSV_URL`  
              Col. A: Medio · Col. B: Región
            - **Internet** → `INTERNET_CSV_URL`  
              Col. A: Medio Original · Col. B: Medio Mapeado
            - **Menciones** → `MENCIONES_CSV_URL`  
              Col. A: Mención Original · Col. B: Mención Mapeada
            - **Mapa_Temas** → `MAPA_TEMAS_CSV_URL`  
              Col. A: Temas Generales - Tema · Col. B: Tema
            - **Voceros** *(opcional)* → `VOCEROS_CSV_URL`  
              Col. A: Marca · Col. B: Nombre del vocero

            La hoja `Voceros` es opcional: suma nombres de CEOs, gerentes y voceros por marca
            (además de los fijos en el código) para marcar sus notas en **Proyecciones - Balances**.

            Para publicar cada hoja: **Archivo > Compartir > Publicar en la web**, eliges la hoja
            específica, formato **CSV**, y copias la URL resultante (tipo
            `.../pub?gid=XXXX&single=true&output=csv`) en `.streamlit/secrets.toml` o en la sección
            Secrets de Streamlit Cloud.
            """)


# Espacio reservado para descargas
download_area = st.empty()

# Procesamiento
if start_clicked and files_loaded:
    st.session_state["result_1"] = None
    st.session_state["result_2"] = None

    for f, label, state_key in files_loaded:
        st.markdown(f"### {label} — `{f.name}`")
        st.markdown("<hr>", unsafe_allow_html=True)

        progress_bar = st.progress(0, text="Iniciando proceso...")

        # 1. Carga de recursos
        progress_bar.progress(5, text="Paso 1 / 7 — Cargando modelos PKL y configuración de Google Sheets...")
        sentiment_pipeline, topic_pipeline = load_ml_models()

        try:
            region_map, internet_map, mention_map, final_topic_map = load_config_from_sheets()
        except Exception as e:
            st.error(f"**Error al cargar la configuración desde Google Sheets:** {e}")
            continue

        # 2. Carga y normalización
        progress_bar.progress(15, text="Paso 2 / 7 — Leyendo Dossier y normalizando estructura...")
        try:
            wb = load_dossier_workbook(f, data_only=True)
            df = read_and_normalize_dossier(wb.active, region_map, internet_map)
        except Exception as e:
            st.error(
                f"**No se pudo leer el archivo `{f.name}`.** "
                "Algunos exports (Brandwatch/Excel) traen XML de relaciones "
                f"roto y openpyxl no puede abrirlos. {e}"
            )
            continue

        try:
            if df["Fecha"].isna().any():
                st.warning("⚠️ Algunas fechas no se pudieron convertir. Revisa el archivo original.")

            # 3. Menciones
            progress_bar.progress(28, text="Paso 3 / 7 — Expandiendo filas por menciones (;)...")
            df = expand_menciones(df)

            progress_bar.progress(35, text="Paso 4 / 7 — Aplicando mapeos de menciones...")
            df = apply_mention_map(df, mention_map)
            try:
                voceros_extra = load_voceros_from_sheets()
            except Exception:
                voceros_extra = {}
            df = aplicar_extracto_marca(df, voceros_extra)

            # 4. Duplicados
            progress_bar.progress(45, text="Paso 4b / 7 — Detectando duplicados de forma optimizada...")
            df = detect_duplicates(df)

            # 5. Inteligencia Artificial
            df = classify_with_pkl(df, sentiment_pipeline, topic_pipeline, final_topic_map, progress_bar)
            df = aplicar_reglas_tono_tema(df, final_topic_map, voceros_extra)
            df = marcar_contenido_relacionado(df)
            relacionados_count = int((df[COL_RELACIONADO] != '').sum())
            voceros_descubiertos = df.attrs.get('voceros_descubiertos', {})

            # 6. Salida
            progress_bar.progress(95, text="Paso 7 / 7 — Generando archivo de salida...")
            excel_data   = to_excel(df)
            filename     = f"Dossier_{label}_{datetime.datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
            total        = len(df)
            dups_count   = int(df["is_duplicate"].sum())
            unique_count = total - dups_count

            progress_bar.progress(100, text="✓ Proceso completado")

            st.session_state[state_key] = {
                "data":     excel_data,
                "filename": filename,
                "label":    label,
                "total":    total,
                "unique":   unique_count,
                "dups":     dups_count,
                "voceros":  voceros_descubiertos,
            }

            st.markdown(f"""
            <div class="success-banner">
                <div class="icon">⚡</div>
                <div class="text">
                    <strong>{label} — Proceso finalizado correctamente</strong>
                    <span>{total:,} filas · {unique_count:,} únicas · {dups_count:,} duplicadas · {relacionados_count:,} con Tono en naranja (posible contenido relacionado)</span>
                </div>
            </div>
            """, unsafe_allow_html=True)

            st.markdown(f"""
            <div class="metrics-row">
                <div class="metric-card">
                    <div class="metric-value">{total:,}</div>
                    <div class="metric-label">Filas totales</div>
                </div>
                <div class="metric-card accent">
                    <div class="metric-value">{unique_count:,}</div>
                    <div class="metric-label">Noticias únicas</div>
                </div>
                <div class="metric-card muted">
                    <div class="metric-value">{dups_count:,}</div>
                    <div class="metric-label">Duplicadas</div>
                </div>
            </div>
            """, unsafe_allow_html=True)

            if voceros_descubiertos:
                with st.expander(f"🗣️ Voceros detectados en {label} (se marcaron en Proyecciones - Balances)"):
                    st.caption("Hallados en este dossier por nombre + cargo + marca. "
                               "Si alguno se repite, agrégalo a la hoja Voceros para los próximos dossiers.")
                    st.dataframe(
                        pd.DataFrame([{"Marca": m, "Vocero": n}
                                      for m, ns in sorted(voceros_descubiertos.items()) for n in ns]),
                        hide_index=True, use_container_width=True,
                    )
        except Exception as e:
            st.error(f"**Error al procesar `{f.name}`:** {e}")
            continue

# Render de botones de descarga
res1 = st.session_state.get("result_1")
res2 = st.session_state.get("result_2")

if res1 or res2:
    with download_area.container():
        st.markdown('<div class="card-title">Descargas</div>', unsafe_allow_html=True)
        dl_col1, dl_col2 = st.columns(2)

        with dl_col1:
            if res1:
                st.download_button(
                    label=f"⬇ Descargar {res1['label']}",
                    data=res1["data"],
                    file_name=res1["filename"],
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="dl_final_1",
                )

        with dl_col2:
            if res2:
                st.download_button(
                    label=f"⬇ Descargar {res2['label']}",
                    data=res2["data"],
                    file_name=res2["filename"],
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="dl_final_2",
                )
