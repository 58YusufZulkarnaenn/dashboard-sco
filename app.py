import streamlit as st
import pandas as pd
import altair as alt
import glob
import os
import base64
import html
import requests
from header_photo_data import HEADER_PHOTO_B64
from streamlit_lottie import st_lottie
import sqlite3

# IMPORT DARI FILE BARU (PPT GENERATOR)
from ppt_builder import render_ppt_report_page

# ==========================================
# 1. PREMIUM DESIGN SYSTEM — KP GRAND TARUMA
# ==========================================
st.set_page_config(page_title="Dashboard SCO | KP Grand Taruma", page_icon="📦", layout="wide")

# Palet chart: evergreen, champagne, slate, dan sage.
# Sengaja dibuat tenang agar data menjadi fokus utama.
BRAND_TEAL = "#47786B"
BRAND_TEAL_DARK = "#315E53"
BRAND_GOLD = "#B8945B"
BRAND_CYAN = "#688A94"
BRAND_WHITE = "#F7F5F0"
BRAND_CATEGORICAL = [
    BRAND_TEAL, BRAND_GOLD, BRAND_CYAN, "#849B8F",
    "#A7B9AD", "#C58E78", "#7893A2", "#9B8C78"
]
BRAND_SEQUENTIAL = ["#DCE8E1", "#B9CEC2", "#8EAF9F", "#648C7B", "#3F6E60"]
BRAND_SEQUENTIAL_GOLD = ["#F0E7D8", "#E2D0B1", "#D1B78D", "#B8945B", "#8F6F43"]


def add_custom_css():
    st.markdown(r"""
    <style>
    @import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700;800&display=swap');

    :root {
        --canvas: #F3F2ED;
        --surface: #FFFFFF;
        --surface-soft: #F8F7F3;
        --ink: #24332F;
        --muted: #74817B;
        --line: #E5E5DE;
        --forest: #1D3932;
        --forest-2: #28483F;
        --brass: #B8945B;
        --sage: #47786B;
        --danger: #B86F65;
        --radius: 15px;
    }

    html, body, [class*="css"], [data-testid="stAppViewContainer"] {
        font-family: 'DM Sans', 'Segoe UI', sans-serif !important;
    }
    .stApp, [data-testid="stAppViewContainer"] {
        background: var(--canvas) !important;
        color: var(--ink) !important;
    }
    [data-testid="stHeader"] {
        background: rgba(243,242,237,.88) !important;
        backdrop-filter: blur(10px);
    }
    [data-testid="stToolbar"] { right: 1.25rem; }
    .main .block-container {
        max-width: 1680px;
        padding: 2rem 2.6rem 3rem;
    }
    @media (max-width: 900px) {
        .main .block-container { padding: 1.2rem 1rem 2rem; }
    }

    /* Typography: clean, editorial, and restrained */
    h1, h2, h3, h4 {
        color: var(--ink) !important;
        font-family: 'DM Sans', sans-serif !important;
        letter-spacing: -0.035em !important;
        font-weight: 700 !important;
    }
    h1 { font-size: clamp(1.8rem, 2.2vw, 2.45rem) !important; }
    h2 { font-size: 1.55rem !important; }
    h3 { font-size: 1.18rem !important; }
    p, label, .stMarkdown, [data-testid="stCaptionContainer"] {
        color: var(--ink);
    }
    [data-testid="stCaptionContainer"] p,
    .stCaption, small { color: var(--muted) !important; }
    a { color: var(--sage) !important; }
    hr {
        border: none !important;
        border-top: 1px solid var(--line) !important;
        margin: 1.55rem 0 !important;
    }

    /* Sidebar: deep evergreen, no glass effects */
    [data-testid="stSidebar"] {
        background: var(--forest) !important;
        border-right: 1px solid rgba(255,255,255,.07);
    }
    [data-testid="stSidebar"] > div:first-child { background: var(--forest) !important; }
    [data-testid="stSidebar"] [data-testid="stMarkdownContainer"],
    [data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p,
    [data-testid="stSidebar"] label,
    [data-testid="stSidebar"] h1,
    [data-testid="stSidebar"] h2,
    [data-testid="stSidebar"] h3,
    [data-testid="stSidebar"] .stCaption {
        color: #E7ECE7 !important;
    }
    [data-testid="stSidebar"] [data-testid="stImage"] {
        display: flex; justify-content: center; padding: .4rem 0 .7rem;
    }
    [data-testid="stSidebar"] img {
        max-width: 76px; border-radius: 12px; opacity: .95;
        filter: drop-shadow(0 5px 12px rgba(0,0,0,.18));
    }
    [data-testid="stSidebar"] hr {
        border-top-color: rgba(255,255,255,.13) !important;
        margin: 1.1rem 0 !important;
    }
    [data-testid="stSidebar"] [data-baseweb="select"] > div,
    [data-testid="stSidebar"] [data-baseweb="input"] > div,
    [data-testid="stSidebar"] [data-baseweb="textarea"] > div {
        background: #27483F !important;
        border: 1px solid #3B5D53 !important;
        border-radius: 10px !important;
        color: #F5F6F2 !important;
    }
    [data-testid="stSidebar"] input,
    [data-testid="stSidebar"] [data-baseweb="select"] *,
    [data-testid="stSidebar"] [data-baseweb="tag"] {
        color: #F5F6F2 !important;
    }
    [data-testid="stSidebar"] [data-testid="stRadio"] label {
        color: #E7ECE7 !important;
    }

    /* Metric cards: flat white surface with fine border */
    [data-testid="stMetric"] {
        background: var(--surface) !important;
        border: 1px solid var(--line) !important;
        border-radius: var(--radius) !important;
        padding: 1.15rem 1.25rem !important;
        box-shadow: 0 2px 8px rgba(30,48,41,.035) !important;
        min-height: 116px;
        transition: border-color .18s ease, box-shadow .18s ease;
    }
    [data-testid="stMetric"]:hover {
        border-color: #CFCFC4 !important;
        box-shadow: 0 5px 16px rgba(30,48,41,.07) !important;
        transform: none !important;
    }
    [data-testid="stMetricLabel"] {
        color: var(--muted) !important;
        font-size: .76rem !important;
        line-height: 1.35 !important;
        font-weight: 700 !important;
        letter-spacing: .055em !important;
        text-transform: uppercase;
    }
    [data-testid="stMetricValue"] {
        color: var(--forest) !important;
        font-size: clamp(1.22rem, 1.7vw, 1.75rem) !important;
        line-height: 1.25 !important;
        font-weight: 700 !important;
        letter-spacing: -.035em !important;
    }
    [data-testid="stMetricDelta"] { font-size: .78rem !important; font-weight: 600 !important; }

    /* Navigation tabs */
    .stTabs [data-baseweb="tab-list"] {
        gap: .25rem !important;
        background: transparent !important;
        border-bottom: 1px solid var(--line) !important;
        padding: 0 .15rem !important;
    }
    .stTabs [data-baseweb="tab"] {
        background: transparent !important;
        color: #78847E !important;
        border: none !important;
        border-radius: 9px 9px 0 0 !important;
        padding: .78rem .95rem !important;
        font-size: .83rem !important;
        font-weight: 600 !important;
        transition: color .18s ease, background .18s ease;
    }
    .stTabs [data-baseweb="tab"]:hover {
        color: var(--forest) !important;
        background: #EAEDE7 !important;
    }
    .stTabs [aria-selected="true"] {
        color: var(--forest) !important;
        background: #E6ECE6 !important;
        box-shadow: inset 0 -2px 0 var(--brass) !important;
    }
    .stTabs [data-baseweb="tab-highlight"] { background: var(--brass) !important; }
    .stTabs [data-baseweb="tab-border"] { background: var(--line) !important; }

    /* Insight panels */
    .insight-box {
        background: #F8F5EE;
        border: 1px solid #E9E1D2;
        border-left: 3px solid var(--brass);
        border-radius: 12px;
        padding: 1rem 1.2rem;
        margin: .35rem 0 1.25rem;
        color: #48534D;
        font-size: .93rem;
        line-height: 1.7;
        box-shadow: 0 2px 7px rgba(38,48,42,.025);
    }
    .insight-box b { color: var(--forest); }
    .insight-box.insight-warning {
        background: #F8F1EF;
        border-color: #EEDBD6;
        border-left-color: var(--danger);
    }

    /* Charts and map surfaces */
    [data-testid="stVegaLiteChart"],
    [data-testid="stArrowVegaLiteChart"] {
        background: var(--surface) !important;
        border: 1px solid var(--line) !important;
        border-radius: var(--radius) !important;
        padding: .55rem .65rem !important;
        box-shadow: 0 2px 8px rgba(30,48,41,.025) !important;
    }
    [data-testid="stDeckGlJsonChart"] {
        border-radius: var(--radius) !important;
        overflow: hidden;
        border: 1px solid var(--line) !important;
        box-shadow: 0 3px 12px rgba(30,48,41,.06) !important;
    }

    /* Tables */
    [data-testid="stDataFrame"],
    [data-testid="stTable"] {
        background: var(--surface) !important;
        border: 1px solid var(--line) !important;
        border-radius: 12px !important;
        overflow: hidden;
        box-shadow: 0 2px 8px rgba(30,48,41,.025) !important;
    }
    [data-testid="stDataFrame"] [role="columnheader"] {
        background: #F4F5F1 !important;
        color: #53615A !important;
        font-weight: 700 !important;
    }

    /* Inputs and selection controls */
    [data-baseweb="select"] > div,
    [data-baseweb="input"] > div,
    [data-baseweb="textarea"] > div,
    [data-testid="stDateInput"] input,
    [data-testid="stNumberInput"] input {
        background: var(--surface) !important;
        border: 1px solid #DCDDD5 !important;
        border-radius: 9px !important;
        color: var(--ink) !important;
    }
    [data-baseweb="select"] > div:focus-within,
    [data-baseweb="input"] > div:focus-within {
        border-color: var(--sage) !important;
        box-shadow: 0 0 0 1px var(--sage) !important;
    }
    [data-testid="stMultiSelect"] [data-baseweb="tag"] {
        background: #E7EEE8 !important;
        border-radius: 6px !important;
    }
    [data-testid="stMultiSelect"] [data-baseweb="tag"] * { color: var(--forest) !important; }

    /* Buttons */
    .stButton > button, .stDownloadButton > button,
    [data-testid="stFormSubmitButton"] > button {
        background: var(--forest) !important;
        color: #FFFFFF !important;
        border: 1px solid var(--forest) !important;
        border-radius: 9px !important;
        padding: .58rem 1rem !important;
        font-weight: 700 !important;
        letter-spacing: .005em;
        box-shadow: none !important;
        transition: background .18s ease, border-color .18s ease, transform .18s ease;
    }
    .stButton > button:hover, .stDownloadButton > button:hover,
    [data-testid="stFormSubmitButton"] > button:hover {
        background: var(--forest-2) !important;
        border-color: var(--forest-2) !important;
        transform: translateY(-1px);
    }
    .stButton > button:focus, .stDownloadButton > button:focus {
        box-shadow: 0 0 0 2px rgba(184,148,91,.25) !important;
    }

    /* Alerts, expanders, and toast */
    [data-testid="stAlert"] {
        border-radius: 11px !important;
        border: 1px solid var(--line) !important;
    }
    [data-testid="stExpander"] {
        background: var(--surface) !important;
        border: 1px solid var(--line) !important;
        border-radius: 11px !important;
    }
    [data-testid="stToast"] {
        background: #203B34 !important;
        border: 1px solid #3F6257 !important;
        border-radius: 10px !important;
        color: #FFFFFF !important;
    }

    /* Hero header and footer */
    .hero-panel {
        position: relative;
        width: 100%;
        min-height: 245px;
        display: flex;
        align-items: center;
        padding: 2.65rem 3rem;
        margin: .1rem 0 1.65rem;
        border-radius: 17px;
        background-size: cover;
        background-position: center 80%; /* dikembalikan ke crop foto asli dashboard */
        border: 1px solid rgba(255,255,255,.22);
        box-shadow: 0 12px 30px rgba(25,43,36,.13);
        overflow: hidden;
    }
    .hero-content { position: relative; z-index: 1; max-width: 760px; }
    .hero-kicker {
        display: flex; align-items: center; gap: .55rem;
        color: #D7C5A4; font-size: .72rem; font-weight: 700;
        letter-spacing: .16em; text-transform: uppercase;
        margin-bottom: 1rem;
    }
    .hero-kicker-dot {
        width: 7px; height: 7px; border-radius: 50%;
        background: #C5A36D; display: inline-block;
    }
    .hero-title {
        color: #FFFFFF !important; font-size: clamp(2rem, 3.2vw, 3.15rem);
        line-height: 1.08; letter-spacing: -.055em;
        font-weight: 700; margin: 0;
    }
    .hero-description {
        color: rgba(246,247,241,.86); font-size: .98rem;
        line-height: 1.65; margin-top: .9rem;
    }
    .hero-meta {
        display: flex; align-items: center; gap: .7rem;
        flex-wrap: wrap; margin-top: 1.25rem;
        color: rgba(246,247,241,.78); font-size: .79rem;
    }
    .hero-pill {
        display: inline-flex; align-items: center;
        color: #F7F2E7; background: rgba(184,148,91,.2);
        border: 1px solid rgba(215,191,151,.48);
        border-radius: 999px; padding: .32rem .75rem;
        font-size: .72rem; font-weight: 700; letter-spacing: .07em;
        text-transform: uppercase;
    }
    .app-footer {
        text-align: center; color: var(--muted);
        padding: 1.7rem .5rem .4rem; font-size: .78rem;
        border-top: 1px solid var(--line); margin-top: 2.5rem;
        line-height: 1.8;
    }
    .app-footer b { color: var(--forest); font-weight: 700; }

    @media (max-width: 700px) {
        .hero-panel { min-height: 230px; padding: 1.65rem 1.35rem; }
        .hero-description { font-size: .88rem; }
        .stTabs [data-baseweb="tab"] { padding: .65rem .7rem !important; }
    }
    </style>
    """, unsafe_allow_html=True)



add_custom_css()

# ==========================================
# ANIMASI LOTTIE
# ==========================================
@st.cache_data
def load_lottieurl(url: str):
    try:
        r = requests.get(url, timeout=5)
        if r.status_code != 200:
            return None
        return r.json()
    except Exception:
        return None

lottie_empty = load_lottieurl("https://lottie.host/8c0678a3-2c1b-4171-af63-1463132e01df/p3F2Q1MTh5.json")


# ==========================================
# 2. TEMA ALTAIR GLOBAL — PREMIUM LIGHT
# ==========================================
def altair_premium_theme():
    return {
        "config": {
            "background": "transparent",
            "view": {"stroke": "transparent"},
            "font": "DM Sans",
            "axis": {
                "labelColor": "#74817B",
                "titleColor": "#65736C",
                "gridColor": "#E9EBE5",
                "domainColor": "#D9DED7",
                "tickColor": "#D9DED7",
                "labelFontSize": 11,
                "titleFontSize": 11,
                "titleFontWeight": 600
            },
            "legend": {
                "labelColor": "#65736C",
                "titleColor": "#43534B",
                "labelFontSize": 11,
                "titleFontSize": 11
            },
            "title": {"color": "#24332F", "font": "DM Sans", "fontSize": 13},
            "range": {
                "category": BRAND_CATEGORICAL,
                "heatmap": BRAND_SEQUENTIAL,
                "ramp": BRAND_SEQUENTIAL
            }
        }
    }


alt.themes.register("premium_light", altair_premium_theme)
alt.themes.enable("premium_light")

# ==========================================
# NOTIFIKASI TOAST (Hanya muncul sekali saat web di-load)
# ==========================================
if 'welcome_toast' not in st.session_state:
    st.toast('🚀 Selamat datang di Dashboard KP Grand Taruma! Memuat data analitik...', icon='🔥')
    st.session_state['welcome_toast'] = True

# ==========================================
# FUNGSI KELOLA DATA & STANDARISASI
# ==========================================
def clean_destination(dest, kpi_type):
    if pd.isna(dest) or str(dest).strip() == "-" or str(dest).strip() == "":
        return "-"
    dest_str = str(dest).strip().upper()
    
    if kpi_type == "Cashless":
        code = dest_str[:3]
        mapping = {
            'CGK': 'JAKARTA', 'BKI': 'BEKASI', 'BOO': 'BOGOR', 'DPK': 'DEPOK', 'TGR': 'TANGERANG',
            'BDO': 'BANDUNG', 'SMI': 'SUKABUMI', 'SOC': 'SOLO', 'SRG': 'SEMARANG', 'JOG': 'YOGYAKARTA',
            'SUB': 'SURABAYA', 'MLG': 'MALANG', 'DPS': 'BALI', 'KNO': 'MEDAN', 'MES': 'MEDAN',
            'PDG': 'PADANG', 'PKU': 'PEKANBARU', 'PLM': 'PALEMBANG', 'BPN': 'BALIKPAPAN',
            'BJM': 'BANJARMASIN', 'PNK': 'PONTIANAK', 'UPG': 'MAKASSAR', 'MDC': 'MANADO',
            'BTJ': 'BANDA ACEH', 'MGL': 'MAGELANG', 'TKG': 'BANDAR LAMPUNG', 'CBN': 'CIREBON',
            'KDI': 'KENDARI', 'AMQ': 'AMBON', 'DJJ': 'JAYAPURA', 'TRK': 'TARAKAN'
        }
        return mapping.get(code, code)
    else:
        return dest_str.split(',')[0].strip()

def _get_db_mtime(path="dashboard_sco.db"):
    try:
        return os.path.getmtime(path)
    except OSError:
        return None

@st.cache_data
def load_data_from_db(db_mtime=None):
    try:
        conn = sqlite3.connect('dashboard_sco.db', check_same_thread=False)
    except Exception:
        return pd.DataFrame(), pd.DataFrame()

    try:
        df_master = pd.read_sql_query("SELECT * FROM transaksi", conn)
        if not df_master.empty and 'Date' in df_master.columns:
            df_master['Date'] = pd.to_datetime(df_master['Date'], errors='coerce')
    except Exception:
        df_master = pd.DataFrame()

    try:
        df_rata2 = pd.read_sql_query("SELECT * FROM hari_kerja", conn)
    except Exception:
        df_rata2 = pd.DataFrame()

    conn.close()
    return df_master, df_rata2

def format_rupiah(val):
    return f"Rp {val:,.0f}".replace(",", ".")

def _to_date(x):
    if hasattr(x, "date") and callable(getattr(x, "date", None)):
        try:
            return x.date()
        except (AttributeError, TypeError):
            return x
    return x

def _parse_date_range(value):
    if isinstance(value, (tuple, list)):
        if len(value) == 2:
            return (value[0], value[1])
        if len(value) == 1:
            return (value[0], value[0])
        return None
    return (value, value)

def style_top_row(df):
    if df is None or df.empty:
        return df

    def _highlight(row):
        if row.name == df.index[0]:
            return ['background-color: rgba(184, 148, 91, 0.14); font-weight: 700;'] * len(row)
        return [''] * len(row)

    return df.style.apply(_highlight, axis=1)

# ==========================================
# FITUR: ANALISA FAKTOR REVENUE
# ==========================================
WARNA_TURUN = "#B86F65"

def rupiah_selisih(val):
    tanda = "+" if val > 0.5 else "-" if val < -0.5 else ""
    return f"{tanda}{format_rupiah(abs(val))}"

def teks_persen(lama, baru):
    if lama == 0:
        return "n/a"
    return f"{(baru - lama) / abs(lama) * 100:+.1f}%"

def ringkas_periode(df):
    resi = len(df)
    rev = float(df['Revenue'].sum()) if 'Revenue' in df.columns else 0.0
    return {'resi': resi, 'rev': rev, 'avg': rev / resi if resi else 0}

def banding_dimensi(df_a, df_b, kolom):
    def _agg(df, label):
        kunci = (df[kolom].fillna('-').astype(str).str.strip()
                 .replace({'': '-', '-': '(Tidak diisi)'}))
        return (df.groupby(kunci)['Revenue']
                .agg(['sum', 'size'])
                .rename(columns={'sum': f'Rev {label}', 'size': f'Resi {label}'}))
    hasil = _agg(df_a, 'A').join(_agg(df_b, 'B'), how='outer').fillna(0)
    hasil['Selisih Rev'] = hasil['Rev B'] - hasil['Rev A']
    hasil['Selisih Resi'] = hasil['Resi B'] - hasil['Resi A']
    hasil.index.name = kolom
    return hasil.reset_index().sort_values('Selisih Rev')

def tampil_dimensi(df_a, df_b, kolom, label):
    data = banding_dimensi(df_a, df_b, kolom)

    if kolom == 'Customer':
        def _status(r):
            if r['Customer'] == '(Tidak diisi)':
                return '-'
            if r['Resi A'] == 0:
                return '🆕 Baru di B'
            if r['Resi B'] == 0:
                return '⚠️ Tidak order di B'
            if r['Selisih Rev'] > 0:
                return '📈 Naik'
            if r['Selisih Rev'] < 0:
                return '📉 Turun'
            return 'Tetap'
        data['Status'] = data.apply(_status, axis=1)

    top = data[data['Selisih Rev'] != 0]
    top = top.loc[top['Selisih Rev'].abs().sort_values(ascending=False).head(10).index]
    if top.empty:
        st.info(f"Tidak ada perubahan revenue per {label}.")
    else:
        chart = alt.Chart(top).mark_bar(cornerRadius=4).encode(
            x=alt.X('Selisih Rev:Q', title='Selisih Revenue B - A (Rp)'),
            y=alt.Y(f'{kolom}:N', sort=alt.SortField('Selisih Rev', order='descending'), title=label),
            color=alt.condition(alt.datum['Selisih Rev'] > 0, alt.value(BRAND_TEAL), alt.value(WARNA_TURUN)),
            tooltip=[f'{kolom}:N', 'Rev A:Q', 'Rev B:Q', 'Selisih Rev:Q', 'Resi A:Q', 'Resi B:Q']
        ).properties(height=max(150, 34 * len(top)))
        st.altair_chart(chart, use_container_width=True)

    tabel = data.copy().rename(columns={kolom: label})
    for c in ['Resi A', 'Resi B', 'Selisih Resi']:
        tabel[c] = tabel[c].astype(int)
    for c in ['Rev A', 'Rev B']:
        tabel[c] = tabel[c].apply(format_rupiah)
    tabel['Selisih Rev'] = tabel['Selisih Rev'].apply(rupiah_selisih)
    st.caption("Tabel diurutkan dari penurunan terbesar ke kenaikan terbesar.")
    st.dataframe(tabel, use_container_width=True, hide_index=True)

def render_analisa_faktor(df_sumber):
    st.header("🔍 Analisa Faktor Revenue SCO")
    st.markdown("<p style='color:#74817B !important;'>Bandingkan dua periode untuk gabungan semua KPI (Cash + Cashless). Halaman ini <b>tidak terpengaruh filter Sidebar</b>.</p>", unsafe_allow_html=True)

    if df_sumber is None or df_sumber.empty:
        st.info("Belum ada data.")
        return

    df_all = df_sumber.dropna(subset=['Date', 'SCO']).copy()
    if df_all.empty:
        st.info("Belum ada data dengan Date dan SCO yang terisi.")
        return

    df_all['Date_Only'] = df_all['Date'].dt.date
    data_min, data_max = df_all['Date_Only'].min(), df_all['Date_Only'].max()

    akhir = pd.Timestamp(data_max)
    awal_b = akhir.replace(day=1)
    awal_a = awal_b - pd.DateOffset(months=1)
    akhir_a = awal_b - pd.Timedelta(days=1)
    if not akhir.is_month_end:
        akhir_a = awal_a.replace(day=min(akhir.day, akhir_a.day))
    def_a = (awal_a.date(), akhir_a.date())
    def_b = (awal_b.date(), data_max)
    batas_min = min(data_min, def_a[0])
    batas_max = max(data_max, def_b[1])

    f1, f2 = st.columns(2)
    periode_a = f1.date_input(
        "📅 Periode A (pembanding)", value=def_a,
        min_value=batas_min, max_value=batas_max, key="faktor_periode_a"
    )
    periode_b = f2.date_input(
        "📅 Periode B (yang dianalisa)", value=def_b,
        min_value=batas_min, max_value=batas_max, key="faktor_periode_b"
    )
    pilih_sco = st.multiselect(
        "👨‍💼 Filter SCO (kosongkan = semua)",
        options=sorted(df_all['SCO'].astype(str).unique()), key="faktor_sco"
    )

    rng_a = _parse_date_range(periode_a)
    rng_b = _parse_date_range(periode_b)
    if rng_a is None or rng_b is None or len(rng_a) != 2 or len(rng_b) != 2:
        st.info("Pilih tanggal awal **dan** tanggal akhir untuk kedua periode. Untuk 1 hari saja, klik tanggal yang sama dua kali.")
        return

    if pilih_sco:
        df_all = df_all[df_all['SCO'].astype(str).isin(pilih_sco)]

    (a1, a2), (b1, b2) = rng_a, rng_b
    df_a = df_all[(df_all['Date_Only'] >= a1) & (df_all['Date_Only'] <= a2)]
    df_b = df_all[(df_all['Date_Only'] >= b1) & (df_all['Date_Only'] <= b2)]
    st.caption(f"A: {a1:%d-%m-%Y} s/d {a2:%d-%m-%Y}  |  B: {b1:%d-%m-%Y} s/d {b2:%d-%m-%Y}")

    if df_a.empty and df_b.empty:
        st.warning("⚠️ Tidak ada data di kedua periode.")
        return

    hari_a, hari_b = (a2 - a1).days + 1, (b2 - b1).days + 1
    kpi_data = df_sumber['KPI'].dropna().unique().tolist() if 'KPI' in df_sumber.columns else []
    daftar_kpi = ['Cash', 'Cashless'] + sorted(k for k in kpi_data if k not in ('Cash', 'Cashless'))

    if a1 <= b2 and b1 <= a2:
        st.warning("⚠️ Periode A dan B saling tumpang tindih, jadi sebagian transaksi dihitung di keduanya.")
    if hari_a != hari_b:
        st.warning(f"⚠️ Panjang periode beda (A = {hari_a} hari, B = {hari_b} hari). Cek juga rata-rata per hari di bawah.")
    for kpi in daftar_kpi:
        for nama, df_p in (('A', df_a), ('B', df_b)):
            if 'KPI' not in df_p.columns:
                continue
            if not (df_p['KPI'] == kpi).any():
                st.warning(f"⚠️ Tidak ada data **{kpi}** di Periode {nama} (sesuai filter). Pastikan datanya memang kosong, bukan belum di-upload.")
    if 'Date' in df_sumber.columns and 'KPI' in df_sumber.columns:
        terakhir = df_sumber.dropna(subset=['Date']).groupby('KPI')['Date'].max()
        st.caption("🗓️ Tanggal data terakhir di database: " + " · ".join(f"{k}: {v:%d-%m-%Y}" for k, v in terakhir.items()))

    tot_a, tot_b = ringkas_periode(df_a), ringkas_periode(df_b)
    per_kpi = {k: (ringkas_periode(df_a[df_a['KPI'] == k]) if 'KPI' in df_a.columns else {'resi': 0, 'rev': 0, 'avg': 0},
                  ringkas_periode(df_b[df_b['KPI'] == k]) if 'KPI' in df_b.columns else {'resi': 0, 'rev': 0, 'avg': 0})
               for k in daftar_kpi}
    baris = list(per_kpi.items()) + [('Total', (tot_a, tot_b))]

    st.subheader("💰 Ringkasan Periode B (dibanding A)")
    for nama, (a, b) in baris:
        k1, k2 = st.columns(2)
        k1.metric(f"💰 REVENUE {nama.upper()}", format_rupiah(b['rev']),
                  delta=f"{rupiah_selisih(b['rev'] - a['rev'])} ({teks_persen(a['rev'], b['rev'])})")
        k2.metric(f"📦 RESI {nama.upper()}", f"{b['resi']:,}".replace(",", ".") + " Resi",
                  delta=f"{b['resi'] - a['resi']:+} resi ({teks_persen(a['resi'], b['resi'])})")

    tabel_ringkas = pd.DataFrame([{
        'KPI': nama,
        'Revenue A': format_rupiah(a['rev']), 'Revenue B': format_rupiah(b['rev']),
        'Selisih Revenue': rupiah_selisih(b['rev'] - a['rev']),
        'Resi A': a['resi'], 'Resi B': b['resi'], 'Selisih Resi': b['resi'] - a['resi'],
        'Rata2/Resi A': format_rupiah(a['avg']), 'Rata2/Resi B': format_rupiah(b['avg']),
    } for nama, (a, b) in baris])
    st.dataframe(tabel_ringkas, use_container_width=True, hide_index=True)

    st.markdown("**📆 Rata-rata per hari kalender**")
    h1, h2 = st.columns(2)
    rph_a, rph_b = tot_a['rev'] / hari_a, tot_b['rev'] / hari_b
    cph_a, cph_b = tot_a['resi'] / hari_a, tot_b['resi'] / hari_b
    h1.metric("REVENUE / HARI", format_rupiah(rph_b), delta=f"{rupiah_selisih(rph_b - rph_a)} ({teks_persen(rph_a, rph_b)})")
    h2.metric("RESI / HARI", f"{cph_b:,.1f}", delta=f"{cph_b - cph_a:+.1f} ({teks_persen(cph_a, cph_b)})")
    st.caption(f"Hari yang ada transaksinya: A = {df_a['Date_Only'].nunique()} dari {hari_a} hari, B = {df_b['Date_Only'].nunique()} dari {hari_b} hari.")

    st.markdown("---")
    st.subheader("🧮 Kenapa Revenue Berubah?")
    selisih = tot_b['rev'] - tot_a['rev']
    bisa_dipecah = tot_a['resi'] > 0 and tot_b['resi'] > 0
    efek_resi = (tot_b['resi'] - tot_a['resi']) * tot_a['avg']
    efek_nilai = (tot_b['avg'] - tot_a['avg']) * tot_b['resi']

    if bisa_dipecah:
        d1, d2, d3 = st.columns(3)
        d1.metric("📦 EFEK JUMLAH RESI", rupiah_selisih(efek_resi))
        d2.metric("🏷️ EFEK NILAI PER RESI", rupiah_selisih(efek_nilai))
        d3.metric("Σ TOTAL SELISIH", rupiah_selisih(selisih))

        df_efek = pd.DataFrame({'Faktor': ['Jumlah Resi', 'Nilai per Resi'], 'Dampak': [efek_resi, efek_nilai]})
        chart_efek = alt.Chart(df_efek).mark_bar(cornerRadius=4).encode(
            x=alt.X('Dampak:Q', title='Dampak ke Revenue (Rp)'), y=alt.Y('Faktor:N', title=None),
            color=alt.condition(alt.datum.Dampak > 0, alt.value(BRAND_TEAL), alt.value(WARNA_TURUN)),
            tooltip=['Faktor', 'Dampak']
        ).properties(height=140)
        st.altair_chart(chart_efek, use_container_width=True)
        st.caption("Efek jumlah resi = (Resi B - Resi A) × rata-rata per resi A. Efek nilai per resi = (rata-rata B - rata-rata A) × Resi B. "
                   "Nilai per resi gabungan juga dipengaruhi perubahan porsi Cash vs Cashless, layanan, berat, dan tujuan.")
        if 'Weight' in df_all.columns:
            berat_a = pd.to_numeric(df_a['Weight'], errors='coerce').mean()
            berat_b = pd.to_numeric(df_b['Weight'], errors='coerce').mean()
            if pd.notna(berat_a) and pd.notna(berat_b):
                st.markdown(f"⚖️ Rata-rata berat per resi: **{berat_a:,.2f} Kg → {berat_b:,.2f} Kg** ({teks_persen(berat_a, berat_b)})")
    else:
        st.info("Pemecahan faktor butuh transaksi di kedua periode.")

    poin = []
    if abs(selisih) < 0.5:
        poin.append(f"Total revenue <b>tetap</b> di {format_rupiah(tot_b['rev'])}.")
    else:
        arah = "naik" if selisih > 0 else "turun"
        persen = f" ({teks_persen(tot_a['rev'], tot_b['rev'])})" if tot_a['rev'] else ""
        poin.append(f"Total revenue <b>{arah} {format_rupiah(abs(selisih))}</b>{persen}, dari {format_rupiah(tot_a['rev'])} ke {format_rupiah(tot_b['rev'])}.")

    if bisa_dipecah and abs(selisih) >= 0.5:
        searah = lambda x: x * selisih > 0
        faktor = [('jumlah resi', efek_resi), ('nilai rata-rata per resi', efek_nilai)]
        utama = max((f for f in faktor if searah(f[1])), key=lambda f: abs(f[1]))
        lain = next(f for f in faktor if f[0] != utama[0])
        kalimat = f"Faktor utama: perubahan <b>{utama[0]}</b> (dampak {rupiah_selisih(utama[1])})."
        if abs(lain[1]) >= 0.5:
            peran = "ikut mendorong ke arah yang sama" if searah(lain[1]) else "menahan sebagian perubahan"
            kalimat += f" Perubahan {lain[0]} {peran} ({rupiah_selisih(lain[1])})."
        poin.append(kalimat)

    if abs(selisih) >= 0.5:
        turun = selisih < 0
        kata = "penurunan" if turun else "kenaikan"
        for kolom, label in [('KPI', 'KPI'), ('SCO', 'SCO'), ('Customer', 'Customer'),
                             ('Service', 'Layanan'), ('Destination', 'Destinasi'),
                             ('Payment_Method', 'Metode bayar')]:
            if kolom not in df_all.columns:
                continue
            data = banding_dimensi(df_a, df_b, kolom)
            data = data[(data[kolom] != '(Tidak diisi)') &
                        ((data['Selisih Rev'] < 0) if turun else (data['Selisih Rev'] > 0))]
            if data.empty:
                continue
            juara = data.iloc[0] if turun else data.iloc[-1]
            poin.append(f"{label} penyumbang {kata} terbesar: <b>{html.escape(str(juara[kolom]))}</b> ({rupiah_selisih(juara['Selisih Rev'])}, resi {int(juara['Selisih Resi']):+}).")

    kelas = "insight-box insight-warning" if selisih < 0 else "insight-box"
    isi = "".join(f"<li>{p}</li>" for p in poin)
    st.markdown(f'<div class="{kelas}"><b>💡 Kesimpulan Otomatis</b><ul>{isi}</ul></div>', unsafe_allow_html=True)
    st.caption("Ini menunjukkan bagian data yang menyumbang perubahan, bukan bukti sebab-akibat. Alasan di baliknya tetap perlu dicek di lapangan.")

    st.markdown("---")
    st.subheader("🔬 Rincian Penyumbang Selisih")
    dimensi = [(k, l) for k, l in [
        ('KPI', 'KPI'), ('SCO', 'SCO'), ('Customer', 'Customer'),
        ('Service', 'Layanan'), ('Destination', 'Destinasi'), ('Payment_Method', 'Metode Bayar')
    ] if k in df_all.columns]

    if not dimensi:
        st.info("Tidak ada kolom dimensi yang tersedia untuk dirinci.")
        return

    for sub_tab, (kolom, label) in zip(st.tabs([l for _, l in dimensi]), dimensi):
        with sub_tab:
            tampil_dimensi(df_a, df_b, kolom, label)


# ==========================================
# SIDEBAR KIRI & MODE SELECTOR
# ==========================================
with st.sidebar:
    st.image("https://cdn-icons-png.flaticon.com/512/3063/3063822.png", width=100)
    st.markdown("---")
    
    # MENU PILIH MODE (Dashboard vs PPT Report)
    app_mode = st.radio(
        "🎯 Mode Aplikasi",
        ["🏠 Dashboard", "📊 PPT Report"],
        key="app_mode_selector"
    )

# Load data (wajib dipanggil sebelum branching)
df_global, df_rata2_active = load_data_from_db(_get_db_mtime())

if df_global is None or df_global.empty:
    st.error("⚠️ Data Master kosong. Pastikan file dashboard_sco.db sudah di-upload ke GitHub dan punya tabel `transaksi`.")
    st.stop()

# BRANCHING: Kalau user pilih PPT Report, tampilkan itu aja dan hentikan sisa eksekusi
if app_mode == "📊 PPT Report":
    render_ppt_report_page(df_global)
    st.stop()

# ==========================================
# SISA KODE DASHBOARD (TIDAK BERUBAH)
# ==========================================
st.sidebar.markdown("---")
st.sidebar.header("🔍 Filter Analytics")

available_kpis = df_global['KPI'].unique().tolist()
selected_kpi = st.sidebar.selectbox("📊 Pilih Pilar KPI:", options=available_kpis)

df_active = df_global.dropna(subset=['Date', 'SCO']).copy()
df_active['Date_Only'] = df_active['Date'].dt.date
df_kpi_only = df_active[df_active['KPI'] == selected_kpi].copy()

if df_kpi_only.empty:
    st.warning(f"Data untuk KPI {selected_kpi} kosong.")
    st.stop()

min_date = df_kpi_only['Date_Only'].min()
max_date = df_kpi_only['Date_Only'].max()
date_range = st.sidebar.date_input(
    "📅 Rentang Tanggal", value=(min_date, max_date),
    min_value=min_date, max_value=max_date
)

_rng_main = _parse_date_range(date_range)
if _rng_main is None:
    start_date = end_date = min_date
else:
    start_date, end_date = _rng_main

list_sco = df_kpi_only['SCO'].dropna().unique().tolist()
selected_sco = st.sidebar.multiselect(
    "👨‍💼 Pilih SCO (Bisa >1):", options=list_sco, default=[],
    help="Kosongkan buat nampilin semua"
)

mask_date = (df_kpi_only['Date_Only'] >= start_date) & (df_kpi_only['Date_Only'] <= end_date)
df_filtered = df_kpi_only[mask_date].copy()

if selected_sco:
    df_filtered = df_filtered[df_filtered['SCO'].isin(selected_sco)]

st.sidebar.markdown("---")
st.sidebar.header("📥 Export Data")
csv_data = df_filtered.to_csv(index=False).encode('utf-8')
st.sidebar.download_button(
    label=f"Download Rekap {selected_kpi} (CSV)",
    data=csv_data, file_name=f"Data_Export_{selected_kpi}.csv", mime='text/csv'
)

# ==========================================
# TAMPILAN DASHBOARD — EDITORIAL HERO
# ==========================================
hero_kpi = html.escape(str(selected_kpi))
hero_start_date = pd.Timestamp(start_date).strftime("%d %b %Y")
hero_end_date = pd.Timestamp(end_date).strftime("%d %b %Y")
st.markdown(f"""
<div class="hero-panel" style="background-image: linear-gradient(90deg,
    rgba(21, 43, 37, .96) 0%, rgba(21, 43, 37, .83) 48%, rgba(21, 43, 37, .28) 100%),
    url('data:image/jpeg;base64,{HEADER_PHOTO_B64}');">
    <div class="hero-content">
        <div class="hero-kicker"><span class="hero-kicker-dot"></span> KP GRAND TARUMA · OPERATIONS INTELLIGENCE</div>
        <h1 class="hero-title">Dashboard Performance</h1>
        <div class="hero-description">
            Satu pandangan terpadu untuk memantau revenue, produktivitas SCO, layanan,
            dan pergerakan operasional.
        </div>
        <div class="hero-meta">
            <span class="hero-pill">{hero_kpi}</span>
            <span>Periode {hero_start_date} — {hero_end_date}</span>
            <span>·</span>
            <span>Prepared by Yusuf Zulkarnaen</span>
        </div>
    </div>
</div>
""", unsafe_allow_html=True)
st.markdown("---")

if df_filtered.empty:
    if lottie_empty:
        st_lottie(lottie_empty, height=250, key="empty_filtered")
    st.warning("⚠️ Data kosong pada rentang waktu atau SCO yang dipilih.")
    st.markdown("---")
    render_analisa_faktor(df_global)
    st.stop()

tab1, tab2, tab3, tab4, tab5, tab6, tab7, tab8, tab9 = st.tabs([
    "📈 Dashboard Utama",
    "🏆 Top Customer",
    f"👨‍💼 Kinerja SCO",
    "⏰ Pola Waktu",
    "💳 Metode Pembayaran & Layanan",
    "📍 Pemetaan Destinasi",
    f"🚀 Tren {selected_kpi}",
    "🌐 Executive Summary",
    "🔍 Analisa Faktor Revenue"
])

# ==========================================
# TAB 1: DASHBOARD UTAMA
# ==========================================
with tab1:
    total_resi = len(df_filtered)
    total_rev = df_filtered['Revenue'].sum()
    total_berat = df_filtered['Weight'].sum() if 'Weight' in df_filtered.columns else 0
    rata_transaksi = total_rev / total_resi if total_resi > 0 else 0

    rekap_user = df_filtered.groupby('SCO')['Revenue'].sum().sort_values(ascending=False)
    best_user = rekap_user.index[0] if not rekap_user.empty else "-"
    best_user_rev = rekap_user.iloc[0] if not rekap_user.empty else 0

    sco_aktif = df_filtered['SCO'].nunique()
    resi_per_sco = (df_filtered.groupby('SCO').agg(Resi=('Revenue', 'size'), Rev=('Revenue', 'sum'))
                    .sort_values(['Resi', 'Rev'], ascending=False)['Resi'])
    best_resi_user = resi_per_sco.index[0] if not resi_per_sco.empty else "-"
    best_resi_count = int(resi_per_sco.iloc[0]) if not resi_per_sco.empty else 0
    best_user_resi = int((df_filtered['SCO'] == best_user).sum()) if best_user != "-" else 0
    srv_top = df_filtered['Service'].mode()[0] if not df_filtered['Service'].empty else "-"
    pay_top = df_filtered['Payment_Method'].mode()[0] if not df_filtered['Payment_Method'].empty else "-"

    share_best = (best_user_rev / total_rev * 100) if total_rev > 0 else 0
    insight_icon = "🔥" if share_best >= 40 else "💡"

    st.markdown(f"""
    <div class="insight-box">
        <b>{insight_icon} Automated Insight:</b> Berdasarkan periode yang dipilih, <b>{html.escape(str(best_user))}</b> memimpin kontribusi SCO dengan revenue <b>{format_rupiah(best_user_rev)}</b>.
        Secara keseluruhan, layanan <b>{html.escape(str(srv_top))}</b> paling sering diandalkan oleh pelanggan.
    </div>
    """, unsafe_allow_html=True)

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("📦 TOTAL TRANSAKSI", f"{total_resi} Resi")
    c2.metric("💰 TOTAL REVENUE", format_rupiah(total_rev))
    c3.metric("📈 RATA-RATA / TRANSAKSI", format_rupiah(rata_transaksi))
    c4.metric("⚖️ TOTAL BERAT", f"{total_berat:,.1f} Kg")

    st.markdown("<br>", unsafe_allow_html=True)
    c5, c6, c7, c8 = st.columns(4)
    c5.metric("🏆 BEST SCO (REVENUE)", f"{best_user}", delta=f"{best_user_resi} Resi Dikelola")
    c6.metric("🥇 BEST SCO (RESI)", f"{best_resi_user}", delta=f"{best_resi_count} Resi Terbanyak")
    c7.metric("🚚 LAYANAN TERLARIS", srv_top)
    c8.metric("💳 METODE FAVORIT", pay_top)

    total_insurance_val = df_filtered['Insurance'].sum() if 'Insurance' in df_filtered.columns else 0
    ada_asuransi = selected_kpi == "Cash" and total_insurance_val > 0

    if ada_asuransi:
        st.markdown("<br>", unsafe_allow_html=True)
        c9, c10 = st.columns(2)
        resi_berasuransi = (df_filtered['Insurance'] > 0).sum()
        pct_berasuransi = (resi_berasuransi / total_resi * 100) if total_resi > 0 else 0
        c9.metric("🛡️ TRANSAKSI BERASURANSI", f"{pct_berasuransi:,.1f}%", delta=f"{resi_berasuransi} dari {total_resi} Resi")
        c10.metric("💰 TOTAL PREMI ASURANSI", format_rupiah(total_insurance_val))

    st.markdown("---")
    kiri, kanan = st.columns(2)
    with kiri:
        st.subheader(f"📈 Tren Harian ({selected_kpi})")
        harian = df_filtered.groupby('Date_Only', as_index=False).size().rename(columns={'size': 'Transaksi'})
        chart_tren = alt.Chart(harian).mark_line(point=True, color=BRAND_TEAL, strokeWidth=3).encode(
            x=alt.X('Date_Only:T', title='Tanggal'), y=alt.Y('Transaksi:Q', title='Jumlah Resi'),
            tooltip=['Date_Only', 'Transaksi']
        ).properties(height=300)
        st.altair_chart(chart_tren, use_container_width=True)

    with kanan:
        st.subheader("🏅 Ranking Revenue SCO")
        rekap_user_df = (df_filtered.groupby('SCO', as_index=False).agg({'Revenue': 'sum'})
                         .rename(columns={'Revenue': 'Pendapatan'})
                         .sort_values(by='Pendapatan', ascending=False))
        chart_sco = alt.Chart(rekap_user_df).mark_bar(cornerRadiusTopLeft=5, cornerRadiusTopRight=5).encode(
            x=alt.X('SCO:N', sort='-y', title='Nama SCO'),
            y=alt.Y('Pendapatan:Q', title='Total Revenue (Rp)'),
            color=alt.Color('SCO:N', scale=alt.Scale(range=BRAND_CATEGORICAL), legend=None),
            tooltip=['SCO', 'Pendapatan']
        ).properties(height=300)
        st.altair_chart(chart_sco, use_container_width=True)

    st.markdown("---")
    bawah1, bawah2 = st.columns(2)
    with bawah1:
        st.subheader("💵 Rata-Rata Revenue per Resi (Harian)")
        rata_harian = df_filtered.groupby('Date_Only', as_index=False).agg(
            Total_Rev=('Revenue', 'sum'), Total_Resi=('Revenue', 'count'))
        rata_harian['Rata-Rata'] = rata_harian['Total_Rev'] / rata_harian['Total_Resi']
        chart_avg = alt.Chart(rata_harian).mark_area(
            opacity=0.3,
            color=alt.Gradient(
                gradient='linear',
                stops=[alt.GradientStop(color=BRAND_TEAL, offset=0),
                       alt.GradientStop(color='rgba(0,0,0,0)', offset=1)],
                x1=1, x2=1, y1=1, y2=0
            )
        ).encode(
            x=alt.X('Date_Only:T', title='Tanggal'),
            y=alt.Y('Rata-Rata:Q', title='Rata-Rata Revenue (Rp)'),
            tooltip=['Date_Only', 'Rata-Rata']
        )
        line_avg = alt.Chart(rata_harian).mark_line(color=BRAND_TEAL, strokeWidth=3).encode(x='Date_Only:T', y='Rata-Rata:Q')
        st.altair_chart((chart_avg + line_avg).properties(height=300), use_container_width=True)

    with bawah2:
        st.subheader("📦 Top 5 Destinasi Pengiriman")
        dest_df_quick = (df_filtered[df_filtered['Destination'] != '-']
                         .groupby('Destination', as_index=False).size()
                         .rename(columns={'size': 'Total Resi'})
                         .sort_values('Total Resi', ascending=False).head(5))
        chart_dest_quick = alt.Chart(dest_df_quick).mark_bar(
            cornerRadiusTopRight=5, cornerRadiusBottomRight=5, color=BRAND_CYAN
        ).encode(
            x=alt.X('Total Resi:Q', title='Jumlah Transaksi'),
            y=alt.Y('Destination:N', sort='-x', title='Daerah Tujuan'),
            tooltip=['Destination', 'Total Resi']
        ).properties(height=300)
        st.altair_chart(chart_dest_quick, use_container_width=True)

# ==========================================
# TAB 2: TOP CUSTOMER
# ==========================================
with tab2:
    st.header(f"🏆 Analisis Top Customer ({selected_kpi})")
    df_cust = df_filtered[df_filtered['Customer'] != '-']
    if df_cust.empty:
        st.info("Tidak ada data Customer (Shipper Name) di rentang waktu/SCO ini.")
    else:
        cust_rev_rank = df_cust.groupby('Customer')['Revenue'].sum().sort_values(ascending=False)
        n_unique_cust = df_cust['Customer'].nunique()
        top1_cust = cust_rev_rank.index[0]
        top1_cust_rev = cust_rev_rank.iloc[0]
        total_cust_rev = cust_rev_rank.sum()
        share_top1 = (top1_cust_rev / total_cust_rev * 100) if total_cust_rev > 0 else 0

        if share_top1 >= 30:
            st.markdown(f"""
            <div class="insight-box insight-warning">
                <b>⚠️ Automated Insight:</b> Dari <b>{n_unique_cust} customer unik</b>, <b>{html.escape(str(top1_cust))}</b> menyumbang <b>{share_top1:,.1f}%</b>
                dari total revenue customer (<b>{format_rupiah(top1_cust_rev)}</b>). Konsentrasi sebesar ini berarti revenue cukup bergantung
                pada satu customer besar — perlu strategi retensi khusus supaya order-nya gak hilang.
            </div>
            """, unsafe_allow_html=True)
        else:
            st.markdown(f"""
            <div class="insight-box">
                <b>💡 Automated Insight:</b> Dari <b>{n_unique_cust} customer unik</b>, customer teratas <b>{html.escape(str(top1_cust))}</b> berkontribusi
                <b>{share_top1:,.1f}%</b> dari total revenue customer (<b>{format_rupiah(top1_cust_rev)}</b>). Distribusi revenue relatif
                merata, tidak bergantung pada satu customer saja.
            </div>
            """, unsafe_allow_html=True)

        col_rev, col_con = st.columns(2)
        with col_rev:
            st.subheader("🥇 Top 10 Customer (By Revenue)")
            top_rev = (df_cust.groupby('Customer', as_index=False)
                       .agg({'Revenue': 'sum', 'SCO': 'count'})
                       .rename(columns={'Revenue': 'Total Belanja', 'SCO': 'Total Resi'})
                       .sort_values(by='Total Belanja', ascending=False).head(10))
            chart_rev = alt.Chart(top_rev).mark_bar(cornerRadiusTopRight=5, cornerRadiusBottomRight=5).encode(
                x=alt.X('Total Belanja:Q', title='Total Revenue (Rp)'),
                y=alt.Y('Customer:N', sort='-x', title='Customer'),
                color=alt.Color('Total Belanja:Q', scale=alt.Scale(range=BRAND_SEQUENTIAL), legend=None),
                tooltip=['Customer', 'Total Belanja', 'Total Resi']
            ).properties(height=400)
            st.altair_chart(chart_rev, use_container_width=True)

            top_rev_tabel = top_rev.copy()
            top_rev_tabel['Total Belanja'] = top_rev_tabel['Total Belanja'].apply(format_rupiah)
            top_rev_tabel.index = range(1, len(top_rev_tabel) + 1)
            st.dataframe(style_top_row(top_rev_tabel), use_container_width=True)

        with col_con:
            st.subheader("🔢 Top 10 Customer (By Connote)")
            top_con = (df_cust.groupby('Customer', as_index=False)
                       .agg({'SCO': 'count', 'Revenue': 'sum'})
                       .rename(columns={'SCO': 'Total Resi', 'Revenue': 'Total Belanja'})
                       .sort_values('Total Resi', ascending=False).head(10))
            chart_con = alt.Chart(top_con).mark_bar(cornerRadiusTopRight=5, cornerRadiusBottomRight=5).encode(
                x=alt.X('Total Resi:Q', title='Total Transaksi (Resi)'),
                y=alt.Y('Customer:N', sort='-x', title='Customer'),
                color=alt.Color('Total Resi:Q', scale=alt.Scale(range=BRAND_SEQUENTIAL_GOLD), legend=None),
                tooltip=['Customer', 'Total Resi', 'Total Belanja']
            ).properties(height=400)
            st.altair_chart(chart_con, use_container_width=True)

            top_con_tabel = top_con.copy()
            top_con_tabel['Total Belanja'] = top_con_tabel['Total Belanja'].apply(format_rupiah)
            top_con_tabel.index = range(1, len(top_con_tabel) + 1)
            st.dataframe(style_top_row(top_con_tabel), use_container_width=True)

# ==========================================
# TAB 3: KINERJA SCO
# ==========================================
with tab3:
    if selected_kpi == "Cash":
        st.header("👨‍💼 Rata-Rata Hari Masuk & Produktivitas SCO")
        if df_rata2_active is None or df_rata2_active.empty:
            st.info("Data sheet 'Rata-Rata Hari Masuk' tidak ditemukan di file Cash ini.")
        else:
            if 'Source_File' in df_filtered.columns and 'Source_File' in df_rata2_active.columns:
                active_sources = df_filtered['Source_File'].unique().tolist()
                hari_masuk_filtered = df_rata2_active[df_rata2_active['Source_File'].isin(active_sources)].copy()
            else:
                hari_masuk_filtered = df_rata2_active.copy()

            if 'Hari_Masuk' in hari_masuk_filtered.columns:
                hari_masuk_filtered['Hari_Masuk'] = pd.to_numeric(
                    hari_masuk_filtered['Hari_Masuk'], errors='coerce').fillna(0)
                hari_masuk_df = hari_masuk_filtered.groupby('User id', as_index=False).agg({'Hari_Masuk': 'sum'})
            else:
                hari_masuk_df = pd.DataFrame(columns=['User id', 'Hari_Masuk'])

            df_r_clean = df_filtered.groupby('SCO', as_index=False).agg(
                Total_Connote=('Revenue', 'count'),
                Revenue=('Revenue', 'sum')
            ).rename(columns={'SCO': 'User id'})

            df_r_clean = pd.merge(df_r_clean, hari_masuk_df, on='User id', how='left')
            df_r_clean['Hari_Masuk'] = df_r_clean['Hari_Masuk'].fillna(0)

            df_r_clean['Rata_Transaksi_Per_Hari'] = (
                df_r_clean['Total_Connote'] / df_r_clean['Hari_Masuk'].replace(0, pd.NA)
            ).fillna(0).round(1)
            df_r_clean['Rata_Pendapatan_Per_Hari'] = (
                df_r_clean['Revenue'] / df_r_clean['Hari_Masuk'].replace(0, pd.NA)
            ).fillna(0)
            df_r_clean['Rata_Pendapatan_Per_Hari_Num'] = df_r_clean['Rata_Pendapatan_Per_Hari']

            df_r_clean['Revenue'] = df_r_clean['Revenue'].apply(format_rupiah)
            df_r_clean['Rata_Pendapatan_Per_Hari'] = df_r_clean['Rata_Pendapatan_Per_Hari'].apply(format_rupiah)
            df_r_clean['Total_Connote'] = df_r_clean['Total_Connote'].astype(int)
            df_r_clean['Hari_Masuk'] = df_r_clean['Hari_Masuk'].astype(int)

            if 'Rata_Pendapatan_Per_Hari_Num' in df_r_clean.columns:
                st.subheader("📊 Rata-Rata Pendapatan Harian")
                df_r_sorted = df_r_clean.sort_values('Rata_Pendapatan_Per_Hari_Num', ascending=False)
                chart_abs = alt.Chart(df_r_sorted).mark_bar(
                    size=50, cornerRadiusTopLeft=5, cornerRadiusTopRight=5
                ).encode(
                    x=alt.X('User id:N', title='SCO', sort='-y'),
                    y=alt.Y('Rata_Pendapatan_Per_Hari_Num:Q', title='Rata-Rata Pendapatan (Rp)'),
                    color=alt.Color('User id:N', scale=alt.Scale(range=BRAND_CATEGORICAL), legend=None),
                    tooltip=['User id', 'Hari_Masuk', 'Rata_Pendapatan_Per_Hari']
                ).properties(height=350)
                st.altair_chart(chart_abs, use_container_width=True)

            st.subheader("📋 Tabel Detail Kinerja (CASH)")
            cols = [c for c in df_r_clean.columns if not c.endswith('_Num')]
            df_r_display = df_r_clean[cols].copy()
            df_r_display.index = range(1, len(df_r_display) + 1)
            st.dataframe(style_top_row(df_r_display), use_container_width=True)

    else:
        st.header(f"👨‍💼 Rekapitulasi Kinerja SCO ({selected_kpi})")
        rekap_sco = (df_filtered.groupby('SCO', as_index=False)
                     .agg(Total_Resi=('Revenue', 'count'), Total_Revenue=('Revenue', 'sum'))
                     .sort_values('Total_Revenue', ascending=False))
        rekap_sco['Total_Revenue_Num'] = rekap_sco['Total_Revenue']
        st.subheader("📊 Total Pendapatan Tiap SCO")
        chart_noncash = alt.Chart(rekap_sco).mark_bar(
            size=50, cornerRadiusTopLeft=5, cornerRadiusTopRight=5
        ).encode(
            x=alt.X('SCO:N', title='Nama SCO', sort='-y'),
            y=alt.Y('Total_Revenue_Num:Q', title='Total Revenue (Rp)'),
            color=alt.Color('SCO:N', scale=alt.Scale(range=BRAND_CATEGORICAL), legend=None),
            tooltip=['SCO', 'Total_Resi', 'Total_Revenue_Num']
        ).properties(height=350)
        st.altair_chart(chart_noncash, use_container_width=True)
        tabel_sco = rekap_sco.copy()
        tabel_sco['Total_Revenue'] = tabel_sco['Total_Revenue'].apply(format_rupiah)
        tabel_sco = tabel_sco.drop(columns=['Total_Revenue_Num'])
        tabel_sco.index = range(1, len(tabel_sco) + 1)
        st.subheader(f"📋 Tabel Detail Kinerja ({selected_kpi})")
        st.dataframe(style_top_row(tabel_sco), use_container_width=True)

# ==========================================
# TAB 4: POLA HARI & JAM SIBUK
# ==========================================
with tab4:
    st.header(f"⏰ Jam Operasional ({selected_kpi})")

    df_filtered_hari = df_filtered.copy()
    hari_map_ins = {'Monday': 'Senin', 'Tuesday': 'Selasa', 'Wednesday': 'Rabu',
                    'Thursday': 'Kamis', 'Friday': 'Jumat', 'Saturday': 'Sabtu', 'Sunday': 'Minggu'}
    df_filtered_hari['Hari'] = df_filtered_hari['Date'].dt.day_name().map(hari_map_ins)

    hari_count = df_filtered_hari.groupby('Hari').size().sort_values(ascending=False)
    jam_count = df_filtered_hari.groupby(df_filtered_hari['Date'].dt.hour).size().sort_values(ascending=False)

    if not hari_count.empty and not jam_count.empty:
        hari_tersibuk = hari_count.index[0]
        jam_tersibuk = jam_count.index[0]
        st.markdown(f"""
        <div class="insight-box">
            <b>💡 Automated Insight:</b> Hari tersibuk adalah <b>{hari_tersibuk}</b> dengan <b>{hari_count.iloc[0]}</b> transaksi,
            sedangkan jam tersibuk ada di sekitar pukul <b>{jam_tersibuk:02d}:00</b> dengan <b>{jam_count.iloc[0]}</b> transaksi.
            Pola ini bisa dipakai buat atur jadwal penjemputan atau shift SCO biar lebih optimal di jam-jam padat.
        </div>
        """, unsafe_allow_html=True)

    a1, a2 = st.columns(2)
    with a1:
        hari_order = ['Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu', 'Minggu']
        pola_df = df_filtered_hari.groupby('Hari', as_index=False).size().rename(columns={'size': 'Total Transaksi'})
        chart_pola = alt.Chart(pola_df).mark_bar(cornerRadiusTopLeft=5, cornerRadiusTopRight=5).encode(
            x=alt.X('Hari:N', sort=hari_order), y=alt.Y('Total Transaksi:Q'),
            color=alt.condition(
                alt.datum['Total Transaksi'] == pola_df['Total Transaksi'].max(),
                alt.value(BRAND_GOLD), alt.value(BRAND_TEAL)
            ),
            tooltip=['Hari', 'Total Transaksi']
        ).properties(height=350)
        st.altair_chart(chart_pola, use_container_width=True)

    with a2:
        pilihan_hari = ["Semua Hari", "Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Minggu"]
        hari_terpilih = st.selectbox("🎯 Cek Jam Sibuk Spesifik di Hari:", pilihan_hari)

        if hari_terpilih == "Semua Hari":
            df_jam = df_filtered_hari.copy()
        else:
            df_jam = df_filtered_hari[df_filtered_hari['Hari'] == hari_terpilih].copy()

        if not df_jam.empty:
            df_jam['Jam'] = df_jam['Date'].dt.hour
            jam_df = df_jam.groupby('Jam', as_index=False).size().rename(columns={'size': 'Total Transaksi'})
            jam_df['Jam_Label'] = jam_df['Jam'].apply(lambda x: f"{x:02d}:00")

            chart_jam = alt.Chart(jam_df).mark_bar(cornerRadiusTopLeft=5, cornerRadiusTopRight=5).encode(
                x=alt.X('Jam_Label:N', sort=jam_df['Jam_Label'].tolist(), title='Jam'),
                y=alt.Y('Total Transaksi:Q'),
                color=alt.condition(
                    alt.datum['Total Transaksi'] == jam_df['Total Transaksi'].max(),
                    alt.value(BRAND_GOLD), alt.value(BRAND_TEAL)
                ),
                tooltip=['Jam_Label', 'Total Transaksi']
            ).properties(height=280)
            st.altair_chart(chart_jam, use_container_width=True)
        else:
            st.info(f"Belum ada data transaksi di hari {hari_terpilih}.")

# ==========================================
# TAB 5: LAYANAN & PAYMENT
# ==========================================
with tab5:
    st.header(f"💳 Distribusi Layanan & Metode Pembayaran ({selected_kpi})")

    srv_counts = df_filtered['Service'].value_counts()
    pay_counts = df_filtered['Payment_Method'].value_counts()
    if not srv_counts.empty and not pay_counts.empty:
        srv_share = (srv_counts.iloc[0] / srv_counts.sum() * 100)
        pay_share = (pay_counts.iloc[0] / pay_counts.sum() * 100)
        st.markdown(f"""
        <div class="insight-box">
            <b>💡 Automated Insight:</b> Layanan <b>{html.escape(str(srv_counts.index[0]))}</b> mendominasi <b>{srv_share:,.1f}%</b> dari seluruh transaksi.
            Untuk metode pembayaran, <b>{html.escape(str(pay_counts.index[0]))}</b> jadi favorit dengan pangsa <b>{pay_share:,.1f}%</b>.
            Kalau salah satu pangsanya di atas 70%, ada baiknya dicek apakah opsi lain kurang dipromosikan ke customer.
        </div>
        """, unsafe_allow_html=True)

    s1, s2 = st.columns(2)
    with s1:
        st.subheader("🚚 Jenis Layanan")
        top_serv = df_filtered['Service'].value_counts().reset_index().rename(
            columns={'Service': 'Jenis Layanan', 'count': 'Total Dipakai'})
        chart_serv = alt.Chart(top_serv).mark_arc(innerRadius=60).encode(
            theta=alt.Theta(field="Total Dipakai", type="quantitative"),
            color=alt.Color(field="Jenis Layanan", type="nominal", scale=alt.Scale(range=BRAND_CATEGORICAL)),
            tooltip=['Jenis Layanan', 'Total Dipakai']
        ).properties(height=300)
        st.altair_chart(chart_serv, use_container_width=True)
    with s2:
        st.subheader("💳 Metode Pembayaran")
        top_pay = df_filtered['Payment_Method'].value_counts().reset_index().rename(
            columns={'Payment_Method': 'Metode', 'count': 'Total Transaksi'})
        chart_pay = alt.Chart(top_pay).mark_bar(cornerRadiusTopRight=5, cornerRadiusBottomRight=5).encode(
            y=alt.Y('Metode:N', sort='-x', title='Tipe / Marketplace'),
            x=alt.X('Total Transaksi:Q', title='Penggunaan'),
            color=alt.Color('Metode:N', scale=alt.Scale(range=BRAND_CATEGORICAL), legend=None),
            tooltip=['Metode', 'Total Transaksi']
        ).properties(height=300)
        st.altair_chart(chart_pay, use_container_width=True)

    if selected_kpi == "Cash" and 'Insurance' in df_filtered.columns and df_filtered['Insurance'].sum() > 0:
        st.markdown("---")
        st.subheader("🛡️ Ringkasan Asuransi Pengiriman")
        total_resi_ins = len(df_filtered)
        resi_berasuransi_ins = (df_filtered['Insurance'] > 0).sum()
        pct_ins = (resi_berasuransi_ins / total_resi_ins * 100) if total_resi_ins > 0 else 0
        total_premi_ins = df_filtered['Insurance'].sum()
        avg_premi_ins = (total_premi_ins / resi_berasuransi_ins) if resi_berasuransi_ins > 0 else 0

        i1, i2, i3 = st.columns(3)
        i1.metric("🛡️ % TRANSAKSI BERASURANSI", f"{pct_ins:,.1f}%", delta=f"{resi_berasuransi_ins} dari {total_resi_ins} Resi")
        i2.metric("💰 TOTAL PREMI ASURANSI", format_rupiah(total_premi_ins))
        i3.metric("📊 RATA-RATA PREMI / RESI BERASURANSI", format_rupiah(avg_premi_ins))

        ins_by_sco = (df_filtered[df_filtered['Insurance'] > 0]
                      .groupby('SCO', as_index=False)
                      .agg(Total_Premi=('Insurance', 'sum'), Jumlah_Resi=('Insurance', 'count'))
                      .sort_values('Total_Premi', ascending=False))
        if not ins_by_sco.empty:
            chart_ins = alt.Chart(ins_by_sco).mark_bar(
                cornerRadiusTopRight=5, cornerRadiusBottomRight=5, color=BRAND_GOLD
            ).encode(
                x=alt.X('Total_Premi:Q', title='Total Premi Asuransi (Rp)'),
                y=alt.Y('SCO:N', sort='-x', title='SCO'),
                tooltip=['SCO', 'Jumlah_Resi', 'Total_Premi']
            ).properties(height=250)
            st.altair_chart(chart_ins, use_container_width=True)

# ==========================================
# TAB 6: PEMETAAN DESTINASI
# ==========================================
with tab6:
    st.header(f"📍 Analisis Wilayah Destinasi ({selected_kpi})")
    df_dest = df_filtered[df_filtered['Destination'] != '-']
    if not df_dest.empty:
        dest_df = (df_dest.groupby('Destination', as_index=False)
                   .agg({'Revenue': 'sum', 'SCO': 'count'})
                   .rename(columns={'SCO': 'Total Resi'})
                   .sort_values('Total Resi', ascending=False))

        top_dest = dest_df.iloc[0]['Destination']
        top_dest_resi = dest_df.iloc[0]['Total Resi']
        top_dest_share = (top_dest_resi / dest_df['Total Resi'].sum() * 100)
        n_dest_unik = dest_df['Destination'].nunique()
        st.markdown(f"""
        <div class="insight-box">
            <b>💡 Automated Insight:</b> Dari <b>{n_dest_unik} wilayah tujuan</b>, <b>{html.escape(str(top_dest))}</b> jadi destinasi paling ramai dengan
            <b>{top_dest_resi} resi</b> (<b>{top_dest_share:,.1f}%</b> dari total pengiriman). Wilayah ini layak jadi prioritas
            untuk efisiensi rute atau penempatan armada.
        </div>
        """, unsafe_allow_html=True)

        import pydeck as pdk
        CITY_COORDS = {
            'JAKARTA': [-6.2088, 106.8456], 'BEKASI': [-6.2383, 106.9756],
            'BOGOR': [-6.5971, 106.7932], 'DEPOK': [-6.4025, 106.7942],
            'TANGERANG': [-6.1702, 106.6403], 'BANDUNG': [-6.9175, 107.6191],
            'SUKABUMI': [-6.9275, 106.9300], 'TAMBUN SELATAN': [-6.2652, 107.0543],
            'SURABAYA': [-7.2504, 112.7688], 'SEMARANG': [-6.9667, 110.4167],
            'MEDAN': [3.5952, 98.6722], 'BALI': [-8.4095, 115.1889],
            'SOLO': [-7.5666, 110.8266], 'YOGYAKARTA': [-7.7956, 110.3695],
            'MALANG': [-7.9839, 112.6214], 'MAKASSAR': [-5.1477, 119.4327],
            'BANDA ACEH': [5.5483, 95.3238], 'MAGELANG': [-7.4797, 110.2177],
            'CIREBON': [-6.7320, 108.5523], 'KENDARI': [-3.9985, 122.5127],
            'AMBON': [-3.6954, 128.1814], 'JAYAPURA': [-2.5337, 140.7181],
            'TARAKAN': [3.3148, 117.5925], 'BANDAR LAMPUNG': [-5.4500, 105.2667],
            'PALEMBANG': [-2.9909, 104.7566], 'PEKANBARU': [0.5333, 101.4500],
            'PADANG': [-0.9471, 100.3690], 'BANJARMASIN': [-3.3167, 114.5901],
            'BALIKPAPAN': [-1.2379, 116.8529], 'PONTIANAK': [-0.0227, 109.3333],
            'PENJARINGAN': [-6.1283, 106.7865], 'KELAPA DUA': [-6.2372, 106.6143],
            'MEDAN SUNGGAL': [3.5786, 98.6256]
        }

        dest_df['lat'] = dest_df['Destination'].apply(lambda x: CITY_COORDS.get(x, [None, None])[0])
        dest_df['lon'] = dest_df['Destination'].apply(lambda x: CITY_COORDS.get(x, [None, None])[1])
        map_df = dest_df.dropna(subset=['lat', 'lon']).copy()

        unmapped_df = dest_df[dest_df['lat'].isna()]
        if not unmapped_df.empty:
            unmapped_resi = unmapped_df['Total Resi'].sum()
            st.caption(f"ℹ️ {len(unmapped_df)} wilayah ({unmapped_resi} resi) belum ada di kamus koordinat sistem, jadi belum tampil di peta 3D di bawah — tapi tetap terhitung di tabel & chart lainnya. Contoh: {', '.join(unmapped_df['Destination'].head(5).tolist())}")

        if not map_df.empty:
            st.subheader("🗺️ Peta 3D Persebaran Logistik")
            st.markdown("<p style='color:#74817B; font-size:0.9rem;'>Warna teal ke emas dan tinggi pilar menandakan tingginya jumlah resi. (Bisa di-zoom, geser, klik kanan tahan untuk memutar 3D)</p>", unsafe_allow_html=True)

            max_resi = map_df['Total Resi'].max()
            min_resi = map_df['Total Resi'].min()

            def get_color(resi):
                if max_resi == min_resi:
                    norm = 0.5
                else:
                    norm = (resi - min_resi) / (max_resi - min_resi)
                start = (15, 155, 142)
                end = (255, 209, 102)
                r = int(start[0] + (end[0] - start[0]) * norm)
                g = int(start[1] + (end[1] - start[1]) * norm)
                b = int(start[2] + (end[2] - start[2]) * norm)
                return [r, g, b, 220]

            map_df['color'] = map_df['Total Resi'].apply(get_color)

            layer = pdk.Layer(
                'ColumnLayer',
                data=map_df,
                get_position='[lon, lat]',
                get_elevation='Total Resi',
                elevation_scale=1000,
                radius=10000,
                get_fill_color='color',
                pickable=True,
                auto_highlight=True,
                extruded=True
            )

            view_state = pdk.ViewState(latitude=-6.2, longitude=110.0, zoom=5, pitch=50, bearing=15)

            r = pdk.Deck(
                layers=[layer], initial_view_state=view_state,
                tooltip={
                    "html": "<b style='color:#D7C5A4;'>📍 {Destination}</b><br/>📦 Resi: {Total Resi}<br/>💰 Rev: Rp {Revenue}",
                    "style": {
                        "backgroundColor": "rgba(29, 57, 50, 0.97)",
                        "color": "#F0F1ED",
                        "border": "1px solid rgba(184, 148, 91, 0.45)",
                        "borderRadius": "10px",
                        "padding": "10px 14px",
                        "fontFamily": "'Plus Jakarta Sans', sans-serif",
                        "fontSize": "0.85rem"
                    }
                },
                map_style='dark'
            )
            st.pydeck_chart(r)
        else:
            st.info("💡 Peta logistik belum bisa ditampilkan. Pastikan nama kota sudah ada di kamus sistem.")

        st.markdown("---")
        st.subheader("📊 Rincian Top Destinasi")
        d1, d2 = st.columns([2, 1])
        top15_df = dest_df.head(15).copy()
        with d1:
            chart_dest = alt.Chart(top15_df).mark_arc(innerRadius=70, cornerRadius=4).encode(
                theta=alt.Theta(field="Total Resi", type="quantitative"),
                color=alt.Color(field="Destination", type="nominal",
                                scale=alt.Scale(range=BRAND_SEQUENTIAL + BRAND_CATEGORICAL), legend=None),
                tooltip=['Destination', 'Total Resi', 'Revenue']
            ).properties(height=400)
            st.altair_chart(chart_dest, use_container_width=True)
        with d2:
            top15_df.index = range(1, len(top15_df) + 1)
            st.dataframe(style_top_row(top15_df[['Destination', 'Total Resi']]), use_container_width=True)
    else:
        st.info("Data destinasi tidak tersedia di file ini.")

# ==========================================
# TAB 7: TREN LINTAS BULAN
# ==========================================
with tab7:
    st.header(f"🚀 Pertumbuhan Bisnis - {selected_kpi.upper()}")
    st.markdown(f"<p style='color:#74817B !important;'>Menarik data {selected_kpi} dari seluruh file (tidak terpengaruh rentang tanggal di sidebar).</p>", unsafe_allow_html=True)

    if not df_kpi_only.empty:
        df_tren = df_kpi_only.copy()
        df_tren['Sort_Bulan'] = df_tren['Date'].dt.strftime('%Y-%m')
        df_tren['Periode'] = df_tren['Date'].dt.strftime('%b %Y')

        tren_bulan = (df_tren.groupby(['Sort_Bulan', 'Periode'], as_index=False)
                      .agg({'Revenue': 'sum', 'SCO': 'count'})
                      .rename(columns={'Revenue': 'Total Revenue', 'SCO': 'Total Transaksi'})
                      .sort_values('Sort_Bulan'))
        sort_order = tren_bulan['Periode'].tolist()

        b1, b2 = st.columns(2)
        with b1:
            base_rev = alt.Chart(tren_bulan).encode(
                x=alt.X('Periode:N', sort=sort_order, title='Bulan',
                        axis=alt.Axis(labelAngle=0, grid=False)))
            area_rev = base_rev.mark_area(opacity=0.2, color=BRAND_CYAN, interpolate='monotone').encode(
                y=alt.Y('Total Revenue:Q', title='Pendapatan (Rp)'))
            line_rev = base_rev.mark_line(color=BRAND_CYAN, strokeWidth=4, interpolate='monotone').encode(y='Total Revenue:Q')
            points_rev = base_rev.mark_circle(color=BRAND_WHITE, size=120, opacity=1).encode(
                y='Total Revenue:Q', tooltip=['Periode', 'Total Revenue'])
            st.altair_chart((area_rev + line_rev + points_rev).properties(height=350), use_container_width=True)

        with b2:
            base_trx = alt.Chart(tren_bulan).encode(
                x=alt.X('Periode:N', sort=sort_order, title='Bulan',
                        axis=alt.Axis(labelAngle=0, grid=False)))
            area_trx = base_trx.mark_area(opacity=0.2, color=BRAND_GOLD, interpolate='monotone').encode(
                y=alt.Y('Total Transaksi:Q', title='Jumlah Resi'))
            line_trx = base_trx.mark_line(color=BRAND_GOLD, strokeWidth=4, interpolate='monotone').encode(y='Total Transaksi:Q')
            points_trx = base_trx.mark_circle(color=BRAND_WHITE, size=120, opacity=1).encode(
                y='Total Transaksi:Q', tooltip=['Periode', 'Total Transaksi'])
            st.altair_chart((area_trx + line_trx + points_trx).properties(height=350), use_container_width=True)

        st.markdown("---")
        st.subheader("📋 Master Table Tren Bulanan")
        tabel_tren = tren_bulan.copy()
        tabel_tren['Total Revenue'] = tabel_tren['Total Revenue'].apply(format_rupiah)
        tabel_tren.index = range(1, len(tabel_tren) + 1)
        st.dataframe(tabel_tren[['Periode', 'Total Transaksi', 'Total Revenue']], use_container_width=True)

        st.markdown("---")
        if len(tren_bulan) >= 2:
            periode_now = tren_bulan.iloc[-1]
            periode_prev = tren_bulan.iloc[-2]

            st.subheader(f"📈 Growth Month-over-Month: {periode_prev['Periode']} → {periode_now['Periode']}")

            rev_now, rev_prev = periode_now['Total Revenue'], periode_prev['Total Revenue']
            trx_now, trx_prev = periode_now['Total Transaksi'], periode_prev['Total Transaksi']
            growth_rev_pct = ((rev_now - rev_prev) / rev_prev * 100) if rev_prev > 0 else 0
            growth_trx_pct = ((trx_now - trx_prev) / trx_prev * 100) if trx_prev > 0 else 0

            gm1, gm2 = st.columns(2)
            gm1.metric(f"💰 Revenue {periode_now['Periode']}", format_rupiah(rev_now),
                       delta=f"{growth_rev_pct:+.1f}% vs {periode_prev['Periode']}")
            gm2.metric(f"📦 Transaksi {periode_now['Periode']}", f"{trx_now} Resi",
                       delta=f"{growth_trx_pct:+.1f}% vs {periode_prev['Periode']}")

            st.markdown("<br>", unsafe_allow_html=True)
            st.subheader("👥 Customer Baru vs Customer Hilang (Churn)")
            st.markdown(f"<p style='color:#74817B; font-size:0.9rem;'>Membandingkan customer unik yang order di <b>{periode_prev['Periode']}</b> vs <b>{periode_now['Periode']}</b>.</p>", unsafe_allow_html=True)

            df_cust_period = df_tren[df_tren['Customer'] != '-']
            cust_prev = set(df_cust_period[df_cust_period['Sort_Bulan'] == periode_prev['Sort_Bulan']]['Customer'].unique())
            cust_now = set(df_cust_period[df_cust_period['Sort_Bulan'] == periode_now['Sort_Bulan']]['Customer'].unique())

            cust_churned = cust_prev - cust_now
            cust_new = cust_now - cust_prev
            cust_retained = cust_prev & cust_now

            cm1, cm2, cm3 = st.columns(3)
            cm1.metric("🆕 CUSTOMER BARU", f"{len(cust_new)} Customer",
                       delta=f"Hanya order di {periode_now['Periode']}")
            cm2.metric("⚠️ CUSTOMER HILANG", f"{len(cust_churned)} Customer",
                       delta=f"Order di {periode_prev['Periode']}, tidak lanjut", delta_color="inverse")
            cm3.metric("♻️ CUSTOMER BERTAHAN", f"{len(cust_retained)} Customer")

            if cust_churned:
                rev_prev_by_cust = (df_cust_period[
                    (df_cust_period['Sort_Bulan'] == periode_prev['Sort_Bulan'])
                    & (df_cust_period['Customer'].isin(cust_churned))
                ].groupby('Customer', as_index=False)['Revenue'].sum()
                 .rename(columns={'Revenue': f"Revenue {periode_prev['Periode']}"})
                 .sort_values(f"Revenue {periode_prev['Periode']}", ascending=False).head(10))
                rev_prev_by_cust[f"Revenue {periode_prev['Periode']}"] = rev_prev_by_cust[f"Revenue {periode_prev['Periode']}"].apply(format_rupiah)
                rev_prev_by_cust.index = range(1, len(rev_prev_by_cust) + 1)

                top_churn_name = rev_prev_by_cust.iloc[0]['Customer']
                st.markdown(f"""
                <div class="insight-box insight-warning">
                    <b>⚠️ Automated Insight:</b> Ada <b>{len(cust_churned)} customer</b> yang order di {periode_prev['Periode']} tapi tidak lanjut di {periode_now['Periode']}.
                    Yang paling besar kontribusinya sebelumnya adalah <b>{html.escape(str(top_churn_name))}</b>. Layak di-follow up ulang sebelum makin lama tidak aktif.
                </div>
                """, unsafe_allow_html=True)
                st.markdown("**🔟 Top 10 Customer Hilang (berdasarkan revenue bulan sebelumnya)**")
                st.dataframe(rev_prev_by_cust, use_container_width=True)
        else:
            st.info("Growth MoM & analisis Customer Churn butuh data minimal 2 bulan berbeda. Upload file bulan lain untuk mengaktifkan fitur ini.")

# ==========================================
# TAB 8: EXECUTIVE SUMMARY
# ==========================================
with tab8:
    st.header("🌐 Executive Summary (Master Global)")
    st.markdown("<p style='color:#74817B !important;'>Tabel ini <b>kebal terhadap filter Sidebar</b>. Menarik SEMUA data dari SEMUA file untuk membandingkan kinerja antar pilar KPI secara menyeluruh.</p>", unsafe_allow_html=True)

    tot_rev_global = df_global['Revenue'].sum()
    tot_resi_global = len(df_global)
    rekap_sco_global = df_global.groupby('SCO')['Revenue'].sum()
    best_sco_global = rekap_sco_global.idxmax() if not rekap_sco_global.empty else "-"
    best_sco_rev_global = rekap_sco_global.max() if not rekap_sco_global.empty else 0

    g1, g2, g3 = st.columns(3)
    g1.metric("🌍 TOTAL REVENUE (ALL KPI)", format_rupiah(tot_rev_global))
    g2.metric("📦 TOTAL RESI (ALL KPI)", f"{tot_resi_global} Resi")
    g3.metric("👑 MVP SCO (OVERALL)", best_sco_global, f"{format_rupiah(best_sco_rev_global)} Contributed")

    rekap_kpi_global = df_global.groupby('KPI')['Revenue'].sum().sort_values(ascending=False)
    if len(rekap_kpi_global) > 1:
        top_kpi_name = rekap_kpi_global.index[0]
        top_kpi_share = (rekap_kpi_global.iloc[0] / rekap_kpi_global.sum() * 100)
        st.markdown(f"""
        <div class="insight-box">
            <b>💡 Automated Insight:</b> Pilar <b>{html.escape(str(top_kpi_name))}</b> menjadi kontributor revenue terbesar secara keseluruhan dengan pangsa
            <b>{top_kpi_share:,.1f}%</b> dari total <b>{format_rupiah(tot_rev_global)}</b>. SCO <b>{html.escape(str(best_sco_global))}</b> jadi kontributor
            individu tertinggi lintas semua pilar KPI.
        </div>
        """, unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)
    st.subheader("📊 Komposisi Revenue SCO berdasarkan KPI")
    rekap_chart = df_global.groupby(['SCO', 'KPI'], as_index=False)['Revenue'].sum()
    chart_global = alt.Chart(rekap_chart).mark_bar(cornerRadiusTopLeft=3, cornerRadiusTopRight=3).encode(
        x=alt.X('SCO:N', sort='-y', title='Nama SCO'),
        y=alt.Y('Revenue:Q', title='Total Revenue (Rp)'),
        color=alt.Color('KPI:N', scale=alt.Scale(range=BRAND_CATEGORICAL), title='Jenis KPI'),
        tooltip=['SCO', 'KPI', 'Revenue']
    ).properties(height=450)
    st.altair_chart(chart_global, use_container_width=True)

    st.markdown("<br>", unsafe_allow_html=True)
    st.subheader("📋 Master Table Keseluruhan")

    pivot_resi = df_global.pivot_table(index='SCO', columns='KPI', values='Revenue', aggfunc='count', fill_value=0)
    pivot_resi['Total Resi Akhir'] = pivot_resi.sum(axis=1)

    pivot_rev = df_global.pivot_table(index='SCO', columns='KPI', values='Revenue', aggfunc='sum', fill_value=0)
    pivot_rev['Total Pendapatan Akhir'] = pivot_rev.sum(axis=1)

    pivot_resi.columns = [f"📦 Resi {c}" if c != 'Total Resi Akhir' else c for c in pivot_resi.columns]
    pivot_rev.columns = [f"💰 Rev {c}" if c != 'Total Pendapatan Akhir' else c for c in pivot_rev.columns]

    global_rekap = pd.concat([pivot_resi, pivot_rev], axis=1).reset_index()
    global_rekap = global_rekap.sort_values('Total Pendapatan Akhir', ascending=False)

    rev_cols = [c for c in global_rekap.columns if "Rev" in c or "Pendapatan" in c]
    for c in rev_cols:
        global_rekap[c] = global_rekap[c].apply(format_rupiah)

    global_rekap.index = range(1, len(global_rekap) + 1)
    st.dataframe(style_top_row(global_rekap), use_container_width=True)

# ==========================================
# TAB 9: ANALISA FAKTOR REVENUE
# ==========================================
with tab9:
    render_analisa_faktor(df_global)

# ==========================================
# FOOTER
# ==========================================
st.markdown("""
<div class="app-footer">
    📦 <b>Dashboard Enterprise KP Grand Taruma</b> · Dibangun untuk monitoring performa SCO Cash &amp; Cashless<br/>
    Dibuat dengan ❤️ oleh <b>Yusuf Zulkarnaen</b>
</div>
""", unsafe_allow_html=True)