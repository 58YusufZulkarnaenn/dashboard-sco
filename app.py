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


# Logo JNE 36 Melesat Hebat (di-embed agar tidak perlu file asset terpisah).
JNE_36_LOGO_B64 = (
    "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"
    "AAAAAAA="
)

# ==========================================
# 1. SETTING HALAMAN & INJEKSI CSS PREMIUM
# ==========================================
st.set_page_config(page_title="Dashboard SCO", page_icon="📦", layout="wide")

# ------------------------------------------
# PALET WARNA JNE-INSPIRED (navy, blue, dan red yang terukur)
# ------------------------------------------
# Navy menjadi fondasi, biru untuk elemen utama, dan merah hanya sebagai aksen.
# Nama konstanta BRAND_* lama dipertahankan agar seluruh chart existing tetap kompatibel.
JNE_NAVY = "#0B2238"
JNE_BLUE = "#17699F"
JNE_BLUE_LIGHT = "#63A9D8"
JNE_RED = "#D65A66"
JNE_RED_LIGHT = "#E58A91"
JNE_TEXT_MUTED = "#B5C7D8"

BRAND_TEAL = JNE_BLUE_LIGHT
BRAND_TEAL_DARK = JNE_BLUE
BRAND_GOLD = JNE_RED
BRAND_CYAN = "#3989BE"
BRAND_WHITE = "#F7FAFC"

# Palet kategorikal: dominan biru, dengan merah sebagai pembeda seperlunya.
BRAND_CATEGORICAL = [
    "#287DB2", "#D65A66", "#6EA7CF", "#A8C8DF",
    "#87434D", "#438DBB", "#E18B92", "#91AFC3"
]

# Gradasi biru untuk ranking revenue dan gradasi merah untuk ranking sekunder.
BRAND_SEQUENTIAL = ["#0B4A73", "#155F8E", "#2278A9", "#438FBB", "#70AED0", "#B4D8EB"]
BRAND_SEQUENTIAL_GOLD = ["#702A34", "#913642", "#B04450", "#C95662", "#DF7881", "#F0B2B7"]

def add_custom_css():
    st.markdown("""
    <style>
    /* Tipografi tetap sederhana agar dashboard terasa seperti produk enterprise. */
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

    :root {
        --jne-navy: #0B2238;
        --jne-navy-deep: #071A2B;
        --jne-blue: #17699F;
        --jne-blue-light: #63A9D8;
        --jne-red: #D65A66;
        --jne-muted: #B5C7D8;
        --jne-line: rgba(166, 198, 222, 0.16);
    }

    html, body, [class*="css"] {
        font-family: 'Plus Jakarta Sans', sans-serif !important;
    }

    [data-testid="stAppViewContainer"] {
        background: linear-gradient(135deg, #071A2B 0%, #0B2943 52%, #123B59 100%);
        color: #F7FAFC;
    }
    [data-testid="stHeader"] { background: rgba(0,0,0,0); }

    [data-testid="stSidebar"] {
        background: rgba(5, 21, 35, 0.94) !important;
        border-right: 1px solid rgba(99, 169, 216, 0.18);
    }
    [data-testid="stSidebar"] > div:first-child {
        background: transparent;
    }

    /* Identitas JNE pada sidebar: logo resmi ditampilkan di atas bidang putih yang bersih. */
    .sidebar-jne-brand {
        display: flex;
        justify-content: center;
        align-items: center;
        width: 100%;
        margin: 8px auto 22px;
    }
    .sidebar-jne-brand img {
        display: block;
        width: 168px;
        max-width: 82%;
        height: auto;
        padding: 5px;
        border-radius: 11px;
        background: #FFFFFF;
        border: 1px solid rgba(255, 255, 255, 0.78);
        box-shadow: 0 8px 22px rgba(0, 0, 0, 0.20);
    }

    /* KPI cards: tetap memakai struktur asli, hanya warna dan finishing yang berubah. */
    [data-testid="stMetric"] {
        background: linear-gradient(145deg, rgba(18, 53, 80, 0.72), rgba(10, 34, 55, 0.78));
        border: 1px solid rgba(166, 198, 222, 0.15);
        border-radius: 14px;
        padding: 20px;
        box-shadow: 0 8px 26px rgba(0, 0, 0, 0.18);
        transition: transform 0.22s ease, box-shadow 0.22s ease, border-color 0.22s ease;
    }
    [data-testid="stMetric"]:hover {
        transform: translateY(-2px);
        box-shadow: 0 12px 30px rgba(0, 0, 0, 0.25);
        border-color: rgba(99, 169, 216, 0.38);
    }
    [data-testid="stMetricLabel"] {
        color: var(--jne-muted) !important;
        font-weight: 600;
        font-size: 0.96rem;
    }
    [data-testid="stMetricValue"] {
        color: #8BC5E9 !important;
        font-weight: 800;
    }
    [data-testid="stMetricDelta"] { font-weight: 600; }

    /* Tabs: biru untuk tab aktif; merah hanya sebagai garis penanda tipis. */
    .stTabs [data-baseweb="tab-list"] {
        gap: 7px;
        background: rgba(5, 23, 39, 0.42);
        border: 1px solid rgba(166, 198, 222, 0.12);
        border-radius: 13px;
        padding: 8px;
        box-shadow: inset 0 1px 3px rgba(0,0,0,0.12);
    }
    .stTabs [data-baseweb="tab"] {
        background: transparent !important;
        border-radius: 9px !important;
        color: #B5C7D8 !important;
        padding: 9px 16px;
        font-weight: 600;
        transition: background 0.2s ease, color 0.2s ease;
    }
    .stTabs [aria-selected="true"] {
        background: rgba(23, 105, 159, 0.24) !important;
        color: #F7FAFC !important;
        border: 1px solid rgba(99, 169, 216, 0.28) !important;
        box-shadow: inset 0 -2px 0 var(--jne-red);
    }

    h1, h2, h3, p, .stMarkdown { color: #F2F6FA !important; }

    /* Insight: biru untuk informasi normal, merah untuk perhatian/peringatan. */
    .insight-box {
        background: linear-gradient(90deg, rgba(23, 105, 159, 0.20) 0%, rgba(23, 105, 159, 0.035) 100%);
        border-left: 4px solid #4A98C9;
        padding: 15px 20px;
        border-radius: 5px 12px 12px 5px;
        margin-bottom: 25px;
        font-size: 1.02rem;
        color: #E4EDF5;
        box-shadow: 0 4px 15px rgba(0,0,0,0.12);
        transition: box-shadow 0.22s ease;
    }
    .insight-box:hover { box-shadow: 0 6px 20px rgba(23, 105, 159, 0.16); }
    .insight-box.insight-warning {
        background: linear-gradient(90deg, rgba(214, 90, 102, 0.17) 0%, rgba(214, 90, 102, 0.025) 100%);
        border-left-color: var(--jne-red);
    }

    /* Chart, map, dan tabel mendapat border yang konsisten dan tidak terlalu ramai. */
    [data-testid="stVegaLiteChart"], [data-testid="stArrowVegaLiteChart"] {
        border-radius: 13px;
        padding: 9px;
        transition: box-shadow 0.25s ease, border-color 0.25s ease, background 0.25s ease;
        border: 1px solid transparent;
    }
    [data-testid="stVegaLiteChart"]:hover, [data-testid="stArrowVegaLiteChart"]:hover {
        box-shadow: 0 8px 26px rgba(23, 105, 159, 0.12);
        border-color: rgba(99, 169, 216, 0.22);
        background: rgba(255, 255, 255, 0.015);
    }
    [data-testid="stDeckGlJsonChart"] {
        border-radius: 13px;
        overflow: hidden;
        border: 1px solid rgba(166, 198, 222, 0.16);
        box-shadow: 0 8px 28px rgba(0, 0, 0, 0.22);
    }
    [data-testid="stDataFrame"] {
        border-radius: 13px;
        overflow: hidden;
        border: 1px solid rgba(166, 198, 222, 0.15);
        box-shadow: 0 7px 24px rgba(0, 0, 0, 0.18);
    }

    /* Form controls: disatukan dengan warna navy tanpa mengubah widget atau key. */
    [data-baseweb="select"] > div,
    [data-baseweb="input"] > div,
    [data-testid="stDateInput"] input,
    [data-testid="stTextInput"] input,
    [data-testid="stNumberInput"] input,
    [data-testid="stTextArea"] textarea {
        background-color: rgba(7, 28, 46, 0.82) !important;
        color: #F2F6FA !important;
        border-color: rgba(166, 198, 222, 0.22) !important;
        border-radius: 9px !important;
    }
    [data-baseweb="select"] > div:focus-within,
    [data-baseweb="input"] > div:focus-within,
    [data-testid="stDateInput"] input:focus,
    [data-testid="stTextInput"] input:focus,
    [data-testid="stNumberInput"] input:focus {
        border-color: rgba(99, 169, 216, 0.75) !important;
        box-shadow: 0 0 0 1px rgba(99, 169, 216, 0.25) !important;
    }

    .stButton > button, [data-testid="stDownloadButton"] > button {
        border-radius: 9px;
        border: 1px solid rgba(99, 169, 216, 0.30);
        font-weight: 650;
        transition: transform 0.18s ease, box-shadow 0.18s ease, border-color 0.18s ease;
    }
    .stButton > button[kind="primary"],
    [data-testid="stDownloadButton"] > button {
        background: linear-gradient(115deg, #145987, #1C75AD);
        color: #FFFFFF;
    }
    .stButton > button:hover, [data-testid="stDownloadButton"] > button:hover {
        border-color: rgba(214, 90, 102, 0.65);
        box-shadow: 0 5px 16px rgba(0,0,0,0.18);
        transform: translateY(-1px);
    }
    [data-testid="stExpander"] {
        border: 1px solid rgba(166, 198, 222, 0.15);
        border-radius: 11px;
        background: rgba(7, 28, 46, 0.24);
    }

    /* Footer dan toast. */
    .app-footer {
        text-align: center;
        color: var(--jne-muted);
        padding: 28px 0 10px 0;
        font-size: 0.85rem;
        opacity: 0.86;
        border-top: 1px solid rgba(166, 198, 222, 0.12);
        margin-top: 30px;
    }
    .app-footer b { color: #8BC5E9; }
    [data-testid="stToast"] {
        background: rgba(7, 26, 43, 0.97) !important;
        border: 1px solid rgba(99, 169, 216, 0.30) !important;
        border-radius: 11px !important;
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
# 2. TEMA ALTAIR GLOBAL (SEAMLESS BACKGROUND)
# ==========================================
def altair_dark_theme():
    return {
        "config": {
            "background": "transparent",
            "view": {"stroke": "transparent"},
            "axis": {
                "labelColor": "#B5C7D8",
                "titleColor": "#B5C7D8",
                "gridColor": "rgba(181,199,216,0.10)",
                "domainColor": "rgba(181,199,216,0.20)",
                "tickColor": "rgba(181,199,216,0.16)"
            },
            "legend": {
                "labelColor": "#B5C7D8",
                "titleColor": "#B5C7D8"
            },
            "title": {"color": "#ffffff"},
            "range": {
                "category": BRAND_CATEGORICAL,
                "heatmap": BRAND_SEQUENTIAL,
                "ramp": BRAND_SEQUENTIAL
            }
        }
    }
alt.themes.register("dark_custom", altair_dark_theme)
alt.themes.enable("dark_custom")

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
            return ['background-color: rgba(255, 209, 102, 0.18); font-weight: 700;'] * len(row)
        return [''] * len(row)

    return df.style.apply(_highlight, axis=1)

# ==========================================
# FITUR: ANALISA FAKTOR REVENUE
# ==========================================
WARNA_TURUN = JNE_RED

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
    st.markdown("<p style='color:#B5C7D8 !important;'>Bandingkan dua periode untuk gabungan semua KPI (Cash + Cashless). Halaman ini <b>tidak terpengaruh filter Sidebar</b>.</p>", unsafe_allow_html=True)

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
    st.markdown(
        f"<div class='sidebar-jne-brand'><img src='data:image/webp;base64,{JNE_36_LOGO_B64}' "
        "alt='JNE 36 Melesat Hebat'></div>",
        unsafe_allow_html=True
    )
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
# TAMPILAN DASHBOARD (HERO HEADER)
# ==========================================
st.markdown(f"""
<div style="
    position: relative;
    width: 100%;
    padding: 110px 32px;
    border-radius: 20px;
    margin-bottom: 25px;
    background: linear-gradient(90deg, rgba(5, 23, 39, 0.82) 0%, rgba(9, 39, 63, 0.48) 52%, rgba(5, 23, 39, 0.08) 100%),
                url('data:image/jpeg;base64,{HEADER_PHOTO_B64}');
    background-size: cover;
    background-position: center 80%;
    border: 1px solid rgba(99, 169, 216, 0.32);
    box-shadow: 0 10px 35px rgba(0, 0, 0, 0.5);
    overflow: hidden;
">
    <div style="position: relative; z-index: 2; max-width: 75%;">
        <div style="font-size: 2.2rem; font-weight: 800; color: #ffffff; line-height: 1.2; text-shadow: 0 2px 10px rgba(0,0,0,0.85);">
            📊 Dashboard Enterprise KP Grand Taruma
        </div>
        <div style="color: #8BC5E9; font-size: 1.15rem; font-weight: 700; margin-top: 8px; text-shadow: 0 2px 8px rgba(0,0,0,0.85);">
            By Yusuf Zulkarnaen
        </div>
        <div style="color: #e6f1ff; font-size: 0.95rem; font-weight: 600; margin-top: 14px; opacity: 0.95;">
            Sedang menampilkan analitik untuk pilar: <b style="color: #E58A91; text-transform: uppercase;">{selected_kpi}</b>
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
            st.markdown("<p style='color:#B5C7D8; font-size:0.9rem;'>Gradasi biru ke merah dan tinggi pilar menandakan tingginya jumlah resi. (Bisa di-zoom, geser, klik kanan tahan untuk memutar 3D)</p>", unsafe_allow_html=True)

            max_resi = map_df['Total Resi'].max()
            min_resi = map_df['Total Resi'].min()

            def get_color(resi):
                if max_resi == min_resi:
                    norm = 0.5
                else:
                    norm = (resi - min_resi) / (max_resi - min_resi)
                start = (23, 105, 159)
                end = (214, 90, 102)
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
                    "html": "<b style='color:#8BC5E9;'>📍 {Destination}</b><br/>📦 Resi: {Total Resi}<br/>💰 Rev: Rp {Revenue}",
                    "style": {
                        "backgroundColor": "rgba(7, 26, 43, 0.97)",
                        "color": "#E4EDF5",
                        "border": "1px solid rgba(99, 169, 216, 0.42)",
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
    st.markdown(f"<p style='color:#B5C7D8 !important;'>Menarik data {selected_kpi} dari seluruh file (tidak terpengaruh rentang tanggal di sidebar).</p>", unsafe_allow_html=True)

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
            st.markdown(f"<p style='color:#B5C7D8; font-size:0.9rem;'>Membandingkan customer unik yang order di <b>{periode_prev['Periode']}</b> vs <b>{periode_now['Periode']}</b>.</p>", unsafe_allow_html=True)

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
    st.markdown("<p style='color:#B5C7D8 !important;'>Tabel ini <b>kebal terhadap filter Sidebar</b>. Menarik SEMUA data dari SEMUA file untuk membandingkan kinerja antar pilar KPI secara menyeluruh.</p>", unsafe_allow_html=True)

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
