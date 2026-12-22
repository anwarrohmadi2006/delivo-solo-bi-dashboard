"""Dashboard BI, DSS otomatis, dan peramalan SARIMA untuk Delivo Solo (Kelompok H)."""

# Mengimpor pustaka standar, keamanan, pengolahan data, visualisasi, dan pemodelan deret waktu
import datetime as dt
import hmac
import json
import warnings
from pathlib import Path

import numpy as np
import openpyxl
import pandas as pd
import plotly.graph_objects as go
import requests
import streamlit as st
from plotly.subplots import make_subplots
from scipy import stats
from statsmodels.stats.diagnostic import acorr_ljungbox, het_arch
from statsmodels.tsa.statespace.sarimax import SARIMAX
from statsmodels.tsa.stattools import acf, adfuller, pacf

# Meredam peringatan minor optimasi agar tampilan antarmuka tetap bersih
warnings.filterwarnings("ignore")

# Menetapkan jalur direktori lokal dan paket deploy mandiri agar siap diunggah ke GitHub/Streamlit Cloud
BASE_DIR = Path(__file__).resolve().parent
ROOT_DIR = BASE_DIR.parent
DATA_DIR = BASE_DIR / "data"
LOGO_SHARP_PATH = BASE_DIR / "delivo_logo_sharp.png"
LOGO_FALLBACK_PATH = BASE_DIR / "ADW_APP_DASHBOARD-main" / "Logo DELIVO.png"
ICON_PATH = BASE_DIR / "delivo_icon.png"
TARGET_JSON_PATH = BASE_DIR / "target_realistis_delivo.json"
DW_PATH = (DATA_DIR / "02_DataWarehouse_MultiKurir_Rumus.xlsx") if (DATA_DIR / "02_DataWarehouse_MultiKurir_Rumus.xlsx").exists() else (ROOT_DIR / "Kelompok_H" / "Kelompok H" / "02_DataWarehouse_MultiKurir_Rumus.xlsx")
STAGING_CLEAN_PATH = (DATA_DIR / "01_Staging_ETL_MultiKurir_Rumus_Clean.xlsx") if (DATA_DIR / "01_Staging_ETL_MultiKurir_Rumus_Clean.xlsx").exists() else (BASE_DIR / "01_Staging_ETL_MultiKurir_Rumus_Clean.xlsx")
STAGING_PATH = STAGING_CLEAN_PATH if STAGING_CLEAN_PATH.exists() else (ROOT_DIR / "Kelompok_H" / "Kelompok H" / "01_Staging_ETL_MultiKurir_Rumus.xlsx")
PEAK_CSV_PATH = DATA_DIR / "peak_hours_daily.csv"
RAW_XLSX_PATH = ROOT_DIR / "TUGAS BAGASSSS.xlsx"

# Mengonfigurasi identitas halaman dashboard Delivo Solo
st.set_page_config(
    page_title="BI & DSS Delivo Solo (Multi-Ekspedisi)",
    page_icon=str(ICON_PATH) if ICON_PATH.exists() else None,
    layout="wide",
    initial_sidebar_state="auto",
)

# Menetapkan token warna netral terang dan aksen resmi Delivo sesuai prinsip unslop
BG_PAGE = "#F4F6F9"
BG_SURFACE = "#FFFFFF"
BG_SUBTLE = "#EEF1F5"
BORDER = "#E2E6EC"
INK_PRIMARY = "#111827"
INK_SECONDARY = "#4B5563"
INK_MUTED = "#6B7280"
ACCENT = "#1A1F5C"
ACCENT_MID = "#2E75B6"
HIGHLIGHT = "#C96A2A"
BAR_MUTED = "#CBD5E1"
GREEN_BG, GREEN_TXT = "#ECFDF5", "#166534"
AMBER_BG, AMBER_TXT = "#FFF7ED", "#B45309"
NEUTRAL_BG, NEUTRAL_TXT = "#F1F3F6", "#374151"
RED_BG, RED_TXT = "#FEF2F2", "#B91C1C"

PLOTLY_CFG = {"displayModeBar": False, "responsive": True}
URUTAN_KURIR = ["Lion", "WAHANA", "JNE", "JNT", "TIKI"]
HARI_LIBUR_Q3 = {"2026-08-17", "2026-08-25"}

# Menerapkan gaya antarmuka terang terkunci, tipografi IBM Plex Sans/Mono, dan jarak kelipatan 4px
st.markdown(
    f"""
    <style>
    @import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@400;500&family=IBM+Plex+Sans:wght@400;500;600&display=swap');

    :root {{
        color-scheme: light !important;
        --bg-page: {BG_PAGE};
        --bg-surface: {BG_SURFACE};
        --bg-subtle: {BG_SUBTLE};
        --border: {BORDER};
        --ink-1: {INK_PRIMARY};
        --ink-2: {INK_SECONDARY};
        --ink-3: {INK_MUTED};
        --accent: {ACCENT};
        --highlight: {HIGHLIGHT};
    }}

    html, body, .stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"] {{
        font-family: 'IBM Plex Sans', -apple-system, BlinkMacSystemFont, sans-serif !important;
        color: {INK_PRIMARY} !important;
        background-color: {BG_PAGE} !important;
        color-scheme: light !important;
    }}

    /* Mengunci sidebar dan elemen header tetap terang pada semua preferensi browser */
    section[data-testid="stSidebar"] {{
        background-color: {BG_SURFACE} !important;
        border-right: 1px solid {BORDER} !important;
    }}
    section[data-testid="stSidebar"] > div {{
        background-color: {BG_SURFACE} !important;
    }}
    section[data-testid="stSidebar"] label,
    section[data-testid="stSidebar"] p {{
        color: {INK_PRIMARY};
    }}
    /* Menata chip multiselect agar tenang, kontras tinggi, dan mudah dibaca */
    span[data-baseweb="tag"] {{
        background-color: #EEF1F7 !important;
        border: 1px solid #D1D8E8 !important;
        border-radius: 6px !important;
    }}
    span[data-baseweb="tag"] span {{
        color: {ACCENT} !important;
        font-weight: 500 !important;
        font-size: 0.78rem !important;
    }}
    span[data-baseweb="tag"] svg {{
        fill: {ACCENT} !important;
    }}
    /* Menyesuaikan warna tombol kontrol segmen dan radio agar kontras */
    div[data-testid="stSegmentedControl"] button {{
        background-color: {BG_SURFACE} !important;
        color: {INK_SECONDARY} !important;
        border-color: {BORDER} !important;
    }}
    div[data-testid="stSegmentedControl"] button[aria-pressed="true"],
    div[data-testid="stSegmentedControl"] button[aria-checked="true"] {{
        background-color: #EEF1F7 !important;
        color: {ACCENT} !important;
        border-color: {ACCENT} !important;
    }}
    header[data-testid="stHeader"], .stAppHeader {{
        background-color: {BG_PAGE} !important;
    }}

    /* Mengatur ruang kerja utama agar proporsional di desktop dan rapi di layar ponsel */
    .block-container, .stMainBlockContainer {{
        padding-top: 2.5rem !important;
        padding-bottom: 3rem !important;
        padding-left: 1.5rem !important;
        padding-right: 1.5rem !important;
        max-width: 1440px !important;
    }}

    /* Mengunci warna kontrol interaktif Streamlit agar tidak berubah hitam di dark mode OS */
    .stButton > button {{
        background-color: {BG_SURFACE} !important;
        color: {INK_PRIMARY} !important;
        border: 1px solid {BORDER} !important;
        border-radius: 8px !important;
        font-weight: 500 !important;
        font-size: 0.875rem !important;
        padding: 0.5rem 0.75rem !important;
        box-shadow: none !important;
        transition: background-color 140ms ease, border-color 140ms ease !important;
    }}
    .stButton > button:hover {{
        background-color: {BG_SUBTLE} !important;
        border-color: #CBD5E1 !important;
        color: {INK_PRIMARY} !important;
    }}
    .stButton > button p, .stButton > button span {{
        color: {INK_PRIMARY} !important;
    }}

    .stDownloadButton > button {{
        background-color: {ACCENT} !important;
        color: #FFFFFF !important;
        border: 1px solid {ACCENT} !important;
        border-radius: 8px !important;
        font-weight: 500 !important;
        font-size: 0.875rem !important;
    }}
    .stDownloadButton > button p, .stDownloadButton > button span {{
        color: #FFFFFF !important;
    }}

    /* Mengunci keterbacaan label checkbox, radio, slider, dan input tanggal */
    div[data-testid="stCheckbox"] label,
    div[data-testid="stCheckbox"] label p,
    div[data-testid="stCheckbox"] label span,
    div[data-testid="stRadio"] label,
    div[data-testid="stRadio"] label p,
    div[data-testid="stSlider"] label,
    div[data-testid="stSlider"] label p,
    div[data-testid="stSelectSlider"] label,
    div[data-testid="stSelectSlider"] label p,
    div[data-testid="stMultiSelect"] label,
    div[data-testid="stMultiSelect"] label p,
    div[data-testid="stDateInput"] label,
    div[data-testid="stDateInput"] label p {{
        color: {INK_PRIMARY} !important;
    }}
    div[data-baseweb="input"], div[data-baseweb="select"] > div {{
        background-color: {BG_SURFACE} !important;
        color: {INK_PRIMARY} !important;
        border-color: {BORDER} !important;
        border-radius: 8px !important;
    }}
    code {{
        font-family: 'IBM Plex Mono', monospace !important;
        background-color: {BG_SUBTLE} !important;
        color: {INK_PRIMARY} !important;
        border: 1px solid {BORDER} !important;
        border-radius: 6px !important;
        padding: 0.1rem 0.35rem !important;
        font-size: 0.8em !important;
    }}

    /* Merapikan tab navigasi agar tenang dengan garis bawah aktif yang jelas */
    div[data-baseweb="tab-list"] {{
        gap: 4px;
        border-bottom: 1px solid {BORDER};
        margin-bottom: 16px;
        overflow-x: auto;
    }}
    button[data-baseweb="tab"] {{
        font-family: 'IBM Plex Sans', sans-serif !important;
        font-weight: 500 !important;
        font-size: 0.875rem !important;
        color: {INK_SECONDARY} !important;
        border-radius: 8px 8px 0 0 !important;
        padding: 8px 14px !important;
        background-color: transparent !important;
        border: none !important;
        white-space: nowrap;
    }}
    button[data-baseweb="tab"]:hover {{
        color: {INK_PRIMARY} !important;
        background-color: {BG_SUBTLE} !important;
    }}
    button[data-baseweb="tab"][aria-selected="true"] {{
        color: {ACCENT} !important;
        background-color: transparent !important;
        border-bottom: 2px solid {ACCENT} !important;
    }}
    div[data-baseweb="tab-highlight"] {{ display: none !important; }}

    /* Merapikan spasi sidebar agar kelompok kontrol mudah dipindai */
    .sidebar-section-label {{
        font-size: 0.78rem;
        font-weight: 500;
        color: {INK_MUTED};
        margin: 20px 0 8px 0;
    }}
    .sync-box {{
        background: {BG_PAGE};
        border: none;
        border-radius: 10px;
        padding: 10px 12px;
        font-size: 0.8rem;
        color: {INK_SECONDARY};
        line-height: 1.5;
        margin: 12px 0 12px 0;
    }}
    .status-dot {{
        display: inline-block;
        width: 7px;
        height: 7px;
        border-radius: 50%;
        margin-right: 6px;
        vertical-align: middle;
    }}

    /* Menata tipografi halaman dengan bobot 400-600 dan angka tabular */
    .page-title {{
        font-size: 1.4rem;
        font-weight: 600;
        color: {INK_PRIMARY};
        letter-spacing: -0.02em;
        line-height: 1.25;
        margin: 0 0 4px 0;
    }}
    .page-sub {{
        font-size: 0.875rem;
        font-weight: 400;
        color: {INK_MUTED};
        margin: 0 0 16px 0;
    }}
    .section-head {{
        font-size: 1rem;
        font-weight: 600;
        color: {INK_PRIMARY};
        margin: 20px 0 4px 0;
    }}
    .section-desc {{
        font-size: 0.8125rem;
        color: {INK_MUTED};
        margin: 0 0 10px 0;
    }}

    /* Menata kisi kartu KPI agar tinggi sejajar sempurna dan teks tidak terpotong di berbagai layar */
    .kpi-grid-5 {{
        display: grid;
        grid-template-columns: repeat(5, minmax(0, 1fr));
        gap: 12px;
        align-items: stretch;
        margin: 4px 0 6px 0;
    }}
    .kpi-grid-4 {{
        display: grid;
        grid-template-columns: 1.28fr 1fr 1fr 1fr;
        gap: 12px;
        align-items: stretch;
        margin: 8px 0 14px 0;
    }}
    .kpi-card, .kpi-card-focus {{
        box-sizing: border-box;
        background: {BG_SURFACE};
        border: none;
        border-radius: 12px;
        padding: 16px 16px;
        box-shadow: 0 1px 3px rgba(17, 24, 39, 0.05);
        display: flex;
        flex-direction: column;
        justify-content: space-between;
        min-height: 142px;
        height: 100%;
        min-width: 0;
        overflow: hidden;
    }}
    .kpi-card-focus {{
        box-shadow: 0 2px 6px rgba(26, 31, 92, 0.08);
    }}
    .kpi-card-focus .kpi-label {{
        color: {ACCENT};
        font-weight: 600;
    }}
    .kpi-top {{
        display: flex;
        flex-direction: column;
        gap: 6px;
        min-width: 0;
    }}
    .kpi-bottom {{
        display: flex;
        flex-direction: column;
        align-items: flex-start;
        gap: 6px;
        margin-top: 10px;
    }}
    .kpi-label {{
        font-size: 0.78rem;
        font-weight: 500;
        color: {INK_SECONDARY};
        line-height: 1.3;
        min-height: 2.1em;
    }}
    .kpi-value {{
        font-size: clamp(1.02rem, 1.28vw, 1.38rem);
        font-weight: 600;
        color: {INK_PRIMARY};
        font-variant-numeric: tabular-nums;
        line-height: 1.2;
        white-space: nowrap;
        overflow: hidden;
        text-overflow: ellipsis;
    }}
    .kpi-value-model {{
        font-size: clamp(0.8rem, 0.96vw, 1.04rem);
        font-family: 'IBM Plex Mono', monospace;
        font-weight: 600;
        color: {INK_PRIMARY};
        line-height: 1.25;
        white-space: nowrap;
        letter-spacing: -0.02em;
    }}
    .kpi-tag {{
        display: inline-block;
        padding: 2px 8px;
        border-radius: 6px;
        font-size: 0.72rem;
        font-weight: 500;
        font-variant-numeric: tabular-nums;
        white-space: nowrap;
    }}
    .kpi-sub {{
        font-size: 0.74rem;
        color: {INK_MUTED};
        font-variant-numeric: tabular-nums;
        line-height: 1.3;
    }}
    @media (max-width: 1200px) {{
        .kpi-grid-5 {{
            grid-template-columns: repeat(3, minmax(0, 1fr));
        }}
        .kpi-grid-4 {{
            grid-template-columns: repeat(2, minmax(0, 1fr));
        }}
        .kpi-value-model {{
            font-size: 0.98rem;
        }}
    }}
    @media (max-width: 640px) {{
        .kpi-grid-5, .kpi-grid-4 {{
            grid-template-columns: 1fr;
        }}
        .kpi-card, .kpi-card-focus {{
            min-height: 0;
        }}
    }}

    /* Menata kotak catatan dan ringkasan tanpa border agar selaras dengan kartu KPI */
    .plain-note {{
        background: {BG_SURFACE};
        border: none;
        border-radius: 10px;
        padding: 12px 16px;
        font-size: 0.84rem;
        color: {INK_SECONDARY};
        line-height: 1.55;
        box-shadow: 0 1px 2px rgba(17, 24, 39, 0.04);
        margin: 12px 0;
    }}
    .insight-line {{
        background: {BG_SURFACE};
        border: none;
        border-radius: 10px;
        padding: 10px 14px;
        font-size: 0.8125rem;
        color: {INK_SECONDARY};
        line-height: 1.5;
        box-shadow: 0 1px 2px rgba(17, 24, 39, 0.04);
        margin: -6px 0 16px 0;
    }}
    .insight-line strong {{
        color: {INK_PRIMARY};
        font-weight: 600;
    }}

    /* Menata kartu arsitektur empat tahap tanpa border dengan bayangan lembut */
    .rek-grid-4 {{
        display: grid;
        grid-template-columns: repeat(4, minmax(0, 1fr));
        gap: 12px;
        align-items: stretch;
        margin: 6px 0 10px 0;
    }}
    .arch-box {{
        box-sizing: border-box;
        background: {BG_SURFACE};
        border: none;
        border-radius: 12px;
        padding: 16px;
        box-shadow: 0 1px 3px rgba(17, 24, 39, 0.05);
        height: 100%;
        display: flex;
        flex-direction: column;
    }}
    @media (max-width: 1100px) {{
        .rek-grid-4 {{
            grid-template-columns: repeat(2, minmax(0, 1fr));
        }}
    }}
    @media (max-width: 640px) {{
        .rek-grid-4 {{
            grid-template-columns: 1fr;
        }}
    }}
    .clean-table-wrap {{
        background: {BG_SURFACE};
        border-radius: 12px;
        box-shadow: 0 1px 3px rgba(17, 24, 39, 0.05);
        overflow-x: auto;
        margin: 4px 0 12px 0;
    }}
    table.clean-table {{
        width: 100%;
        border-collapse: collapse;
        font-size: 0.8125rem;
        line-height: 1.45;
        color: {INK_SECONDARY};
    }}
    table.clean-table th {{
        text-align: left;
        font-weight: 600;
        color: {INK_PRIMARY};
        background: #F8FAFC;
        padding: 10px 12px;
        border-bottom: 1px solid {BORDER};
        white-space: nowrap;
    }}
    table.clean-table td {{
        padding: 10px 12px;
        border-bottom: 1px solid #F1F5F9;
        vertical-align: top;
    }}
    table.clean-table tr:last-child td {{
        border-bottom: none;
    }}
    .arch-step {{
        font-size: 0.75rem;
        font-weight: 500;
        color: {ACCENT};
        font-family: 'IBM Plex Mono', monospace;
    }}
    .arch-title {{
        font-size: 0.95rem;
        font-weight: 600;
        color: {INK_PRIMARY};
        margin: 4px 0 6px 0;
    }}
    .arch-text {{
        font-size: 0.8125rem;
        color: {INK_SECONDARY};
        line-height: 1.5;
    }}

    /* Menata kartu grafik berlatar putih tanpa border agar bersih di desktop dan ponsel */
    div[data-testid="stPlotlyChart"] {{
        background: {BG_SURFACE};
        border: none;
        border-radius: 12px;
        padding: 10px 10px 6px 10px;
        box-shadow: 0 1px 3px rgba(17, 24, 39, 0.05);
        overflow: hidden;
    }}

    @media (max-width: 768px) {{
        .block-container, .stMainBlockContainer {{
            padding-left: 0.75rem !important;
            padding-right: 0.75rem !important;
        }}
        .kpi-value {{
            font-size: 1.25rem;
        }}
    }}
    </style>
    """,
    unsafe_allow_html=True,
)


# Memeriksa kata sandi akses dashboard memakai perbandingan aman hmac.compare_digest
def cek_password_gate() -> bool:
    try:
        pwd_rahasia = str(st.secrets.get("DASHBOARD_PASSWORD", "")).strip()
    except Exception:
        pwd_rahasia = ""
    if not pwd_rahasia:
        return True
    if st.session_state.get("auth_ok"):
        return True

    st.markdown("<div style='height:8vh;'></div>", unsafe_allow_html=True)
    _, col_mid, _ = st.columns([1.2, 1.35, 1.2])
    with col_mid:
        logo_aktif = LOGO_SHARP_PATH if LOGO_SHARP_PATH.exists() else LOGO_FALLBACK_PATH
        if logo_aktif.exists():
            st.image(str(logo_aktif), width=230)
        st.markdown(
            '<div class="plain-note" style="padding:24px 26px;margin-top:14px;">'
            '<div style="font-size:1.25rem;font-weight:600;color:#111827;margin-bottom:4px;">Akses Dashboard Delivo Solo</div>'
            '<div style="font-size:0.85rem;color:#6B7280;">Masukkan kata sandi untuk membuka laporan Business Intelligence dan Decision Support System.</div>'
            '</div>',
            unsafe_allow_html=True,
        )
        with st.form("form_login"):
            masukan = st.text_input("Kata sandi", type="password", placeholder="Masukkan kata sandi")
            kirim = st.form_submit_button("Masuk ke Dashboard", width="stretch")
            if kirim:
                if hmac.compare_digest(masukan, pwd_rahasia):
                    st.session_state["auth_ok"] = True
                    st.rerun()
                else:
                    st.error("Kata sandi tidak sesuai")
    return False


# Memformat nilai angka Rupiah dengan pemisah ribuan titik ala Indonesia
def fmt_rp(nilai: float) -> str:
    return f"Rp {int(round(nilai)):,}".replace(",", ".")


# Memformat angka desimal dengan pemisah koma Indonesia
def fmt_id(nilai: float, desimal: int = 2) -> str:
    s = f"{nilai:,.{desimal}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


# Menerapkan tata letak terang seragam pada seluruh grafik Plotly agar kontras dan rapi di mobile
def tata_plotly(fig: go.Figure, judul: str, tinggi: int = 340, y_judul: str = "", t_margin: int = 74, b_margin: int = 44, leg_y: float = 1.13) -> go.Figure:
    fig.update_layout(
        title=dict(
            text=judul,
            x=0.0,
            xanchor="left",
            y=0.96,
            yanchor="top",
            font=dict(family="IBM Plex Sans, sans-serif", size=14, color=INK_PRIMARY),
        ),
        font=dict(family="IBM Plex Sans, sans-serif", size=12, color=INK_SECONDARY),
        paper_bgcolor=BG_SURFACE,
        plot_bgcolor=BG_SURFACE,
        height=tinggi,
        yaxis_title=y_judul,
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=leg_y,
            xanchor="left",
            x=0.0,
            font=dict(size=11, color=INK_SECONDARY),
            bgcolor="rgba(255,255,255,0)",
        ),
        margin=dict(l=48, r=18, t=t_margin, b=b_margin),
        hoverlabel=dict(bgcolor=BG_SURFACE, bordercolor=BORDER, font=dict(color=INK_PRIMARY, size=12)),
    )
    fig.update_xaxes(
        showgrid=False,
        linecolor=BORDER,
        tickfont=dict(color=INK_SECONDARY, size=11),
        title_font=dict(color=INK_SECONDARY, size=11),
    )
    fig.update_yaxes(
        gridcolor="#ECEFF3",
        zerolinecolor=BORDER,
        tickfont=dict(color=INK_SECONDARY, size=11),
        title_font=dict(color=INK_SECONDARY, size=11),
    )
    return fig


# Merender kartu KPI berbingkai netral tanpa emoji atau warna latar berlebih
def kartu_kpi(label: str, value: str, badge: str, bg: str = NEUTRAL_BG, txt: str = NEUTRAL_TXT, sub: str = "", focus: bool = False, compact_val: bool = False) -> str:
    cls = "kpi-card-focus" if focus else "kpi-card"
    val_cls = "kpi-value-model" if compact_val else "kpi-value"
    sub_html = f'<div class="kpi-sub">{sub}</div>' if sub else '<div class="kpi-sub">&nbsp;</div>'
    return (
        f'<div class="{cls}">'
        f'<div class="kpi-top">'
        f'<div class="kpi-label">{label}</div>'
        f'<div class="{val_cls}" title="{value}">{value}</div>'
        f'</div>'
        f'<div class="kpi-bottom">'
        f'<span class="kpi-tag" style="background:{bg};color:{txt};">{badge}</span>'
        f"{sub_html}"
        f'</div>'
        f'</div>'
    )


# Memuat berkas target realistis berbasis riset pasar BPS dan IMARC/Ken Research
@st.cache_data(ttl=600)
def muat_target_realistis() -> dict:
    if TARGET_JSON_PATH.exists():
        return json.loads(TARGET_JSON_PATH.read_text(encoding="utf-8"))
    return {}


# Mencoba menarik data langsung dari API Web App Apps Script (doPost + token)
def tarik_api_apps_script() -> dict | None:
    try:
        url = str(st.secrets.get("APPS_SCRIPT_API_URL", "")).strip()
        token = str(st.secrets.get("APPS_SCRIPT_API_TOKEN", "")).strip()
        if not url or not token or "GANTI_DENGAN" in url:
            return None
        resp = requests.post(url, json={"token": token}, timeout=45)
        if resp.status_code != 200:
            return {"ok": False, "error": f"HTTP {resp.status_code}"}
        payload = resp.json()
        if not payload.get("ok"):
            return {"ok": False, "error": str(payload.get("error", "API ditolak"))}
        return payload
    except Exception as exc:
        return {"ok": False, "error": str(exc)[:60]}


# Mengonversi kolom tanggal dari JSON Apps Script (UTC ISO) menjadi tanggal lokal WIB tanpa pergeseran hari
def konversi_tanggal_wib(seri: pd.Series) -> pd.Series:
    dt_utc = pd.to_datetime(seri, errors="coerce", utc=True)
    return dt_utc.dt.tz_convert("Asia/Jakarta").dt.tz_localize(None).dt.normalize()


# Membaca satu sheet Excel secara cepat menggunakan openpyxl mode baca
def baca_sheet_df(path_xlsx: Path, nama_sheet: str) -> pd.DataFrame:
    wb = openpyxl.load_workbook(path_xlsx, data_only=True, read_only=True)
    ws = wb[nama_sheet]
    rows = [r for r in ws.iter_rows(values_only=True) if any(v is not None for v in r)]
    wb.close()
    if not rows:
        return pd.DataFrame()
    return pd.DataFrame(rows[1:], columns=rows[0])


# Membangun seluruh tabel analitik langsung dari payload JSON batch Apps Script
def bangun_data_dari_api(api_data: dict, rt_fallback: pd.DataFrame) -> dict | None:
    fs_rows = api_data.get("fact_shipment") or []
    if not fs_rows:
        return None
    fs = pd.DataFrame(fs_rows)
    if fs.empty or "tanggal" not in fs.columns or "omzet_bersih_rp" not in fs.columns:
        return None

    fs["tanggal"] = konversi_tanggal_wib(fs["tanggal"])
    fs = fs.dropna(subset=["tanggal"]).copy()
    fs["nama_kurir"] = fs["kurir"].astype(str).str.strip()
    fs["nama_pengirim_clean"] = fs["nama_pengirim_clean"].astype(str).str.strip()
    fs["nama_layanan"] = fs["layanan_clean"].astype(str).str.strip()
    fs["jumlah_resi"] = 1
    fs["berat_kg"] = pd.to_numeric(fs["berat_kg"], errors="coerce").fillna(0.0)
    fs["omzet_bersih_rp"] = pd.to_numeric(fs["omzet_bersih_rp"], errors="coerce").fillna(0).astype(int)
    fs["is_big_cargo"] = pd.to_numeric(fs.get("is_big_cargo", 0), errors="coerce").fillna(0).astype(int)
    fs["waktu_key"] = fs["tanggal"].dt.strftime("%Y%m%d").astype(int)

    # Menghitung segmen pengirim sesuai aturan DIM_SHIPPER (VIP >=50, Aktif 10-49, Reguler <10)
    cnt_shipper = fs.groupby("nama_pengirim_clean")["jumlah_resi"].sum()
    peta_segmen = cnt_shipper.apply(lambda n: "VIP" if n >= 50 else ("Aktif" if n >= 10 else "Reguler"))
    fs["segmen_pengirim"] = fs["nama_pengirim_clean"].map(peta_segmen).fillna("Reguler")
    daftar_shipper = sorted(fs["nama_pengirim_clean"].unique().tolist())
    peta_sk = {nama: i + 1 for i, nama in enumerate(daftar_shipper)}
    fs["shipper_key"] = fs["nama_pengirim_clean"].map(peta_sk).astype(int)

    peta_kk = {k: i + 1 for i, k in enumerate(URUTAN_KURIR)}
    fs["kurir_key"] = fs["nama_kurir"].map(peta_kk).fillna(99).astype(int)
    fs["kategori_segmen"] = fs["nama_kurir"]
    fs["kategori_layanan"] = fs["nama_layanan"]

    peta_hari = {0: "Senin", 1: "Selasa", 2: "Rabu", 3: "Kamis", 4: "Jumat", 5: "Sabtu", 6: "Minggu"}
    peta_bln = {1: "Januari", 2: "Februari", 3: "Maret", 4: "April", 5: "Mei", 6: "Juni", 7: "Juli", 8: "Agustus", 9: "September", 10: "Oktober", 11: "November", 12: "Desember"}
    tgl_range = pd.date_range(fs["tanggal"].min(), fs["tanggal"].max(), freq="D")
    dw_t = pd.DataFrame({"tanggal": tgl_range})
    dw_t["waktu_key"] = dw_t["tanggal"].dt.strftime("%Y%m%d").astype(int)
    dw_t["bulan"] = dw_t["tanggal"].dt.month
    dw_t["nama_bulan"] = dw_t["bulan"].map(peta_bln)
    dw_t["bulan_key"] = dw_t["tanggal"].dt.strftime("%Y-%m")
    dw_t["minggu_ke"] = dw_t["tanggal"].dt.isocalendar().week.astype(int)
    dw_t["nama_hari"] = dw_t["tanggal"].dt.dayofweek.map(peta_hari)
    dw_t["is_weekend"] = (dw_t["tanggal"].dt.dayofweek >= 5).astype(int)

    df_tx = fs.merge(dw_t[["waktu_key", "bulan", "nama_bulan", "minggu_ke", "nama_hari", "is_weekend", "bulan_key"]], on="waktu_key", how="left")
    daily_raw = df_tx.groupby("waktu_key", as_index=False).agg(
        total_resi=("jumlah_resi", "sum"),
        total_omzet_rp=("omzet_bersih_rp", "sum"),
        total_berat_kg=("berat_kg", "sum"),
        big_cargo_cnt=("is_big_cargo", "sum"),
    )
    df_daily = dw_t.merge(daily_raw, on="waktu_key", how="left").fillna(0).sort_values("tanggal").reset_index(drop=True)
    df_daily["omzet_juta"] = df_daily["total_omzet_rp"] / 1e6
    df_daily["is_holiday"] = df_daily["tanggal"].dt.strftime("%Y-%m-%d").isin(HARI_LIBUR_Q3).astype(int)
    df_daily["has_big_cargo"] = (df_daily["big_cargo_cnt"] > 0).astype(int)

    # Menyusun data jam sibuk dari kolom jam hasil batch ETL Apps Script
    df_peak = pd.DataFrame(columns=["tanggal", "jam", "jumlah_booking", "ekspedisi"])
    if "jam" in fs.columns:
        fs_jam = fs.copy()
        fs_jam["jam_num"] = pd.to_numeric(fs_jam["jam"], errors="coerce")
        fs_jam = fs_jam.dropna(subset=["jam_num"])
        if not fs_jam.empty:
            fs_jam["jam"] = fs_jam["jam_num"].astype(int)
            df_peak = fs_jam.groupby(["tanggal", "jam", "nama_kurir"], as_index=False).size().rename(columns={"nama_kurir": "ekspedisi", "size": "jumlah_booking"})

    quar_rows = api_data.get("quarantine") or []
    quar = pd.DataFrame(quar_rows)
    if not quar.empty:
        if "status" in quar.columns and "status_kiriman" not in quar.columns:
            quar["status_kiriman"] = quar["status"]
        if "ongkir_rp" in quar.columns:
            quar["ongkir_rp"] = pd.to_numeric(quar["ongkir_rp"], errors="coerce").fillna(0)
        if "tanggal" in quar.columns:
            quar["tanggal_dt"] = konversi_tanggal_wib(quar["tanggal"])

    dk = pd.DataFrame([{"kurir_key": i + 1, "nama_kurir": k, "kategori_segmen": k} for i, k in enumerate(URUTAN_KURIR)])
    ds = pd.DataFrame([{"shipper_key": peta_sk[n], "nama_pengirim_clean": n, "segmen_pengirim": peta_segmen[n]} for n in daftar_shipper])
    dl = df_tx[["nama_layanan", "kategori_layanan"]].drop_duplicates().reset_index(drop=True)
    dl["layanan_key"] = dl.index + 1

    rt_api_rows = api_data.get("ref_target") or []
    rt_use = rt_fallback
    if rt_api_rows:
        df_rt_api = pd.DataFrame(rt_api_rows)
        if "bulan_key" in df_rt_api.columns and "target_omzet_rp" in df_rt_api.columns:
            df_rt_api["target_omzet_rp"] = pd.to_numeric(df_rt_api["target_omzet_rp"], errors="coerce").fillna(0)
            df_rt_api["target_resi"] = pd.to_numeric(df_rt_api.get("target_resi", 0), errors="coerce").fillna(0)
            rt_use = df_rt_api

    meta_raw = api_data.get("meta") or {}
    raw_iso = str(meta_raw.get("last_sync_iso", ""))
    try:
        last_sync_wib = pd.to_datetime(raw_iso, utc=True).tz_convert("Asia/Jakarta").strftime("%Y-%m-%d %H:%M WIB")
    except Exception:
        last_sync_wib = raw_iso[:16].replace("T", " ") if raw_iso else "-"
    return {
        "meta": {
            "source": "Google Sheets (3-Tier Batch)",
            "last_sync": last_sync_wib,
            "api_connected": True,
        },
        "tx": df_tx,
        "daily": df_daily,
        "dim_waktu": dw_t,
        "dim_kurir": dk,
        "dim_shipper": ds,
        "dim_layanan": dl,
        "ref_target": rt_use,
        "quarantine": quar,
        "peak_hours": df_peak,
        "rekon": pd.DataFrame([{"Pemeriksaan": "FACT_SHIPMENT (Batch API)", "Sumber A": len(df_tx), "Sumber B": int(meta_raw.get("valid_count", len(df_tx))), "Selisih": len(df_tx) - int(meta_raw.get("valid_count", len(df_tx)))}]),
    }


# Memuat seluruh tabel Kimball Data Warehouse dari API Batch Google Sheets atau cadangan Excel lokal
@st.cache_data(ttl=300)
def muat_sumber_data() -> dict:
    rt = baca_sheet_df(DW_PATH, "REF_TARGET_BULANAN") if DW_PATH.exists() else pd.DataFrame([
        {"bulan_key": "2026-07", "nama_bulan": "Juli", "target_omzet_rp": 85000000, "target_resi": 1700},
        {"bulan_key": "2026-08", "nama_bulan": "Agustus", "target_omzet_rp": 85000000, "target_resi": 1700},
        {"bulan_key": "2026-09", "nama_bulan": "September", "target_omzet_rp": 85000000, "target_resi": 1700},
    ])
    rt["target_omzet_rp"] = pd.to_numeric(rt["target_omzet_rp"], errors="coerce").fillna(0)
    rt["target_resi"] = pd.to_numeric(rt["target_resi"], errors="coerce").fillna(0)

    api_data = tarik_api_apps_script()
    if api_data and api_data.get("ok") and api_data.get("fact_shipment"):
        hasil_api = bangun_data_dari_api(api_data, rt)
        if hasil_api is not None:
            return hasil_api

    if api_data is None:
        src_lbl = "Data Warehouse lokal"
    elif api_data.get("ok"):
        src_lbl = "DW lokal (API belum ETL)"
    else:
        src_lbl = f"DW lokal (API: {api_data.get('error', 'gagal')})"
    meta_sync = {
        "source": src_lbl,
        "last_sync": dt.datetime.fromtimestamp(DW_PATH.stat().st_mtime).strftime("%Y-%m-%d %H:%M") if DW_PATH.exists() else "-",
        "api_connected": False,
    }

    fs = baca_sheet_df(DW_PATH, "FACT_SHIPMENT")
    fd = baca_sheet_df(DW_PATH, "FACT_DAILY")
    dw_t = baca_sheet_df(DW_PATH, "DIM_WAKTU")
    dk = baca_sheet_df(DW_PATH, "DIM_KURIR")
    ds = baca_sheet_df(DW_PATH, "DIM_SHIPPER")
    dl = baca_sheet_df(DW_PATH, "DIM_LAYANAN")
    rt = baca_sheet_df(DW_PATH, "REF_TARGET_BULANAN")
    quar = baca_sheet_df(STAGING_PATH, "QUARANTINE") if STAGING_PATH.exists() else pd.DataFrame()
    load_s = baca_sheet_df(DW_PATH, "LOAD_SHIPMENT")

    # Menormalisasi tipe numerik dan menggabungkan foreign key ke fakta transaksi
    fs["waktu_key"] = fs["waktu_key"].astype(int)
    fs["kurir_key"] = fs["kurir_key"].astype(int)
    fs["shipper_key"] = fs["shipper_key"].astype(int)
    fs["layanan_key"] = fs["layanan_key"].astype(int)
    fs["jumlah_resi"] = pd.to_numeric(fs["jumlah_resi"], errors="coerce").fillna(0).astype(int)
    fs["berat_kg"] = pd.to_numeric(fs["berat_kg"], errors="coerce").fillna(0.0)
    fs["omzet_bersih_rp"] = pd.to_numeric(fs["omzet_bersih_rp"], errors="coerce").fillna(0).astype(int)
    fs["is_big_cargo"] = pd.to_numeric(fs["is_big_cargo"], errors="coerce").fillna(0).astype(int)

    dw_t["waktu_key"] = dw_t["waktu_key"].astype(int)
    dw_t["tanggal"] = pd.to_datetime(dw_t["tanggal"])
    dk["kurir_key"] = dk["kurir_key"].astype(int)
    ds["shipper_key"] = ds["shipper_key"].astype(int)
    dl["layanan_key"] = dl["layanan_key"].astype(int)
    rt["target_omzet_rp"] = pd.to_numeric(rt["target_omzet_rp"], errors="coerce").fillna(0)
    rt["target_resi"] = pd.to_numeric(rt["target_resi"], errors="coerce").fillna(0)

    df_tx = (
        fs.merge(dw_t[["waktu_key", "tanggal", "bulan", "nama_bulan", "minggu_ke", "nama_hari", "is_weekend", "bulan_key"]], on="waktu_key", how="left")
        .merge(dk[["kurir_key", "nama_kurir", "kategori_segmen"]], on="kurir_key", how="left")
        .merge(ds[["shipper_key", "nama_pengirim_clean", "segmen_pengirim"]], on="shipper_key", how="left")
        .merge(dl[["layanan_key", "nama_layanan", "kategori_layanan"]], on="layanan_key", how="left")
    )

    # Menyusun tabel agregat harian 92 hari lengkap termasuk penanda libur nasional
    daily_raw = df_tx.groupby("waktu_key", as_index=False).agg(
        total_resi=("jumlah_resi", "sum"),
        total_omzet_rp=("omzet_bersih_rp", "sum"),
        total_berat_kg=("berat_kg", "sum"),
        big_cargo_cnt=("is_big_cargo", "sum"),
    )
    df_daily = dw_t[["waktu_key", "tanggal", "bulan_key", "nama_bulan", "minggu_ke", "nama_hari", "is_weekend"]].merge(
        daily_raw, on="waktu_key", how="left"
    ).fillna(0).sort_values("tanggal").reset_index(drop=True)
    df_daily["omzet_juta"] = df_daily["total_omzet_rp"] / 1e6
    df_daily["is_holiday"] = df_daily["tanggal"].dt.strftime("%Y-%m-%d").isin(HARI_LIBUR_Q3).astype(int)
    df_daily["has_big_cargo"] = (df_daily["big_cargo_cnt"] > 0).astype(int)

    # Memuat data jam sibuk per tanggal dari CSV ringkas deploy atau berkas Excel mentah lokal
    if PEAK_CSV_PATH.exists():
        df_peak = pd.read_csv(PEAK_CSV_PATH)
    else:
        peak_rows = []
        if RAW_XLSX_PATH.exists():
            for sh, col, skip in [("Lion", "Tanggal Booking", 0), ("WAHANA", "TANGGAL", 1), ("TIKI", "Trx Date", 0)]:
                try:
                    raw = pd.read_excel(RAW_XLSX_PATH, sheet_name=sh, skiprows=skip, usecols=[col])
                    dts = pd.to_datetime(raw[col], errors="coerce", utc=False).dropna()
                    if getattr(dts.dt, "tz", None) is not None:
                        dts = dts.dt.tz_localize(None)
                    grp = pd.DataFrame({"tanggal": dts.dt.normalize(), "jam": dts.dt.hour}).value_counts().reset_index(name="jumlah_booking")
                    grp["ekspedisi"] = sh
                    peak_rows.append(grp)
                except Exception:
                    pass
        df_peak = pd.concat(peak_rows, ignore_index=True) if peak_rows else pd.DataFrame(columns=["tanggal", "jam", "jumlah_booking", "ekspedisi"])
    if not df_peak.empty:
        df_peak["tanggal"] = pd.to_datetime(df_peak["tanggal"], errors="coerce")

    # Menyusun pemeriksaan rekonsiliasi nol selisih lintas tabel Data Warehouse
    load_resi = len(load_s)
    load_omzet = int(pd.to_numeric(load_s["ongkir_rp"], errors="coerce").fillna(0).sum()) if "ongkir_rp" in load_s.columns else int(fs["omzet_bersih_rp"].sum())
    fact_resi = int(fs["jumlah_resi"].sum())
    fact_omzet = int(fs["omzet_bersih_rp"].sum())
    fd_resi = int(pd.to_numeric(fd["total_resi"], errors="coerce").fillna(0).sum())
    fd_omzet = int(pd.to_numeric(fd["total_omzet_rp"], errors="coerce").fillna(0).sum())
    rekon_rows = [
        {"Pemeriksaan": "Jumlah resi: LOAD_SHIPMENT vs FACT_SHIPMENT", "Sumber A": load_resi, "Sumber B": fact_resi, "Selisih": load_resi - fact_resi},
        {"Pemeriksaan": "Total omzet (Rp): LOAD_SHIPMENT vs FACT_SHIPMENT", "Sumber A": load_omzet, "Sumber B": fact_omzet, "Selisih": load_omzet - fact_omzet},
        {"Pemeriksaan": "Jumlah resi: FACT_SHIPMENT vs FACT_DAILY", "Sumber A": fact_resi, "Sumber B": fd_resi, "Selisih": fact_resi - fd_resi},
        {"Pemeriksaan": "Total omzet (Rp): FACT_SHIPMENT vs FACT_DAILY", "Sumber A": fact_omzet, "Sumber B": fd_omzet, "Selisih": fact_omzet - fd_omzet},
    ]

    if not quar.empty:
        if "ongkir_rp" in quar.columns:
            quar["ongkir_rp"] = pd.to_numeric(quar["ongkir_rp"], errors="coerce").fillna(0)
        if "tanggal" in quar.columns:
            quar["tanggal_dt"] = pd.to_datetime(quar["tanggal"], errors="coerce")

    return {
        "meta": meta_sync,
        "tx": df_tx,
        "daily": df_daily,
        "dim_waktu": dw_t,
        "dim_kurir": dk,
        "dim_shipper": ds,
        "dim_layanan": dl,
        "ref_target": rt,
        "quarantine": quar,
        "peak_hours": df_peak,
        "rekon": pd.DataFrame(rekon_rows),
    }


# Mengevaluasi aturan DSS mingguan dinamis sesuai filter mitra, segmen, dan periode tanggal
def evaluasi_dss_mingguan(df_tx_in: pd.DataFrame, dim_waktu_in: pd.DataFrame, kurir_list: list[str] | None = None) -> tuple[pd.DataFrame, str]:
    hari_per_minggu = dim_waktu_in.groupby("minggu_ke")["tanggal"].count()
    minggu_penuh = sorted(hari_per_minggu[hari_per_minggu == 7].index.tolist())
    if len(minggu_penuh) < 5:
        return pd.DataFrame(), ""
    wk_eval = minggu_penuh[-1]
    wk_base = minggu_penuh[-5:-1]
    daftar_k = kurir_list if kurir_list else URUTAN_KURIR

    hasil = []
    for k in daftar_k:
        sub = df_tx_in[df_tx_in["nama_kurir"] == k]
        vol_cur = int(sub[sub["minggu_ke"] == wk_eval]["jumlah_resi"].sum())
        vol_base = float(np.mean([sub[sub["minggu_ke"] == w]["jumlah_resi"].sum() for w in wk_base]))
        rasio = (100.0 * vol_cur / vol_base) if vol_base > 0 else 0.0
        if vol_base == 0 and vol_cur == 0:
            status, aksi = "Tidak ada data", "Periksa kombinasi filter segmen atau tanggal"
        elif rasio < 70.0:
            status, aksi = "Waspada (<70%)", "Evaluasi promosi, tarif, dan retensi pelanggan VIP"
        elif rasio < 90.0:
            status, aksi = "Perlu pemantauan (70-89%)", "Pantau tren mingguan dan ketepatan jadwal pick-up"
        else:
            status, aksi = "Optimal (>=90%)", "Pertahankan standar layanan saat ini"
        hasil.append({
            "Ekspedisi": k,
            f"Resi W{wk_eval}": vol_cur,
            f"Rata-rata W{wk_base[0]}-W{wk_base[-1]}": round(vol_base, 1),
            "Capaian (%)": round(rasio, 1),
            "Status": status,
            "Rekomendasi tindakan": aksi,
        })
    return pd.DataFrame(hasil), f"W{wk_eval} dibanding rata-rata W{wk_base[0]}-W{wk_base[-1]}"


# Menjalankan seleksi enam kandidat SARIMA secara dinamis sesuai seri aktif dan periode terfilter
@st.cache_data(ttl=300)
def jalankan_seleksi_sarima(values_tuple: tuple, order_manual: tuple | None = None, sorder_manual: tuple | None = None) -> dict | None:
    y = np.array(values_tuple, dtype=float)
    if len(y) < 21 or float(np.std(y)) < 1e-9:
        return None
    n_train = max(16, int(np.floor(0.8 * len(y))))
    if n_train >= len(y):
        n_train = len(y) - 1
    y_tr, y_te = y[:n_train], y[n_train:]
    kandidat = [
        ("SARIMA(0,0,0)(0,1,1,7)", (0, 0, 0), (0, 1, 1, 7)),
        ("SARIMA(0,0,0)(1,1,0,7)", (0, 0, 0), (1, 1, 0, 7)),
        ("SARIMA(0,0,0)(1,1,1,7)", (0, 0, 0), (1, 1, 1, 7)),
        ("SARIMA(1,0,0)(0,1,1,7)", (1, 0, 0), (0, 1, 1, 7)),
        ("SARIMA(0,0,1)(0,1,1,7)", (0, 0, 1), (0, 1, 1, 7)),
        ("SARIMA(0,1,1)(0,1,1,7)", (0, 1, 1), (0, 1, 1, 7)),
    ]
    rows = []
    for nm, o, so in kandidat:
        try:
            # Melatih kandidat pada data latih untuk AIC/BIC dan uji holdout 20%
            m_tr = SARIMAX(y_tr, order=o, seasonal_order=so, enforce_stationarity=True, enforce_invertibility=True).fit(disp=False, maxiter=150)
            fc = np.maximum(0.0, m_tr.forecast(steps=len(y_te)))
            wape = float(100.0 * np.sum(np.abs(y_te - fc)) / max(np.sum(y_te), 1e-9))
            # Mengevaluasi signifikansi parameter pada seri penuh untuk mencegah artefak batas pada sampel kecil
            m_all = SARIMAX(y, order=o, seasonal_order=so, enforce_stationarity=True, enforce_invertibility=True).fit(disp=False, maxiter=150)
            all_sig = bool(np.all(m_all.pvalues[:-1] < 0.05))
            res_all = m_all.resid[max(7, so[1] * 7 + o[1]):]
            lag_lb = min(7, max(1, len(res_all) - 2))
            lb7 = float(acorr_ljungbox(res_all, lags=[lag_lb], return_df=True)["lb_pvalue"].iloc[0])
            rows.append({
                "Model": nm,
                "AIC Latih": round(m_tr.aic, 2),
                "BIC Latih": round(m_tr.bic, 2),
                "AIC Periode": round(m_all.aic, 2),
                "Sig.": "Ya" if all_sig else "Tidak",
                "LB p": round(lb7, 4),
                "WAPE (%)": round(wape, 2),
                "order": o,
                "sorder": so,
            })
        except Exception:
            continue

    if order_manual is not None and sorder_manual is not None:
        o_sel, so_sel = order_manual, sorder_manual
    elif rows:
        df_tmp = pd.DataFrame(rows).sort_values("AIC Latih").reset_index(drop=True)
        lolos = df_tmp[(df_tmp["Sig."] == "Ya") & (df_tmp["LB p"] > 0.05)]
        pick = lolos.iloc[0] if not lolos.empty else df_tmp.iloc[0]
        o_sel, so_sel = tuple(pick["order"]), tuple(pick["sorder"])
    else:
        o_sel, so_sel = (0, 0, 0), (0, 1, 1, 7)

    df_k = pd.DataFrame(rows).sort_values("AIC Latih").reset_index(drop=True) if rows else pd.DataFrame()
    fit_full = SARIMAX(y, order=o_sel, seasonal_order=so_sel, enforce_stationarity=True, enforce_invertibility=True).fit(disp=False, maxiter=150)
    fit_ho = SARIMAX(y_tr, order=o_sel, seasonal_order=so_sel, enforce_stationarity=True, enforce_invertibility=True).fit(disp=False, maxiter=150)
    fc_ho = np.maximum(0.0, fit_ho.forecast(steps=len(y_te)))
    res_f = fit_full.resid[max(7, so_sel[1] * 7 + o_sel[1]):]
    lag_lb1 = min(7, max(1, len(res_f) - 2))
    lag_lb2 = min(14, max(lag_lb1, len(res_f) - 2))
    lb = acorr_ljungbox(res_f, lags=[lag_lb1, lag_lb2], return_df=True)
    arch1_p = float(het_arch(res_f, nlags=1)[1]) if len(res_f) > 8 else 1.0
    arch_l7 = min(7, max(1, len(res_f) // 6))
    arch7_p = float(het_arch(res_f, nlags=arch_l7)[1]) if len(res_f) > 12 else arch1_p

    return {
        "df_kandidat": df_k.drop(columns=["order", "sorder"]) if not df_k.empty else pd.DataFrame(),
        "order": o_sel,
        "sorder": so_sel,
        "fit_full": fit_full,
        "res_full": res_f,
        "n_train": n_train,
        "n_test": len(y_te),
        "n_total": len(y),
        "wape_ho": float(100.0 * np.sum(np.abs(y_te - fc_ho)) / max(np.sum(y_te), 1e-9)),
        "mae_ho": float(np.mean(np.abs(y_te - fc_ho))),
        "rmse_ho": float(np.sqrt(np.mean((y_te - fc_ho) ** 2))),
        "lb7_p": float(lb["lb_pvalue"].iloc[0]),
        "lb14_p": float(lb["lb_pvalue"].iloc[1]),
        "arch1_p": arch1_p,
        "arch7_p": arch7_p,
    }


# Menggambar grafik korelogram ACF (mulai lag 0) atau PACF (mulai lag 1) selaras keluaran R
def buat_grafik_korelogram(arr: np.ndarray, jenis: str, judul: str, max_lag: int = 21) -> go.Figure:
    n_lag = min(max_lag, max(7, len(arr) // 2 - 1))
    if jenis == "PACF":
        vals = pacf(arr, nlags=n_lag, method="ywm")[1:]
        lags = list(range(1, len(vals) + 1))
    else:
        vals = acf(arr, nlags=n_lag, fft=False)
        lags = list(range(0, len(vals)))
    batas = 1.96 / np.sqrt(len(arr))
    warna = []
    for l in lags:
        if l == 0:
            warna.append("#64748B")
        elif l in (7, 14, 21):
            warna.append(ACCENT)
        else:
            warna.append(BAR_MUTED)
    fig = go.Figure()
    fig.add_trace(go.Bar(x=lags, y=vals, marker_color=warna, width=0.52, showlegend=False, hovertemplate="Lag %{x}: %{y:.3f}<extra></extra>"))
    fig.add_hrect(y0=-batas, y1=batas, fillcolor="#EEF2F7", opacity=0.75, line_width=0, layer="below")
    fig.add_hline(y=batas, line_dash="dash", line_color="#94A3B8", line_width=1)
    fig.add_hline(y=-batas, line_dash="dash", line_color="#94A3B8", line_width=1)
    fig.add_hline(y=0, line_color=INK_SECONDARY, line_width=0.9)
    tata_plotly(fig, judul, tinggi=260, y_judul=jenis, t_margin=46, b_margin=38)
    fig.update_layout(margin=dict(l=46, r=24, t=46, b=38))
    ticks_x = [7, 14, 21] if jenis == "PACF" else [0, 7, 14, 21]
    ticks_x = [t for t in ticks_x if t <= n_lag]
    fig.update_xaxes(title_text="Lag (hari)", tickmode="array", tickvals=ticks_x, range=[-0.8 if jenis != "PACF" else 0.2, n_lag + 1.0])
    fig.update_yaxes(range=[-0.75, 1.08] if jenis != "PACF" else [-0.75, 0.75])
    return fig


# Memeriksa akses keamanan sebelum memuat seluruh data bisnis
if not cek_password_gate():
    st.stop()

# Memuat dataset utama dari Data Warehouse Kelompok H atau API Apps Script
data_pack = muat_sumber_data()
target_cfg = muat_target_realistis()
df_tx = data_pack["tx"]
df_daily = data_pack["daily"]
dw_t = data_pack["dim_waktu"]
ref_target = data_pack["ref_target"]
quar = data_pack["quarantine"]
meta = data_pack["meta"]

# Membangun sidebar terang dengan logo Delivo tajam selebar panel
with st.sidebar:
    logo_aktif = LOGO_SHARP_PATH if LOGO_SHARP_PATH.exists() else LOGO_FALLBACK_PATH
    if logo_aktif.exists():
        st.image(str(logo_aktif), width="stretch")
    else:
        st.markdown(f'<div style="font-size:1.4rem;font-weight:600;color:{ACCENT};">Delivo</div>', unsafe_allow_html=True)

    dot_clr = "#16A34A" if meta["api_connected"] else ACCENT_MID
    st.markdown(
        f'<div class="sync-box">'
        f'<span class="status-dot" style="background:{dot_clr};"></span>'
        f'<span style="font-weight:500;color:{INK_PRIMARY};">{meta["source"]}</span><br>'
        f'Terakhir diperbarui<br><code>{meta["last_sync"]}</code>'
        f'</div>',
        unsafe_allow_html=True,
    )
    if st.button("Perbarui data", width="stretch"):
        st.cache_data.clear()
        st.rerun()

    st.markdown('<div class="sidebar-section-label">Filter data</div>', unsafe_allow_html=True)
    tgl_min, tgl_max = df_daily["tanggal"].min().date(), df_daily["tanggal"].max().date()
    rentang_tgl = st.date_input("Rentang tanggal", value=(tgl_min, tgl_max), min_value=tgl_min, max_value=tgl_max)
    if isinstance(rentang_tgl, tuple) and len(rentang_tgl) == 2:
        d_awal, d_akhir = rentang_tgl
    else:
        d_awal, d_akhir = tgl_min, tgl_max

    kurir_pilih = st.multiselect("Mitra ekspedisi", URUTAN_KURIR, default=URUTAN_KURIR)
    segmen_pilih = st.multiselect("Segmen pengirim", ["VIP", "Aktif", "Reguler"], default=["VIP", "Aktif", "Reguler"])
    if not kurir_pilih:
        kurir_pilih = URUTAN_KURIR
    if not segmen_pilih:
        segmen_pilih = ["VIP", "Aktif", "Reguler"]

    st.markdown('<div class="sidebar-section-label">Parameter peramalan</div>', unsafe_allow_html=True)
    horizon_fc = st.slider("Horizon proyeksi (hari)", 7, 30, 14, step=1)
    mode_sarima = st.radio("Metode seleksi SARIMA", ["Otomatis", "Manual"], horizontal=True)
    if mode_sarima == "Manual":
        c_p, c_d, c_q = st.columns(3)
        m_p = c_p.number_input("p", 0, 2, 0)
        m_d = c_d.number_input("d", 0, 1, 0)
        m_q = c_q.number_input("q", 0, 2, 0)
        c_P, c_D, c_Q = st.columns(3)
        m_P = c_P.number_input("P", 0, 1, 0)
        m_D = c_D.number_input("D", 0, 1, 1)
        m_Q = c_Q.number_input("Q", 0, 1, 1)
        order_man, sorder_man = (int(m_p), int(m_d), int(m_q)), (int(m_P), int(m_D), int(m_Q), 7)
    else:
        order_man, sorder_man = None, None

    st.markdown(
        f'<div style="margin-top:24px;padding-top:12px;border-top:1px solid {BORDER};font-size:0.75rem;color:{INK_MUTED};line-height:1.5;">'
        f'Delivo Solo · Jl. K.H. Ahmad Dahlan No. 22<br>Kelompok H · Sains Data UIN RMS 2026'
        f'</div>',
        unsafe_allow_html=True,
    )
    if st.session_state.get("auth_ok"):
        if st.button("Keluar (Kunci dashboard)", width="stretch"):
            st.session_state["auth_ok"] = False
            st.rerun()

# Menerapkan filter tanggal untuk target total usaha yang terkunci serta filter penuh untuk analitik dinamis
mask_tgl_tx = (df_tx["tanggal"].dt.date >= d_awal) & (df_tx["tanggal"].dt.date <= d_akhir)
df_tx_periode = df_tx[mask_tgl_tx].copy()
df_tx_flt = df_tx_periode[df_tx_periode["nama_kurir"].isin(kurir_pilih) & df_tx_periode["segmen_pengirim"].isin(segmen_pilih)].copy()

mask_tgl_dw = (dw_t["tanggal"].dt.date >= d_awal) & (dw_t["tanggal"].dt.date <= d_akhir)
dw_t_periode = dw_t[mask_tgl_dw].sort_values("tanggal").reset_index(drop=True)

# Menyusun agregat harian dinamis yang selalu mencakup seluruh tanggal pada rentang filter
daily_flt_raw = df_tx_flt.groupby("waktu_key", as_index=False).agg(
    total_resi=("jumlah_resi", "sum"),
    total_omzet_rp=("omzet_bersih_rp", "sum"),
    total_berat_kg=("berat_kg", "sum"),
    big_cargo_cnt=("is_big_cargo", "sum"),
)
df_daily_flt = (
    dw_t_periode[["waktu_key", "tanggal", "bulan_key", "nama_bulan", "minggu_ke", "nama_hari", "is_weekend"]]
    .merge(daily_flt_raw, on="waktu_key", how="left")
    .fillna(0)
    .sort_values("tanggal")
    .reset_index(drop=True)
)
df_daily_flt["omzet_juta"] = df_daily_flt["total_omzet_rp"] / 1e6

# Memfilter data karantina dan jam sibuk agar bergerak selaras rentang tanggal dan mitra terpilih
quar_flt = quar.copy()
if not quar_flt.empty:
    if "kurir" in quar_flt.columns:
        quar_flt = quar_flt[quar_flt["kurir"].isin(kurir_pilih)]
    if "tanggal_dt" in quar_flt.columns:
        quar_flt = quar_flt[(quar_flt["tanggal_dt"].dt.date >= d_awal) & (quar_flt["tanggal_dt"].dt.date <= d_akhir)]

df_peak_all = data_pack["peak_hours"]
df_peak_flt = df_peak_all.copy()
if not df_peak_flt.empty and "tanggal" in df_peak_flt.columns:
    df_peak_flt["tanggal"] = pd.to_datetime(df_peak_flt["tanggal"], errors="coerce")
    df_peak_flt = df_peak_flt[
        df_peak_flt["ekspedisi"].isin(kurir_pilih)
        & (df_peak_flt["tanggal"].dt.date >= d_awal)
        & (df_peak_flt["tanggal"].dt.date <= d_akhir)
    ]
    df_peak_flt = df_peak_flt.groupby(["jam", "ekspedisi"], as_index=False)["jumlah_booking"].sum()

# Menghitung nilai KPI utama terfilter dan nilai target total usaha
omzet_flt = float(df_tx_flt["omzet_bersih_rp"].sum())
resi_flt = int(df_tx_flt["jumlah_resi"].sum())
ticket_flt = omzet_flt / resi_flt if resi_flt > 0 else 0.0

omzet_total_usaha = float(df_tx_periode["omzet_bersih_rp"].sum())
bulan_aktif = sorted(df_tx_periode["bulan_key"].dropna().unique().tolist())
target_total_periode = float(ref_target[ref_target["bulan_key"].isin(bulan_aktif)]["target_omzet_rp"].sum()) if bulan_aktif else 255000000.0
capaian_total_pct = (100.0 * omzet_total_usaha / target_total_periode) if target_total_periode > 0 else 0.0

tot_quar_flt = len(quar_flt)
tot_nonempty_flt = resi_flt + tot_quar_flt
rasio_quar_pct = (100.0 * tot_quar_flt / tot_nonempty_flt) if tot_nonempty_flt > 0 else 0.0
label_filter_ringkas = f"{len(kurir_pilih)}/5 mitra · {len(segmen_pilih)}/3 segmen · {len(df_daily_flt)} hari"

# Menampilkan header halaman utama dengan konteks periode dan filter aktif
st.markdown('<div class="page-title">Business Intelligence & Decision Support System Delivo Solo (Multi-Ekspedisi)</div>', unsafe_allow_html=True)
st.markdown(
    f'<div class="page-sub">Periode {d_awal} s.d. {d_akhir} · {label_filter_ringkas}</div>',
    unsafe_allow_html=True,
)

# Membagi navigasi menjadi empat tab utama
tab1, tab2, tab3, tab4 = st.tabs([
    "Ringkasan & Target Q4",
    "Evaluasi & Simulasi H-1",
    "Peramalan SARIMA",
    "Rekomendasi",
])

# Merender Tab 1: Ringkasan KPI, tabel pertumbuhan bulanan, grafik target Q4, polarisasi, jam sibuk, dan tren harian
with tab1:
    bln_sg_flt = df_tx_flt.groupby("bulan_key")["omzet_bersih_rp"].sum().sort_index()
    if len(bln_sg_flt) >= 2 and float(bln_sg_flt.iloc[-2]) > 0:
        sg_pct = 100.0 * (float(bln_sg_flt.iloc[-1]) - float(bln_sg_flt.iloc[-2])) / float(bln_sg_flt.iloc[-2])
        sg_lbl = f"{sg_pct:+.2f}%".replace(".", ",")
        sg_badge = "Melampaui target" if sg_pct >= 5.0 else ("Stabil" if sg_pct >= 0 else "Perlu evaluasi")
        sg_bg, sg_txt = (GREEN_BG, GREEN_TXT) if sg_pct >= 5.0 else ((AMBER_BG, AMBER_TXT) if sg_pct >= 0 else (RED_BG, RED_TXT))
        sg_sub = f"{bln_sg_flt.index[-2]} ke {bln_sg_flt.index[-1]}"
    else:
        sg_lbl, sg_badge, sg_bg, sg_txt, sg_sub = "-", "Periode awal", NEUTRAL_BG, NEUTRAL_TXT, "Pilih minimal 2 bulan"

    html_kpi_tab1 = (
        '<div class="kpi-grid-5">'
        + kartu_kpi("Omzet bersih (filter)", fmt_rp(omzet_flt), f"{len(kurir_pilih)} mitra · {len(segmen_pilih)} segmen", NEUTRAL_BG, NEUTRAL_TXT, f"Rata-rata {fmt_rp(ticket_flt)}/resi")
        + kartu_kpi("Volume resi valid", f"{resi_flt:,}".replace(",", "."), f"Berat {fmt_id(df_tx_flt['berat_kg'].sum(), 1)} kg", NEUTRAL_BG, NEUTRAL_TXT, f"Kargo besar: {int(df_tx_flt['is_big_cargo'].sum())} resi")
        + kartu_kpi(
            "Target total usaha (tetap)",
            f"{fmt_id(capaian_total_pct, 1)}%",
            "Tercapai" if capaian_total_pct >= 100 else "Mendekati target",
            GREEN_BG if capaian_total_pct >= 100 else AMBER_BG,
            GREEN_TXT if capaian_total_pct >= 100 else AMBER_TXT,
            "Semua mitra & segmen",
            focus=True,
        )
        + kartu_kpi("Pertumbuhan omzet (MoM)", sg_lbl, sg_badge, sg_bg, sg_txt, sg_sub)
        + kartu_kpi(
            "Rasio batal / void",
            f"{fmt_id(rasio_quar_pct, 2)}%",
            f"{tot_quar_flt} resi dikarantina",
            GREEN_BG if rasio_quar_pct <= 2.0 else AMBER_BG,
            GREEN_TXT if rasio_quar_pct <= 2.0 else AMBER_TXT,
            "Batas maksimal 2,0%",
        )
        + '</div>'
    )
    st.markdown(html_kpi_tab1, unsafe_allow_html=True)

    # Menampilkan tabel evaluasi bulanan secara dinamis mengikuti filter aktif
    st.markdown('<div class="section-head">Evaluasi bulanan dan pertumbuhan omzet (MoM)</div>', unsafe_allow_html=True)
    st.markdown('<div class="section-desc">Menyesuaikan filter tanggal, mitra, dan segmen; kolom Target menunjukkan acuan datar total usaha Rp 85 juta/bulan</div>', unsafe_allow_html=True)
    bln_mom = df_tx_flt.groupby("bulan_key", as_index=False).agg(
        omzet=("omzet_bersih_rp", "sum"),
        resi=("jumlah_resi", "sum"),
    ).sort_values("bulan_key").reset_index(drop=True)
    if not bln_mom.empty:
        bln_mom = bln_mom.merge(ref_target[["bulan_key", "target_omzet_rp", "target_resi"]], on="bulan_key", how="left")
        bln_mom["growth_pct"] = bln_mom["omzet"].pct_change() * 100.0
        bln_mom["capaian_pct"] = 100.0 * bln_mom["omzet"] / bln_mom["target_omzet_rp"].replace(0, np.nan)
        bln_mom["avg_ticket"] = bln_mom["omzet"] / bln_mom["resi"].replace(0, np.nan)

        def status_mom(g):
            if pd.isna(g):
                return "Periode awal"
            if g >= 5.0:
                return "Baik (>=5%)"
            if g >= 0.0:
                return "Stabil (0-4,9%)"
            return "Menurun (evaluasi)"

        bln_mom["Status"] = bln_mom["growth_pct"].apply(status_mom)
        df_mom_tampil = pd.DataFrame({
            "Bulan": bln_mom["bulan_key"],
            "Omzet bersih": bln_mom["omzet"].apply(fmt_rp),
            "Target": bln_mom["target_omzet_rp"].fillna(0).apply(fmt_rp),
            "Capaian": bln_mom["capaian_pct"].apply(lambda v: f"{fmt_id(v, 1)}%" if pd.notna(v) else "-"),
            "Resi": bln_mom["resi"],
            "Rata-rata/resi": bln_mom["avg_ticket"].apply(fmt_rp),
            "Pertumbuhan (MoM)": bln_mom["growth_pct"].apply(lambda v: f"{v:+.2f}%".replace(".", ",") if pd.notna(v) else "-"),
            "Status": bln_mom["Status"],
        })
        st.dataframe(df_mom_tampil, width="stretch", hide_index=True)

    c_l, c_r = st.columns([1.3, 1.0])
    with c_l:
        # Menggambar grafik realisasi terfilter vs target bertahap Q4 secara dinamis
        bln_q3 = df_tx_flt.groupby("bulan_key", as_index=False).agg(omzet=("omzet_bersih_rp", "sum")).sort_values("bulan_key")
        label_x_bul = {"2026-07": "Jul", "2026-08": "Agt", "2026-09": "Sep", "2026-10": "Okt", "2026-11": "Nov", "2026-12": "Des"}
        q3_keys = sorted(bln_q3["bulan_key"].tolist()) if not bln_q3.empty else ["2026-07", "2026-08", "2026-09"]
        q4_m = target_cfg.get("q4_2026_realistic_targets", {}).get("months", [])
        q4_unik = [m for m in q4_m if f"2026-{ {'Oktober':'10','November':'11','Desember':'12'}.get(m['bulan'].split()[0],'') }" not in q3_keys]
        labels_x = [label_x_bul.get(k, k) for k in q3_keys] + [m["bulan"][:3] + "*" for m in q4_unik]
        vals_akt = list(bln_q3["omzet"] / 1e6) + [None] * len(q4_unik) if not bln_q3.empty else [0.0] * len(q3_keys) + [None] * len(q4_unik)
        vals_tgt_q4 = [None] * len(q3_keys) + [m["target_omzet_rp"] / 1e6 for m in q4_unik]
        y_max_t = max(118.0, max([v for v in vals_akt if v is not None] + [102.0]) * 1.15)
        peta_bln_lbl = label_x_bul

        fig_t = go.Figure()
        fig_t.add_trace(go.Bar(
            x=labels_x, y=vals_akt, name="Realisasi (filter)", marker_color=ACCENT,
            text=[f"{fmt_id(v, 1)}" if v is not None else "" for v in vals_akt],
            textposition="inside", insidetextanchor="middle",
            textfont=dict(color="#FFFFFF", size=12),
            hovertemplate="%{x}: Rp %{y:.2f} jt<extra></extra>",
        ))
        fig_t.add_trace(go.Bar(
            x=labels_x, y=vals_tgt_q4, name="Target Q4 usaha (*)", marker_color=HIGHLIGHT,
            text=[f"{int(round(v))}" if v is not None else "" for v in vals_tgt_q4],
            textposition="inside", insidetextanchor="middle",
            textfont=dict(color="#FFFFFF", size=12),
            hovertemplate="%{x}: Rp %{y:.0f} jt<extra></extra>",
        ))
        fig_t.add_trace(go.Scatter(
            x=labels_x, y=[85] * len(labels_x), mode="lines", name="Target Q3 usaha (85 jt)",
            line=dict(color="#64748B", width=1.6, dash="dash"),
            opacity=0.75,
            hoverinfo="skip",
        ))
        tata_plotly(fig_t, "Realisasi omzet (filter) vs target Q4 usaha (Rp juta)", tinggi=360, y_judul="Rp juta", t_margin=48, b_margin=76, leg_y=-0.22)
        fig_t.update_layout(
            yaxis=dict(range=[0, y_max_t]),
            barmode="overlay",
            legend=dict(orientation="h", yanchor="top", y=-0.20, xanchor="center", x=0.5),
        )
        fig_t.update_xaxes(type="category", categoryorder="array", categoryarray=labels_x, tickangle=0)
        st.plotly_chart(fig_t, width="stretch", config=PLOTLY_CFG)
        if not bln_q3.empty and len(bln_q3) >= 2:
            v_awal = float(bln_q3["omzet"].iloc[0]) / 1e6
            v_akhir = float(bln_q3["omzet"].iloc[-1]) / 1e6
            arah = "meningkat" if v_akhir >= v_awal else "menurun"
            st.markdown(f'<div class="insight-line"><strong>Ringkasan:</strong> Pada filter aktif, omzet {arah} dari Rp {fmt_id(v_awal, 1)} juta ({peta_bln_lbl.get(q3_keys[0], q3_keys[0])}) menjadi Rp {fmt_id(v_akhir, 1)} juta ({peta_bln_lbl.get(q3_keys[-1], q3_keys[-1])}). Garis putus-putus dan batang oranye adalah acuan target total usaha.</div>', unsafe_allow_html=True)
        else:
            st.markdown('<div class="insight-line"><strong>Ringkasan:</strong> Pilih minimal dua bulan pada rentang tanggal untuk melihat perbandingan tren bulanan terhadap acuan target Q4 usaha (Rp 287 juta).</div>', unsafe_allow_html=True)

    with c_r:
        # Menggambar perbandingan pangsa omzet vs jumlah resi antar lima mitra ekspedisi
        rk = df_tx_flt.groupby("nama_kurir", as_index=False).agg(resi=("jumlah_resi", "sum"), omzet=("omzet_bersih_rp", "sum"))
        rk["% Omzet"] = 100.0 * rk["omzet"] / max(rk["omzet"].sum(), 1)
        rk["% Resi"] = 100.0 * rk["resi"] / max(rk["resi"].sum(), 1)
        rk = rk.sort_values("% Omzet", ascending=False)
        fig_k = go.Figure()
        fig_k.add_trace(go.Bar(
            x=rk["nama_kurir"], y=rk["% Omzet"], name="Pangsa omzet", marker_color=ACCENT,
            text=[f"{fmt_id(v, 1)}%" for v in rk["% Omzet"]], textposition="outside",
            textfont=dict(size=10.5, color=INK_PRIMARY),
        ))
        fig_k.add_trace(go.Bar(
            x=rk["nama_kurir"], y=rk["% Resi"], name="Pangsa resi", marker_color=BAR_MUTED,
            text=[f"{fmt_id(v, 1)}%" for v in rk["% Resi"]], textposition="outside",
            textfont=dict(size=10.5, color=INK_SECONDARY),
        ))
        y_max_k = max(40.0, float(max(rk["% Omzet"].max() if not rk.empty else 0, rk["% Resi"].max() if not rk.empty else 0)) * 1.18)
        tata_plotly(fig_k, "Pangsa omzet dibanding volume resi per mitra", tinggi=360, y_judul="Persen (%)", t_margin=78, b_margin=46, leg_y=1.06)
        fig_k.update_layout(yaxis=dict(range=[0, min(115.0, y_max_k)]), barmode="group")
        st.plotly_chart(fig_k, width="stretch", config=PLOTLY_CFG)
        if not rk.empty:
            top_o = rk.iloc[0]
            top_r = rk.sort_values("% Resi", ascending=False).iloc[0]
            st.markdown(f'<div class="insight-line"><strong>Ringkasan:</strong> Dalam filter aktif, <strong>{top_o["nama_kurir"]}</strong> mencatat pangsa omzet tertinggi ({fmt_id(top_o["% Omzet"], 1)}%), sementara <strong>{top_r["nama_kurir"]}</strong> memimpin volume ({fmt_id(top_r["% Resi"], 1)}% resi).</div>', unsafe_allow_html=True)

    c_p, c_s = st.columns([1.15, 1.0])
    with c_p:
        # Menampilkan jam paling sibuk pemesanan secara dinamis sesuai rentang tanggal dan mitra terpilih
        if not df_peak_flt.empty:
            mitra_jam = [m for m in ["Lion", "WAHANA", "TIKI"] if m in df_peak_flt["ekspedisi"].unique()]
            warna_jam = {"Lion": ACCENT, "WAHANA": ACCENT_MID, "TIKI": HIGHLIGHT}
            fig_p = go.Figure()
            for eks in mitra_jam:
                sp = df_peak_flt[df_peak_flt["ekspedisi"] == eks].sort_values("jam")
                fig_p.add_trace(go.Scatter(x=sp["jam"], y=sp["jumlah_booking"], mode="lines+markers", name=eks, line=dict(color=warna_jam[eks], width=2.2), marker=dict(size=5)))
            y_max_p = max(10.0, float(df_peak_flt["jumlah_booking"].max()) * 1.24)
            fig_p.add_vrect(x0=14, x1=19, fillcolor="rgba(201,106,42,0.10)", line_width=0, layer="below")
            fig_p.add_annotation(x=16.5, y=y_max_p * 0.92, text="Jam sibuk 14-19 WIB", showarrow=False, font=dict(size=10.5, color=HIGHLIGHT))
            tata_plotly(fig_p, f"Distribusi jam sibuk pemesanan ({', '.join(mitra_jam)})", tinggi=330, y_judul="Jumlah resi", t_margin=72, b_margin=44, leg_y=1.07)
            fig_p.update_xaxes(title_text="Jam (WIB)", dtick=2)
            fig_p.update_yaxes(range=[0, y_max_p])
            st.plotly_chart(fig_p, width="stretch", config=PLOTLY_CFG)
            jam_tot = df_peak_flt.groupby("jam")["jumlah_booking"].sum().sort_values(ascending=False)
            jp, jc = int(jam_tot.index[0]), int(jam_tot.iloc[0])
            st.markdown(f'<div class="insight-line"><strong>Ringkasan:</strong> Puncak pemesanan filter aktif terjadi pukul <strong>{jp:02d}.00 WIB</strong> ({jc} resi). Data JNE dan JNT belum memuat atribut waktu transaksi.</div>', unsafe_allow_html=True)
        else:
            st.info("Mitra terpilih (JNE/JNT) belum memiliki atribut jam transaksi pada data sumber.")
    with c_s:
        st.markdown('<div class="section-head" style="margin-top:0;">10 pengirim teratas berdasarkan omzet</div>', unsafe_allow_html=True)
        st.markdown('<div class="section-desc">Segmentasi DIM_SHIPPER: VIP (>=50 resi), Aktif (10-49 resi), Reguler (<10 resi) selama Q3 2026</div>', unsafe_allow_html=True)
        top10 = df_tx_flt.groupby(["nama_pengirim_clean", "segmen_pengirim"], as_index=False).agg(Resi=("jumlah_resi", "sum"), Omzet=("omzet_bersih_rp", "sum")).sort_values("Omzet", ascending=False).head(10)
        top10["Omzet"] = top10["Omzet"].apply(fmt_rp)
        st.dataframe(top10.rename(columns={"nama_pengirim_clean": "Pengirim", "segmen_pengirim": "Segmen"}), width="stretch", hide_index=True, height=286)

    # Menampilkan tren harian volume resi dan omzet secara dinamis mengikuti seluruh filter
    fig_h = make_subplots(specs=[[{"secondary_y": True}]])
    fig_h.add_trace(go.Bar(x=df_daily_flt["tanggal"], y=df_daily_flt["total_resi"], name="Volume resi", marker_color=BAR_MUTED, opacity=0.85), secondary_y=False)
    fig_h.add_trace(go.Scatter(x=df_daily_flt["tanggal"], y=df_daily_flt["omzet_juta"], name="Omzet (Rp juta)", line=dict(color=HIGHLIGHT, width=2.2)), secondary_y=True)
    tata_plotly(fig_h, f"Tren harian volume resi dan omzet bersih ({len(df_daily_flt)} hari)", tinggi=320, t_margin=72, b_margin=40, leg_y=1.08)
    fig_h.update_yaxes(title_text="Resi / hari", secondary_y=False, gridcolor="#ECEFF3")
    fig_h.update_yaxes(title_text="Rp juta", secondary_y=True, showgrid=False, tickfont=dict(color=INK_SECONDARY))
    st.plotly_chart(fig_h, width="stretch", config=PLOTLY_CFG)
    if not df_daily_flt.empty and df_daily_flt["total_resi"].sum() > 0:
        idx_max_r = df_daily_flt["total_resi"].idxmax()
        tgl_puncak = df_daily_flt.loc[idx_max_r, "tanggal"].strftime("%d %b %Y")
        val_puncak = int(df_daily_flt.loc[idx_max_r, "total_resi"])
        avg_r = float(df_daily_flt["total_resi"].mean())
        st.markdown(f'<div class="insight-line"><strong>Ringkasan:</strong> Rata-rata harian filter aktif sebesar <strong>{fmt_id(avg_r, 1)} resi/hari</strong> dengan puncak volume pada <strong>{tgl_puncak}</strong> ({val_puncak} resi). Lonjakan garis oranye menandakan pengiriman bernilai besar.</div>', unsafe_allow_html=True)

# Menghitung tabel evaluasi mingguan dan karantina terfilter sekali untuk dipakai bersama oleh Tab 2 dan Tab 4
df_wk_dss, label_wk_dss = evaluasi_dss_mingguan(df_tx_flt, dw_t_periode, kurir_pilih)
if df_wk_dss.empty:
    df_wk_dss, label_wk_dss = evaluasi_dss_mingguan(df_tx[df_tx["nama_kurir"].isin(kurir_pilih) & df_tx["segmen_pengirim"].isin(segmen_pilih)], dw_t, kurir_pilih)
    catatan_wk_dss = f"Rentang tanggal terpilih < 5 minggu penuh; menampilkan evaluasi acuan penuh ({label_wk_dss})."
else:
    catatan_wk_dss = f"Membandingkan minggu penuh terakhir ({label_wk_dss}). Minggu parsial dikecualikan dari perhitungan."

dq_flt = pd.DataFrame()
q_cnt_f = quar_flt.groupby("kurir").size().rename("Dikarantina") if not quar_flt.empty and "kurir" in quar_flt.columns else pd.Series(dtype=float, name="Dikarantina")
v_cnt_f = df_tx_flt.groupby("nama_kurir")["jumlah_resi"].sum().rename("Valid")
if not v_cnt_f.empty or not q_cnt_f.empty:
    dq_flt = pd.concat([v_cnt_f, q_cnt_f], axis=1).fillna(0).reindex(kurir_pilih, fill_value=0).reset_index().rename(columns={"index": "Ekspedisi"})
    dq_flt["Total"] = dq_flt["Valid"] + dq_flt["Dikarantina"]
    dq_flt["Rasio (%)"] = np.where(dq_flt["Total"] > 0, (100.0 * dq_flt["Dikarantina"] / dq_flt["Total"]).round(2), 0.0)
    dq_flt["Status"] = dq_flt["Rasio (%)"].apply(lambda r: "Waspada (>2%)" if r > 2.0 else "Baik (<=2%)")

# Merender Tab 2: Peringatan dini mingguan, rasio batal, dan simulasi kapasitas H-1 dinamis
with tab2:
    st.markdown(
        '<div class="plain-note"><strong style="color:#111827;">Catatan metodologi simulasi:</strong> '
        'Seluruh tabel evaluasi dan simulasi kapasitas H-1 di tab ini otomatis mengikuti filter tanggal, mitra ekspedisi, dan segmen di sidebar. '
        'Skenario intervensi VIP dipisahkan dari evaluasi akurasi peramalan murni pada tab Peramalan SARIMA.</div>',
        unsafe_allow_html=True,
    )

    c_d1, c_d2 = st.columns([1.25, 1.0])
    with c_d1:
        st.markdown('<div class="section-head">1. Peringatan dini penurunan mingguan (4 minggu penuh)</div>', unsafe_allow_html=True)
        st.markdown(f'<div class="section-desc">{catatan_wk_dss}</div>', unsafe_allow_html=True)
        if not df_wk_dss.empty:
            st.dataframe(df_wk_dss, width="stretch", hide_index=True)
            waspada_list = df_wk_dss[df_wk_dss["Status"].str.startswith("Waspada")]
            if not waspada_list.empty:
                ringkas_w = ", ".join(f"{r['Ekspedisi']} ({fmt_id(r['Capaian (%)'], 1)}%)" for _, r in waspada_list.iterrows())
                st.markdown(f'<div class="insight-line"><strong>Ringkasan:</strong> Mitra di bawah ambang 70%: <strong>{ringkas_w}</strong>. Disarankan evaluasi program promosi, tarif, dan retensi pelanggan.</div>', unsafe_allow_html=True)
            else:
                st.markdown('<div class="insight-line"><strong>Ringkasan:</strong> Seluruh mitra pada filter aktif berada pada capaian >=70% dibanding rata-rata 4 minggu penuh sebelumnya.</div>', unsafe_allow_html=True)

        st.markdown('<div class="section-head">2. Rasio pembatalan dan karantina per ekspedisi</div>', unsafe_allow_html=True)
        st.markdown('<div class="section-desc">Transaksi berstatus batal, void, atau hilang pada rentang tanggal & mitra terpilih dengan ambang batas maksimal 2,0%</div>', unsafe_allow_html=True)
        if not dq_flt.empty:
            dq_show = dq_flt[["Ekspedisi", "Valid", "Dikarantina", "Rasio (%)", "Status"]].sort_values("Rasio (%)", ascending=False)
            st.dataframe(dq_show, width="stretch", hide_index=True)
            lewat_q = dq_show[dq_show["Rasio (%)"] > 2.0]
            if not lewat_q.empty:
                top_q = lewat_q.iloc[0]
                st.markdown(f'<div class="insight-line"><strong>Ringkasan:</strong> <strong>{top_q["Ekspedisi"]}</strong> mencatat rasio batal tertinggi ({fmt_id(top_q["Rasio (%)"], 2)}%, {int(top_q["Dikarantina"])} resi karantina) yang melampaui ambang batas 2,0%.</div>', unsafe_allow_html=True)
            else:
                st.markdown('<div class="insight-line"><strong>Ringkasan:</strong> Seluruh mitra pada filter aktif berada dalam ambang batas rasio batal maksimal 2,0%.</div>', unsafe_allow_html=True)

    with c_d2:
        st.markdown('<div class="section-head">3. Simulasi perencanaan kapasitas H-1 (dinamis)</div>', unsafe_allow_html=True)
        st.markdown(f'<div class="section-desc">Menggunakan seri filter aktif ({label_filter_ringkas}) dan metode model {mode_sarima}</div>', unsafe_allow_html=True)
        sim_days = st.slider("Rentang simulasi (hari)", 7, 14, 7)
        chk_hol = st.checkbox("Hari H+1 merupakan libur nasional", value=False)
        chk_bulk = st.checkbox("Skenario pengiriman bulk >=20 resi (+38 resi)", value=False)
        chk_cargo = st.checkbox("Skenario kargo besar >=Rp 1 juta (+Rp 1,90 juta)", value=False)
        buffer_lvl = st.select_slider("Tingkat cadangan kapasitas", options=["80%", "90%", "95%"], value="95%")

        z_map = {"80%": 1.28, "90%": 1.64, "95%": 1.96}
        m_resi = jalankan_seleksi_sarima(tuple(df_daily_flt["total_resi"].tolist()), order_man, sorder_man)
        m_omz = jalankan_seleksi_sarima(tuple(df_daily_flt["omzet_juta"].tolist()), order_man, sorder_man)
        if m_resi is not None and m_omz is not None:
            o_sr, so_sr = m_resi["order"], m_resi["sorder"]
            lbl_sr = f"SARIMA({o_sr[0]},{o_sr[1]},{o_sr[2]})({so_sr[0]},{so_sr[1]},{so_sr[2]},{so_sr[3]})"
            fc_r = m_resi["fit_full"].get_forecast(steps=sim_days)
            fc_o = m_omz["fit_full"].get_forecast(steps=sim_days)
            base_r = np.maximum(0.0, np.asarray(fc_r.predicted_mean))
            se_r = np.asarray(fc_r.se_mean)
            base_o = np.maximum(0.0, np.asarray(fc_o.predicted_mean))
            se_o = np.asarray(fc_o.se_mean)

            if chk_hol:
                base_r[0] = max(0.0, base_r[0] - 54.0)
                base_o[0] = max(0.0, base_o[0] - 2.0)
            if chk_bulk:
                base_r[0] += 38.0
            if chk_cargo:
                base_o[0] += 1.90

            tgl_sim = pd.date_range(df_daily_flt["tanggal"].max() + pd.Timedelta(days=1), periods=sim_days, freq="D")
            hi_r = base_r + z_map[buffer_lvl] * se_r
            lo_r = np.maximum(0.0, base_r - z_map[buffer_lvl] * se_r)
            hi_o = base_o + z_map[buffer_lvl] * se_o

            st.markdown(
                kartu_kpi(
                    f"Kesiapan kapasitas H+1 ({lbl_sr})",
                    f"{int(np.ceil(base_r[0]))} resi (maks {int(np.ceil(hi_r[0]))})",
                    "Siaga kapasitas" if (chk_bulk or chk_cargo) else "Operasional normal",
                    AMBER_BG if (chk_bulk or chk_cargo) else GREEN_BG,
                    AMBER_TXT if (chk_bulk or chk_cargo) else GREEN_TXT,
                    f"Estimasi omzet H+1: Rp {fmt_id(base_o[0], 2)} jt (batas {buffer_lvl}: Rp {fmt_id(hi_o[0], 2)} jt)",
                ),
                unsafe_allow_html=True,
            )
            fig_s = go.Figure()
            fig_s.add_trace(go.Scatter(x=tgl_sim, y=hi_r, mode="lines", line=dict(width=0), showlegend=False))
            fig_s.add_trace(go.Scatter(x=tgl_sim, y=lo_r, mode="lines", fill="tonexty", fillcolor="rgba(46,117,182,0.14)", line=dict(width=0), name=f"Pita {buffer_lvl}"))
            fig_s.add_trace(go.Scatter(x=tgl_sim, y=base_r, mode="lines+markers", name="Proyeksi resi", line=dict(color=ACCENT, width=2.3), marker=dict(size=5)))
            tata_plotly(fig_s, f"Proyeksi skenario kapasitas ({len(kurir_pilih)} mitra)", tinggi=265, y_judul="Resi", t_margin=66, b_margin=38, leg_y=1.07)
            st.plotly_chart(fig_s, width="stretch", config=PLOTLY_CFG)

            df_sim = pd.DataFrame({
                "Tanggal": tgl_sim.strftime("%Y-%m-%d"),
                "Resi": np.round(base_r, 1),
                f"Batas {buffer_lvl}": np.round(hi_r, 1),
                "Omzet (jt)": np.round(base_o, 2),
            })
            st.dataframe(df_sim, width="stretch", hide_index=True, height=200)
        else:
            st.info("Rentang tanggal atau variasi data pada filter aktif terlalu pendek untuk simulasi SARIMA (minimal 21 hari dan tidak konstan).")

# Merender Tab 3: Peramalan harian SARIMA dinamis mengikuti seluruh filter sidebar
with tab3:
    st.markdown('<div class="section-head" style="margin-top:4px;">Proyeksi volume resi dan omzet harian (SARIMA)</div>', unsafe_allow_html=True)
    st.markdown(f'<div class="section-desc">Pemodelan dinamis musiman mingguan (s = 7) pada filter aktif: {label_filter_ringkas}</div>', unsafe_allow_html=True)

    pilih_seri = st.segmented_control("Pilih seri data", ["Volume resi harian", "Omzet bersih (Rp juta)"], default="Volume resi harian")
    kol_t = "total_resi" if pilih_seri == "Volume resi harian" else "omzet_juta"
    satuan = "resi" if kol_t == "total_resi" else "Rp juta"
    y_arr = df_daily_flt[kol_t].astype(float).to_numpy()
    hasil_s = jalankan_seleksi_sarima(tuple(y_arr.tolist()), order_man, sorder_man)

    if hasil_s is None:
        st.info("Data pada kombinasi filter aktif belum mencukupi untuk pemodelan SARIMA (dibutuhkan minimal 21 hari dengan variasi transaksi tidak nol). Perluas rentang tanggal atau tambah mitra/segmen.")
    else:
        o_s, so_s = hasil_s["order"], hasil_s["sorder"]
        lbl_mod = f"SARIMA({o_s[0]},{o_s[1]},{o_s[2]})({so_s[0]},{so_s[1]},{so_s[2]},{so_s[3]})"
        ff = hasil_s["fit_full"]

        wn_ok = hasil_s["lb7_p"] > 0.05
        ar_ok = hasil_s["arch1_p"] > 0.05
        html_kpi_tab4 = (
            '<div class="kpi-grid-4">'
            + kartu_kpi("Model terpilih", lbl_mod, mode_sarima, NEUTRAL_BG, NEUTRAL_TXT, f"AIC penuh {fmt_id(ff.aic, 2)}", compact_val=True)
            + kartu_kpi("Galat WAPE (uji 20%)", f"{fmt_id(hasil_s['wape_ho'], 2)}%", f"MAE {fmt_id(hasil_s['mae_ho'], 2)} {satuan}", NEUTRAL_BG, NEUTRAL_TXT, f"Evaluasi {hasil_s['n_test']} hari terakhir", focus=True)
            + kartu_kpi("Uji autokorelasi (Ljung-Box)", f"p = {fmt_id(hasil_s['lb7_p'], 3)}", "White noise terpenuhi" if wn_ok else "Masih ada autokorelasi", GREEN_BG if wn_ok else RED_BG, GREEN_TXT if wn_ok else RED_TXT, "Kriteria baik: p > 0,05")
            + kartu_kpi("Uji heteroskedastisitas (ARCH)", f"p = {fmt_id(hasil_s['arch1_p'], 3)}", "Homoskedastis" if ar_ok else "Terindikasi efek ARCH", GREEN_BG if ar_ok else AMBER_BG, GREEN_TXT if ar_ok else AMBER_TXT, "Kriteria baik: p > 0,05")
            + '</div>'
        )
        st.markdown(html_kpi_tab4, unsafe_allow_html=True)

        # Menampilkan grafik ramalan terlebih dahulu agar inti proyeksi mudah dibaca pimpinan
        fc_f = ff.get_forecast(steps=horizon_fc)
        ci_f = np.maximum(0.0, np.asarray(fc_f.conf_int(alpha=0.05)))
        pred_f = np.maximum(0.0, np.asarray(fc_f.predicted_mean))
        tgl_f = pd.date_range(df_daily_flt["tanggal"].max() + pd.Timedelta(days=1), periods=horizon_fc, freq="D")

        fig_fc = go.Figure()
        fig_fc.add_trace(go.Scatter(x=df_daily_flt["tanggal"], y=y_arr, mode="lines+markers", name=f"Aktual {hasil_s['n_total']} hari", line=dict(color=ACCENT, width=1.9), marker=dict(size=3.5)))
        fig_fc.add_trace(go.Scatter(x=tgl_f, y=ci_f[:, 1], mode="lines", line=dict(width=0), showlegend=False))
        fig_fc.add_trace(go.Scatter(x=tgl_f, y=ci_f[:, 0], mode="lines", fill="tonexty", fillcolor="rgba(201,106,42,0.18)", line=dict(width=0), name="Interval kepercayaan 95%"))
        fig_fc.add_trace(go.Scatter(x=tgl_f, y=pred_f, mode="lines+markers", name=f"Proyeksi {horizon_fc} hari", line=dict(color=HIGHLIGHT, width=2.4), marker=dict(size=5)))
        tata_plotly(fig_fc, f"Proyeksi {horizon_fc} hari ke depan ({pilih_seri}) - {lbl_mod}", tinggi=360, y_judul=satuan, t_margin=74, b_margin=40, leg_y=1.06)
        st.plotly_chart(fig_fc, width="stretch", config=PLOTLY_CFG)
        st.markdown(
            f'<div class="insight-line"><strong>Ringkasan:</strong> Akumulasi proyeksi {horizon_fc} hari sebesar <strong>{fmt_id(float(pred_f.sum()), 1)} {satuan}</strong> (rata-rata {fmt_id(float(pred_f.mean()), 2)} per hari) untuk filter {label_filter_ringkas}. '
            f'Pita oranye menyatakan rentang kepercayaan 95%. Karena cakupan data belum mencapai satu tahun penuh, efek musiman tahunan belum tertangkap.</div>',
            unsafe_allow_html=True,
        )

        df_out_fc = pd.DataFrame({"Tanggal": tgl_f.strftime("%Y-%m-%d"), "Proyeksi": np.round(pred_f, 2), "Batas_bawah_95": np.round(ci_f[:, 0], 2), "Batas_atas_95": np.round(ci_f[:, 1], 2)})
        st.download_button("Unduh hasil proyeksi (CSV)", df_out_fc.to_csv(index=False).encode("utf-8"), file_name=f"proyeksi_{kol_t}_{horizon_fc}hari.csv", mime="text/csv")

        # Menyimpan diagnostik statistik (ADF, ACF/PACF data latih, dan ACF residual)
        with st.expander("Lihat diagnostik statistik (ADF, ACF/PACF, kandidat model, dan koefisien)"):
            y_tr_diag = y_arr[:hasil_s["n_train"]]
            D1_tr = y_tr_diag[7:] - y_tr_diag[:-7] if len(y_tr_diag) > 10 else y_tr_diag
            adf_lvl = adfuller(y_tr_diag)[1] if len(y_tr_diag) > 12 and float(np.std(y_tr_diag)) > 1e-9 else float("nan")
            adf_d7 = adfuller(D1_tr)[1] if len(D1_tr) > 12 and float(np.std(D1_tr)) > 1e-9 else float("nan")
            st.markdown(
                f"Uji stasioneritas ADF pada data latih ({len(y_tr_diag)} hari): `p = {adf_lvl:.4f}` (level) | "
                f"`p = {adf_d7:.4f}` (differencing musiman lag 7). "
                f"Pola korelogram di bawah otomatis diperbarui sesuai filter aktif."
            )
            ca, cb, cc, cd = st.columns(4)
            with ca:
                st.plotly_chart(buat_grafik_korelogram(y_tr_diag, "ACF", "ACF data latih"), width="stretch", config=PLOTLY_CFG)
            with cb:
                st.plotly_chart(buat_grafik_korelogram(D1_tr, "ACF", "ACF diff musiman (lag 7)"), width="stretch", config=PLOTLY_CFG)
            with cc:
                st.plotly_chart(buat_grafik_korelogram(D1_tr, "PACF", "PACF diff musiman (lag 7)"), width="stretch", config=PLOTLY_CFG)
            with cd:
                st.plotly_chart(buat_grafik_korelogram(hasil_s["res_full"], "ACF", "ACF residual model final", max_lag=20), width="stretch", config=PLOTLY_CFG)

            st.markdown(
                f'<div class="plain-note"><strong>Interpretasi orde:</strong> '
                f'Model aktif pada seri terfilter adalah <code>{lbl_mod}</code> (dipilih melalui mode <strong>{mode_sarima}</strong>). '
                f'Bila lag non-musiman (1 sampai 6) berada di sekitar nol sedangkan lag musiman ke-7 signifikan, struktur musiman mingguan <code>(0,1,1,7)</code> sudah memadai. '
                f'Panel kanan menampilkan ACF residual untuk memeriksa apakah sisaan sudah acak (white noise).</div>',
                unsafe_allow_html=True,
            )

            ct1, ct2 = st.columns([1.6, 1.0])
            with ct1:
                st.markdown('<div class="section-head">Perbandingan 6 kandidat model</div>', unsafe_allow_html=True)
                if not hasil_s["df_kandidat"].empty:
                    st.dataframe(hasil_s["df_kandidat"], width="stretch", hide_index=True)
            with ct2:
                st.markdown(f'<div class="section-head">Estimasi parameter {lbl_mod}</div>', unsafe_allow_html=True)
                df_ct = pd.DataFrame({"Parameter": ff.param_names, "Koefisien": np.round(ff.params, 4), "SE": np.round(ff.bse, 4), "z": np.round(ff.zvalues, 3), "p-Value": np.round(ff.pvalues, 4)})
                st.dataframe(df_ct, width="stretch", hide_index=True)

# Merender Tab 4: Rekomendasi strategis dan operasional dinamis mengikuti filter aktif
with tab4:
    st.markdown('<div class="section-head" style="margin-top:4px;">Rekomendasi perbaikan kinerja dan rencana Q4 2026</div>', unsafe_allow_html=True)
    st.markdown(f'<div class="section-desc">Menyesuaikan temuan pada filter aktif ({label_filter_ringkas}) dengan acuan target bertahap Q4 total usaha Rp 287 juta</div>', unsafe_allow_html=True)

    # Menghitung indikator utama rekomendasi secara dinamis dari filter aktif
    q_top_kurir = "-"
    q_top_rasio = 0.0
    q_top_cnt = 0
    if not dq_flt.empty:
        dq_sort = dq_flt.sort_values("Rasio (%)", ascending=False)
        q_top_kurir = str(dq_sort.iloc[0]["Ekspedisi"])
        q_top_rasio = float(dq_sort.iloc[0]["Rasio (%)"])
        q_top_cnt = int(dq_sort.iloc[0]["Dikarantina"])
    nilai_q_flt = float(quar_flt["ongkir_rp"].sum()) if not quar_flt.empty and "ongkir_rp" in quar_flt.columns else 0.0
    n_vip_flt = int(df_tx_flt[df_tx_flt["segmen_pengirim"] == "VIP"]["shipper_key"].nunique())
    n_vip_resi = int(df_tx_flt[df_tx_flt["segmen_pengirim"] == "VIP"]["jumlah_resi"].sum())
    pct_vip_resi = (100.0 * n_vip_resi / resi_flt) if resi_flt > 0 else 0.0
    if not df_peak_flt.empty:
        jt_r = df_peak_flt.groupby("jam")["jumlah_booking"].sum().sort_values(ascending=False)
        jam_puncak_lbl = f"{int(jt_r.index[0]):02d}.00 WIB"
        jam_puncak_sub = f"Puncak {int(jt_r.iloc[0])} resi pada filter aktif"
    else:
        jam_puncak_lbl = "N/A"
        jam_puncak_sub = "JNE/JNT tanpa atribut jam"
    q4_months = target_cfg.get("q4_2026_realistic_targets", {}).get("months", [])
    total_q4_rp = sum(m.get("target_omzet_rp", 0) for m in q4_months) if q4_months else 287000000

    # Menyiapkan teks mitra yang turun di bawah 70% dari hasil DSS dinamis
    waspada_dss = df_wk_dss[df_wk_dss["Status"].str.startswith("Waspada")] if not df_wk_dss.empty else pd.DataFrame()
    if not waspada_dss.empty:
        info_dss_turun = ", ".join(f"{r['Ekspedisi']} ({fmt_id(r['Capaian (%)'], 1)}%)" for _, r in waspada_dss.iterrows())
        aksi_dss_rek = f"Tinjau ulang promo, tarif, dan retensi pelanggan pada {info_dss_turun}."
    else:
        info_dss_turun = "Tidak ada mitra di bawah 70%"
        aksi_dss_rek = "Pertahankan performa mitra aktif serta layanan penjemputan rutin."

    html_kpi_rek = (
        '<div class="kpi-grid-4">'
        + kartu_kpi("Target Q4 usaha (tetap)", fmt_rp(total_q4_rp), "Bertahap 3 bulan", NEUTRAL_BG, NEUTRAL_TXT, "Okt 90 jt, Nov 95 jt, Des 102 jt", focus=True)
        + kartu_kpi(f"Rasio batal tertinggi ({q_top_kurir})", f"{fmt_id(q_top_rasio, 2)}%", "Target <= 2,0%", AMBER_BG if q_top_rasio > 2.0 else GREEN_BG, AMBER_TXT if q_top_rasio > 2.0 else GREEN_TXT, f"{q_top_cnt} karantina ({fmt_rp(nilai_q_flt)})")
        + kartu_kpi("Akun VIP pada filter", f"{n_vip_flt} akun", f"{fmt_id(pct_vip_resi, 1)}% volume resi", NEUTRAL_BG, NEUTRAL_TXT, "Minimal 50 resi selama Q3")
        + kartu_kpi("Jam puncak (filter)", jam_puncak_lbl, "Target manifest < 2 jam", NEUTRAL_BG, NEUTRAL_TXT, jam_puncak_sub)
        + '</div>'
    )
    st.markdown(html_kpi_rek, unsafe_allow_html=True)

    # Menampilkan empat kartu pilar rekomendasi sejajar sama tinggi dan dinamis
    st.markdown('<div class="section-head">Empat langkah prioritas operasional</div>', unsafe_allow_html=True)
    pilar_rek = [
        ("Prioritas 1", "Manajer Operasional", "Verifikasi sebelum cetak STT", f"Fokus pada {q_top_kurir} ({q_top_cnt} resi karantina, rasio {fmt_id(q_top_rasio, 2)}%). Terapkan daftar periksa alamat serta pembayaran sebelum cetak resi agar rasio batal turun ke <=2,0%."),
        ("Prioritas 2", "Pemilik & Tim Layanan", "Retensi VIP & evaluasi promo", f"Prioritaskan penjemputan {n_vip_flt} akun VIP pada filter aktif ({fmt_id(pct_vip_resi, 1)}% resi). {aksi_dss_rek}"),
        ("Prioritas 3", "Koordinator Shift", f"Penguatan jam sibuk {jam_puncak_lbl}", "Sesuaikan dukungan staf loket dan penjemputan pada jam puncak serta gunakan simulasi H-1 dinamis menjelang puncak promosi 11.11 dan 12.12."),
        ("Prioritas 4", "Admin Data & Tim BI", "Disiplin data & histori 12 bulan", f"Rentang aktif mencakup {len(df_daily_flt)} hari. Lengkapi atribut jam dan berat JNE/JNT, jalankan ETL rutin via Apps Script, dan simpan histori hingga 12 bulan."),
    ]
    kartu_pilar_html = "".join(
        f'<div class="arch-box">'
        f'<div class="arch-step">{lbl_p} · {pic_p}</div>'
        f'<div class="arch-title">{jdl_p}</div>'
        f'<div class="arch-text">{isi_p}</div>'
        f'</div>'
        for lbl_p, pic_p, jdl_p, isi_p in pilar_rek
    )
    st.markdown(f'<div class="rek-grid-4">{kartu_pilar_html}</div>', unsafe_allow_html=True)

    # Menyusun tabel rencana aksi lengkap yang bergerak mengikuti filter aktif
    st.markdown('<div class="section-head">Matriks rencana tindak lanjut Q4 2026</div>', unsafe_allow_html=True)
    baris_aksi = [
        ("1", "Manajer Operasional", f"Rasio batal tertinggi: {q_top_kurir} {fmt_id(q_top_rasio, 2)}% ({q_top_cnt} resi)", "Audit penyebab batal dan terapkan daftar periksa alamat/pembayaran sebelum cetak STT", "Okt 2026 (Mgg 1-2)", "Rasio batal <=2,0%"),
        ("2", "Pemilik & Tim Layanan", f"DSS: {info_dss_turun}; {n_vip_flt} VIP ({fmt_id(pct_vip_resi, 1)}% resi)", aksi_dss_rek, "Mulai Okt 2026", "Retensi VIP >=90% & trafik pulih"),
        ("3", "Koordinator Shift", f"Puncak transaksi filter aktif pada {jam_puncak_lbl}", "Penambahan staf loket jam sibuk dan simulasi H-1 jelang 11.11 serta 12.12", "Okt-Des 2026", "Manifest first-mile < 2 jam"),
        ("4", "Admin Data & Tim BI", f"{tot_quar_flt} resi karantina & {len(df_daily_flt)} hari historis aktif", "Standardisasi pencatatan input, jadwal ETL Apps Script, dan histori 12 bulan", "Q4 2026-Q3 2027", "DW 0 selisih & SARIMA tahunan siap"),
    ]
    trs_aksi = "".join(
        f"<tr><td style='font-weight:600;color:{INK_PRIMARY};white-space:nowrap;'>{b[0]}</td>"
        f"<td style='color:{INK_PRIMARY};font-weight:500;'>{b[1]}</td>"
        f"<td>{b[2]}</td><td>{b[3]}</td>"
        f"<td style='white-space:nowrap;'>{b[4]}</td><td>{b[5]}</td></tr>"
        for b in baris_aksi
    )
    st.markdown(
        '<div class="clean-table-wrap"><table class="clean-table">'
        '<thead><tr><th>Prioritas</th><th>Penanggung jawab</th><th>Dasar temuan Q3</th><th>Rencana tindakan</th><th>Jadwal</th><th>Indikator keberhasilan</th></tr></thead>'
        f'<tbody>{trs_aksi}</tbody></table></div>',
        unsafe_allow_html=True,
    )

    # Menampilkan jadwal evaluasi target bulanan Q4 secara ringkas
    c_r1, c_r2 = st.columns([1.1, 1.0])
    with c_r1:
        st.markdown('<div class="section-head">Jadwal pemantauan target bertahap Q4 2026</div>', unsafe_allow_html=True)
        if q4_months:
            df_q4_tbl = pd.DataFrame([
                {
                    "Bulan": m.get("bulan", "-"),
                    "Target omzet": fmt_rp(m.get("target_omzet_rp", 0)),
                    "Target resi": int(m.get("target_resi", 0)),
                    "Fokus utama": m.get("katalis", "Pemantauan rutin akhir bulan"),
                }
                for m in q4_months
            ])
        else:
            df_q4_tbl = pd.DataFrame([
                {"Bulan": "Oktober 2026", "Target omzet": "Rp 90.000.000", "Target resi": 1780, "Fokus utama": "Harbolnas 10.10 & normalisasi pasca Sep"},
                {"Bulan": "November 2026", "Target omzet": "Rp 95.000.000", "Target resi": 1860, "Fokus utama": "Harbolnas 11.11 & restok akhir tahun"},
                {"Bulan": "Desember 2026", "Target omzet": "Rp 102.000.000", "Target resi": 1980, "Fokus utama": "12.12 & puncak Nataru (BPS Q4: 8,98% YoY)"},
            ])
        st.dataframe(df_q4_tbl, width="stretch", hide_index=True)
    with c_r2:
        st.markdown('<div class="section-head">Ritme evaluasi menggunakan dashboard</div>', unsafe_allow_html=True)
        st.markdown(
            '<div class="plain-note" style="margin-top:0;">'
            '<strong style="color:#111827;">Harian:</strong> Periksa kesiapan kapasitas H+1 pada tab Evaluasi & Simulasi H-1 sebelum pukul 14.00 WIB, terutama bila pelanggan VIP mengonfirmasi pengiriman bulk atau kargo besar.<br><br>'
            '<strong style="color:#111827;">Mingguan:</strong> Pantau indikator penurunan 4 minggu penuh. Bila ada mitra di bawah 70%, lakukan evaluasi promosi dan komunikasi pelanggan terlebih dahulu sebelum menyimpulkan penyebab tunggal.<br><br>'
            '<strong style="color:#111827;">Bulanan:</strong> Evaluasi capaian omzet terhadap target bertahap Q4 (Okt 90 jt, Nov 95 jt, Des 102 jt) serta perbarui data latih SARIMA seiring bertambahnya histori transaksi.'
            '</div>',
            unsafe_allow_html=True,
        )
