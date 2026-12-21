"""
Han's Laundry — Business Intelligence Dashboard (Streamlit)
-----------------------------------------------------------
Color system  : Sky-Cobalt Tonal Scale + Cool Ice Frosted Surfaces (WCAG AA/AAA)
Main question : Apakah pendapatan mencapai target, biaya & HPP terkendali, dan surplus sehat?

Tokens:
  canvas   gradasi biru (#E3F0FF -> #C7E0FC -> #A9CEF7)
  sidebar  gradasi biru kabut (#D1E4FB -> #C1DAFA -> #B0CFF4)
  surface  frosted rgba(244, 249, 255, 0.86) | mini-stat #E5F0FD | border #9EC2EB / #8FB6E3
  ink      #0B1D3B | secondary #243B5C | muted #445D80 | sidebar-caption #314B70
  brand    #2563B8 (primary) | #1D4F96 (tab/tag aktif) | #173B72 (hover/info) | #6EA8EC (mid)
  semantic ok #15803D | warn #B45309 | bad #B91C1C | neutral #526A8A

Dark mode token reference (tidak aktif secara default):
  canvas #0B1D3B -> #112B54 | sidebar #0E2244 | card rgba(23, 59, 114, 0.55)
  border #294A80 | ink #E3F0FF | muted #A9C4E8 | accent #6EA8EC

Problem rules (sumber: sheet 'Kebutuhan BI' - Staging Laundry Hans.xlsx):
  - Pencapaian target < 100%            -> Perlu perhatian (amber)
  - Rasio biaya op > 60% / > 70%        -> Waspada (amber) / Tinggi (red)
  - Rasio HPP > 25%                     -> Tinggi (amber)
  - Margin surplus < 35% / < 0          -> Tipis (amber) / Defisit (red)
  - Kontribusi kategori biaya > 40%     -> Dominan (amber)
  - Minggu tidak lengkap (hari < 7)     -> Ditandai abu-abu biru, dikecualikan dari WoW
  - Anomali konfirmasi owner            -> K133 (PENGELOLA 8%), Penjualan Lain-Lain ('KAS')

Data source : 'Data Warehouse Laundry Hans.xlsx' (dibaca langsung tanpa modifikasi Excel).
Deviation   : KPI card memakai Rupiah penuh (Rp24.606.000) dengan tabular-nums agar presisi
              sesuai evaluasi keuangan & akademik; sumbu grafik memakai format ringkas (rb/jt).
"""

import html
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

# ==============================================================================
# 1. KONFIGURASI & COLOR SYSTEM TOKENS
# ==============================================================================
st.set_page_config(
    page_title="Han's Laundry — BI Dashboard",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Brand Tonal Scale (Sky-Cobalt / Laundry Blue)
BLUE_50 = "#F2F7FF"
BLUE_100 = "#E3F0FF"
BLUE_200 = "#C7E0FC"
BLUE_300 = "#A9CEF7"
BLUE_400 = "#6EA8EC"
BLUE_500 = "#3B82D6"
BLUE_600 = "#2563B8"
BLUE_700 = "#1D4F96"
BLUE_800 = "#173B72"
BLUE_900 = "#0B1D3B"

# Surfaces & Gradients
BG_CANVAS = "#D8EAFF"
BG_GRADIENT = f"linear-gradient(135deg, {BLUE_100} 0%, {BLUE_200} 52%, {BLUE_300} 100%)"
SIDEBAR_GRADIENT = "linear-gradient(180deg, #D1E4FB 0%, #C1DAFA 55%, #B0CFF4 100%)"
SURFACE_GLASS = "rgba(244, 249, 255, 0.86)"
SURFACE_SOLID = "#EEF6FF"
INPUT_BG = "rgba(244, 249, 255, 0.86)"
MINI_BG = "#E5F0FD"
PILL_BG = "rgba(237, 244, 254, 0.88)"
PILL_TEXT = "#1E3A63"

# Borders, Dividers & Elevation
BORDER = "#9EC2EB"
BORDER_UI = "#8FB6E3"
SIDEBAR_DIVIDER = "rgba(29, 79, 150, 0.16)"
DIVIDER_SOFT = "rgba(29, 79, 150, 0.10)"
TRACK_BG = "rgba(29, 79, 150, 0.12)"
GRID_COLOR = "rgba(29, 79, 150, 0.10)"
CARD_SHADOW = "0 4px 16px rgba(17, 43, 84, 0.08)"

# Cool Ice-Slate Text
TEXT_PRIMARY = BLUE_900
TEXT_SECONDARY = "#243B5C"
TEXT_MUTED = "#445D80"
TEXT_ON_CANVAS_MUTED = "#243B5C"
TEXT_SIDEBAR_CAPTION = "#314B70"

# Data Viz & Active UI
ACCENT = BLUE_600
ACCENT_MID = BLUE_400
ACCENT_SOFT = "#BFD8F7"
TAB_ACTIVE = BLUE_700
TAG_BG = BLUE_700
TAG_HOVER = BLUE_800

# Semantic Colors
MONEY = "#15803D"
MONEY_SOFT = "#DCFCE7"
MONEY_BORDER = "#86EFAC"
MONEY_TEXT = "#14532D"

WARN = "#B45309"
WARN_SOFT = "#FEF3C7"
WARN_BORDER = "#FCD34D"
WARN_TEXT = "#78350F"

BAD = "#B91C1C"
BAD_SOFT = "#FEE2E2"
BAD_BORDER = "#FCA5A5"
BAD_TEXT = "#7F1D1D"

INFO_SOFT = "#DBEAFE"
INFO_BORDER = "#93C5FD"
INFO_TEXT = BLUE_800

NEUTRAL_SOFT = "#E2ECF8"
NEUTRAL_BORDER = "#B8CEE8"
NEUTRAL_TEXT = "#243B5C"
NEUTRAL_BAR = "#526A8A"
BAR_SLATE = "#6E8EB8"
GREY_BAR = "#A8BDD6"

DAY_ORDER = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Minggu"]
MONTH_SHORT_ID = {
    1: "Jan", 2: "Feb", 3: "Mar", 4: "Apr", 5: "Mei", 6: "Jun",
    7: "Jul", 8: "Agu", 9: "Sep", 10: "Okt", 11: "Nov", 12: "Des",
}
DEFAULT_FILENAME = "Data Warehouse Laundry Hans.xlsx"
REQUIRED_SHEETS = [
    "Dimensi Klasifikasi",
    "Dimensi Akun Kas",
    "Dimensi Waktu",
    "Tabel Fakta Kas",
    "Tabel Fakta Target",
]

st.markdown(
    f"""<style>
/* ---------- Kanvas utama & header ---------- */
.stApp {{
  background-color: {BG_CANVAS};
  background-image: {BG_GRADIENT};
  background-attachment: fixed;
  background-size: cover;
  color: {TEXT_PRIMARY};
  font-family: -apple-system, BlinkMacSystemFont, "Inter", "Segoe UI", Roboto, sans-serif;
  font-size: 14px;
}}
[data-testid="stAppViewContainer"],
[data-testid="stMain"],
.main {{
  background: transparent;
}}
header[data-testid="stHeader"] {{ background: transparent !important; }}

/* ---------- Sidebar selaras gradasi biru kabut ---------- */
section[data-testid="stSidebar"] {{
  background-color: #C1DAFA !important;
  background-image: {SIDEBAR_GRADIENT} !important;
  border-right: 1px solid {BORDER_UI};
  box-shadow: 2px 0 12px rgba(17, 43, 84, 0.05);
}}
section[data-testid="stSidebar"] > div {{
  padding-top: 1.15rem;
  background: transparent !important;
}}
section[data-testid="stSidebar"] [data-testid="stSidebarContent"],
section[data-testid="stSidebar"] [data-testid="stSidebarUserContent"] {{
  background: transparent !important;
}}
section[data-testid="stSidebar"] hr {{
  border-color: {SIDEBAR_DIVIDER} !important;
  margin: 0.9rem 0;
}}
section[data-testid="stSidebar"] label,
section[data-testid="stSidebar"] label p {{
  color: {TEXT_SECONDARY} !important;
  font-weight: 500;
}}
section[data-testid="stSidebar"] [data-testid="stCaptionContainer"] p {{
  color: {TEXT_SIDEBAR_CAPTION} !important;
  font-weight: 600;
  letter-spacing: 0.05em;
  font-size: 0.7rem;
}}

/* File uploader sidebar */
section[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] {{
  background: {INPUT_BG} !important;
  border: 1px dashed {BORDER_UI} !important;
  border-radius: 10px !important;
  color: {TEXT_SECONDARY} !important;
}}
section[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button {{
  background: {BLUE_50} !important;
  border: 1px solid {BORDER_UI} !important;
  color: {BLUE_800} !important;
  border-radius: 8px !important;
  font-weight: 500 !important;
}}
section[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button:hover {{
  background: {BLUE_100} !important;
  border-color: {BLUE_600} !important;
  color: {BLUE_900} !important;
}}
section[data-testid="stSidebar"] [data-testid="stFileUploaderDropzoneInstructions"] span,
section[data-testid="stSidebar"] [data-testid="stFileUploaderDropzoneInstructions"] small {{
  color: {TEXT_MUTED} !important;
}}

/* Input, select, multiselect & tags (menghilangkan merah default) */
[data-baseweb="select"] > div,
[data-baseweb="input"] > div,
div[data-testid="stNumberInput"] > div > div {{
  background: {INPUT_BG} !important;
  border-color: {BORDER_UI} !important;
  border-radius: 8px !important;
  color: {TEXT_PRIMARY} !important;
}}
[data-baseweb="select"] > div:focus-within,
[data-baseweb="input"] > div:focus-within {{
  border-color: {BLUE_600} !important;
  box-shadow: 0 0 0 1px {BLUE_600} !important;
}}
[data-baseweb="select"] input,
[data-baseweb="input"] input {{
  color: {TEXT_PRIMARY} !important;
}}
[data-baseweb="select"] input::placeholder {{
  color: {TEXT_MUTED} !important;
}}
div[data-testid="stNumberInput"] button {{
  background: {MINI_BG} !important;
  color: {BLUE_800} !important;
  border-color: {BORDER_UI} !important;
}}
div[data-testid="stNumberInput"] button:hover {{
  background: {BLUE_200} !important;
}}
span[data-baseweb="tag"] {{
  background-color: {TAG_BG} !important;
  border: 1px solid {BLUE_800} !important;
  color: #FFFFFF !important;
  border-radius: 6px !important;
}}
span[data-baseweb="tag"]:hover {{
  background-color: {TAG_HOVER} !important;
}}
span[data-baseweb="tag"] span {{
  color: #FFFFFF !important;
}}
span[data-baseweb="tag"] svg {{
  fill: #E3F0FF !important;
  color: #E3F0FF !important;
}}

/* Slider & toggle sidebar */
section[data-testid="stSidebar"] [data-baseweb="slider"] div[role="slider"] {{
  background-color: {BLUE_600} !important;
  border: 2px solid #FFFFFF !important;
  box-shadow: 0 1px 4px rgba(11, 29, 59, 0.25) !important;
}}
section[data-testid="stSidebar"] [data-testid="stTickBarMin"],
section[data-testid="stSidebar"] [data-testid="stTickBarMax"],
section[data-testid="stSidebar"] [data-testid="stThumbValue"] {{
  color: {TEXT_SIDEBAR_CAPTION} !important;
}}
section[data-testid="stSidebar"] input[type="checkbox"]:checked + div {{
  background-color: {BLUE_600} !important;
}}

/* Selectbox di area konten utama */
div[data-testid="stSelectbox"] label p {{
  color: {TEXT_SECONDARY} !important;
  font-weight: 500;
}}

/* ---------- Layout & Header ---------- */
.block-container {{
  padding: 1.15rem 1.65rem 2.2rem 1.65rem;
  max-width: 1440px;
}}
.topbar {{
  display: flex; flex-wrap: wrap; justify-content: space-between;
  align-items: center; gap: 0.7rem; margin-bottom: 0.9rem;
}}
.topbar-title {{
  font-size: 1.32rem; font-weight: 600; color: {TEXT_PRIMARY};
  letter-spacing: -0.02em; line-height: 1.2; margin: 0;
}}
.topbar-sub {{ font-size: 0.81rem; color: {TEXT_ON_CANVAS_MUTED}; margin: 0.2rem 0 0 0; }}
.pill-group {{ display: flex; flex-wrap: wrap; gap: 0.42rem; align-items: center; }}
.pill {{
  display: inline-flex; align-items: center; gap: 0.35rem;
  background: {PILL_BG}; border: 1px solid {BORDER}; border-radius: 999px;
  backdrop-filter: blur(8px); -webkit-backdrop-filter: blur(8px);
  padding: 0.25rem 0.68rem; font-size: 0.74rem; font-weight: 500;
  color: {PILL_TEXT}; white-space: nowrap; font-variant-numeric: tabular-nums;
}}
.pill-ok {{ background: {MONEY_SOFT}; border-color: {MONEY_BORDER}; color: {MONEY_TEXT}; }}
.pill-warn {{ background: {WARN_SOFT}; border-color: {WARN_BORDER}; color: {WARN_TEXT}; }}
.dot {{ width: 7px; height: 7px; border-radius: 50%; display: inline-block; }}

/* ---------- Kartu frosted glass (HTML & st.container(border=True)) ---------- */
.card,
div[data-testid="stVerticalBlockBorderWrapper"] {{
  background: {SURFACE_GLASS} !important;
  border: 1px solid {BORDER} !important;
  border-radius: 12px !important;
  box-shadow: {CARD_SHADOW} !important;
  backdrop-filter: blur(10px);
  -webkit-backdrop-filter: blur(10px);
}}
.card {{
  padding: 0.92rem 1.05rem;
  margin-bottom: 0.75rem;
}}
div[data-testid="stVerticalBlockBorderWrapper"] {{
  padding: 0.92rem 1.05rem 0.65rem 1.05rem !important;
  margin-bottom: 0.75rem;
}}
div[data-testid="stVerticalBlockBorderWrapper"] > div {{
  background: transparent !important;
  border: none !important;
  gap: 0.25rem !important;
}}

.kpi-card {{
  background: {SURFACE_GLASS};
  border: 1px solid {BORDER};
  border-radius: 12px;
  box-shadow: {CARD_SHADOW};
  backdrop-filter: blur(10px);
  -webkit-backdrop-filter: blur(10px);
  padding: 0.9rem 1rem 0.82rem 1rem;
  height: 100%;
  display: flex; flex-direction: column; justify-content: space-between;
}}
.kpi-head {{ display: flex; justify-content: space-between; align-items: center; gap: 0.4rem; margin-bottom: 0.42rem; }}
.kpi-label {{ font-size: 0.77rem; font-weight: 500; color: {TEXT_MUTED}; }}
.chip {{
  display: inline-block; padding: 0.13rem 0.48rem; border-radius: 999px;
  font-size: 0.69rem; font-weight: 600; font-variant-numeric: tabular-nums; white-space: nowrap;
  border: 1px solid transparent;
}}
.chip-ok {{ background: {MONEY_SOFT}; border-color: {MONEY_BORDER}; color: {MONEY_TEXT}; }}
.chip-warn {{ background: {WARN_SOFT}; border-color: {WARN_BORDER}; color: {WARN_TEXT}; }}
.chip-bad {{ background: {BAD_SOFT}; border-color: {BAD_BORDER}; color: {BAD_TEXT}; }}
.chip-info {{ background: {INFO_SOFT}; border-color: {INFO_BORDER}; color: {INFO_TEXT}; }}
.chip-neutral {{ background: {NEUTRAL_SOFT}; border-color: {NEUTRAL_BORDER}; color: {NEUTRAL_TEXT}; }}

.kpi-value {{
  font-size: 1.44rem; font-weight: 600; color: {TEXT_PRIMARY};
  letter-spacing: -0.02em; line-height: 1.2; font-variant-numeric: tabular-nums;
}}
.bullet-wrap {{
  position: relative; height: 6px; background: {TRACK_BG};
  border-radius: 999px; margin: 0.62rem 0 0.42rem 0;
}}
.bullet-fill {{ height: 100%; border-radius: 999px; }}
.bullet-tick {{
  position: absolute; top: -3px; width: 2px; height: 12px;
  background: {TEXT_PRIMARY}; border-radius: 1px;
}}
.kpi-foot {{
  display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center;
  gap: 0.15rem 0.45rem;
  font-size: 0.72rem; color: {TEXT_MUTED}; font-variant-numeric: tabular-nums;
}}
.kpi-foot span {{ white-space: nowrap; }}

.panel-head {{
  display: flex; flex-wrap: wrap; justify-content: space-between; align-items: baseline;
  gap: 0.35rem 0.5rem; margin-bottom: 0.55rem;
}}
.panel-title {{ font-size: 0.88rem; font-weight: 600; color: {TEXT_PRIMARY}; }}
.panel-meta {{ font-size: 0.72rem; color: {TEXT_MUTED}; font-variant-numeric: tabular-nums; }}

.attn-row {{
  display: flex; justify-content: space-between; align-items: center; gap: 0.55rem;
  padding: 0.5rem 0; border-bottom: 1px solid {DIVIDER_SOFT};
}}
.attn-row:first-child {{ padding-top: 0.1rem; }}
.attn-row:last-child {{ border-bottom: none; padding-bottom: 0.05rem; }}
.attn-name {{ font-size: 0.79rem; font-weight: 500; color: {TEXT_PRIMARY}; }}
.attn-meta {{ font-size: 0.71rem; color: {TEXT_MUTED}; font-variant-numeric: tabular-nums; }}

.bar-row {{ padding: 0.44rem 0; border-bottom: 1px solid {DIVIDER_SOFT}; }}
.bar-row:last-child {{ border-bottom: none; padding-bottom: 0.05rem; }}
.bar-row-top {{ display: flex; justify-content: space-between; align-items: center; gap: 0.5rem; margin-bottom: 0.28rem; }}
.bar-name {{ font-size: 0.79rem; font-weight: 500; color: {TEXT_PRIMARY}; }}
.bar-val {{ font-size: 0.78rem; font-weight: 500; color: {TEXT_PRIMARY}; font-variant-numeric: tabular-nums; white-space: nowrap; }}
.bar-track {{ width: 100%; height: 4px; background: {TRACK_BG}; border-radius: 999px; overflow: hidden; }}
.bar-fill {{ height: 100%; border-radius: 999px; }}

.mini-grid {{ display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 0.6rem; }}
.mini-stat {{ background: {MINI_BG}; border: 1px solid {BORDER}; border-radius: 8px; padding: 0.55rem 0.7rem; }}
.mini-stat-label {{ font-size: 0.7rem; color: #385275; font-weight: 500; }}
.mini-stat-val {{ font-size: 0.94rem; font-weight: 600; color: {TEXT_PRIMARY}; font-variant-numeric: tabular-nums; margin-top: 0.1rem; }}

.brand-box {{ padding-bottom: 0.8rem; margin-bottom: 0.8rem; border-bottom: 1px solid {SIDEBAR_DIVIDER}; }}
.brand-name {{ font-size: 1rem; font-weight: 600; color: {TEXT_PRIMARY}; letter-spacing: -0.01em; }}
.brand-sub {{ font-size: 0.73rem; color: {TEXT_SIDEBAR_CAPTION}; margin-top: 0.1rem; }}

/* ---------- Tabs (override kuat agar tidak merah default) ---------- */
div[data-testid="stTabs"] [data-baseweb="tab-list"] {{
  border-bottom: 1px solid {SIDEBAR_DIVIDER} !important;
  gap: 0.2rem;
}}
div[data-testid="stTabs"] button[data-baseweb="tab"] {{
  font-size: 0.83rem !important;
  font-weight: 500 !important;
  color: {TEXT_ON_CANVAS_MUTED} !important;
  padding: 0.44rem 0.9rem !important;
  background: transparent !important;
}}
div[data-testid="stTabs"] button[data-baseweb="tab"] p {{
  color: {TEXT_ON_CANVAS_MUTED} !important;
}}
div[data-testid="stTabs"] button[data-baseweb="tab"]:hover,
div[data-testid="stTabs"] button[data-baseweb="tab"]:hover p {{
  color: {BLUE_800} !important;
}}
div[data-testid="stTabs"] button[data-baseweb="tab"][aria-selected="true"],
div[data-testid="stTabs"] button[data-baseweb="tab"][aria-selected="true"] p {{
  color: {TAB_ACTIVE} !important;
  font-weight: 600 !important;
}}
div[data-testid="stTabs"] [data-baseweb="tab-highlight"] {{
  background-color: {TAB_ACTIVE} !important;
  height: 2.5px !important;
  border-radius: 2px;
}}

/* ---------- Tabel DataFrame ---------- */
div[data-testid="stDataFrame"] {{
  background: {SURFACE_GLASS} !important;
  border: 1px solid {BORDER} !important;
  border-radius: 12px !important;
  box-shadow: {CARD_SHADOW} !important;
  overflow: hidden;
}}

@media (max-width: 768px) {{
  .block-container {{ padding: 0.8rem 0.85rem 1.8rem 0.85rem; }}
  .kpi-value {{ font-size: 1.22rem; }}
}}
</style>""",
    unsafe_allow_html=True,
)


# ==============================================================================
# 2. UTILITAS FORMAT & KOMPONEN UI
# ==============================================================================
def esc(text: object) -> str:
    return html.escape(str(text))


def fmt_rp(value: Optional[float], show_sign: bool = False) -> str:
    """Format Rupiah penuh bebas locale OS, mis. Rp24.606.000."""
    if value is None or pd.isna(value):
        return "—"
    v = round(float(value))
    sign = "-" if v < 0 else ("+" if (show_sign and v > 0) else "")
    return f"{sign}Rp{abs(v):,}".replace(",", ".")


def fmt_rp_compact(value: Optional[float]) -> str:
    """Format ringkas truncating (tidak membulatkan ke atas: 999.999 -> Rp999 rb)."""
    if value is None or pd.isna(value):
        return "—"
    sign = "-" if value < 0 else ""
    av = abs(float(value))
    if av >= 1_000_000:
        trunc = int(av // 100_000) / 10.0
        txt = f"{trunc:.1f}".rstrip("0").rstrip(".").replace(".", ",")
        return f"{sign}Rp{txt} jt"
    if av >= 1_000:
        return f"{sign}Rp{int(av // 1_000)} rb"
    return f"{sign}Rp{int(av)}"


def fmt_pct(ratio: Optional[float], decimals: int = 1, show_sign: bool = False) -> str:
    """Format rasio desimal (0.4261 -> '42,6%'); nilai sangat kecil -> '<0,1%'."""
    if ratio is None or pd.isna(ratio):
        return "—"
    pct = float(ratio) * 100.0
    if 0 < abs(pct) < 0.1:
        return "<0,1%" if pct > 0 else ">-0,1%"
    sign = "+" if (show_sign and pct > 0) else ""
    return f"{sign}{pct:.{decimals}f}%".replace(".", ",")


def fmt_tgl(dt) -> str:
    if pd.isna(dt):
        return "—"
    d = pd.to_datetime(dt)
    return f"{d.day:02d} {MONTH_SHORT_ID[d.month]} {d.year}"


def fmt_range(d_min, d_max) -> str:
    a, b = pd.to_datetime(d_min), pd.to_datetime(d_max)
    if a.month == b.month and a.year == b.year:
        return f"{a.day}–{b.day} {MONTH_SHORT_ID[a.month]} {a.year}"
    return f"{fmt_tgl(a)} – {fmt_tgl(b)}"


def render_kpi_bullet(
    label: str,
    value_str: str,
    chip_text: str,
    chip_kind: str,
    fill_pct: float,
    tick_pct: float,
    fill_color: str,
    foot_left: str,
    foot_right: str,
) -> str:
    f_w = max(0.0, min(100.0, float(fill_pct)))
    t_x = max(1.0, min(98.5, float(tick_pct)))
    return (
        f'<div class="kpi-card">'
        f'<div class="kpi-head">'
        f'<span class="kpi-label">{esc(label)}</span>'
        f'<span class="chip chip-{chip_kind}">{esc(chip_text)}</span>'
        f'</div>'
        f'<div class="kpi-value">{esc(value_str)}</div>'
        f'<div class="bullet-wrap">'
        f'<div class="bullet-fill" style="width:{f_w:.1f}%;background:{fill_color};"></div>'
        f'<div class="bullet-tick" style="left:{t_x:.1f}%;"></div>'
        f'</div>'
        f'<div class="kpi-foot"><span>{esc(foot_left)}</span><span>{esc(foot_right)}</span></div>'
        f'</div>'
    )


def render_share_rows(rows: List[Dict[str, object]]) -> str:
    if not rows:
        return f'<div style="color:{TEXT_MUTED};font-size:0.8rem;padding:0.5rem 0;">Tidak ada data.</div>'
    out = []
    for r in rows:
        chip = f' <span class="chip chip-{r.get("chip_kind", "neutral")}">{esc(r["chip_text"])}</span>' if r.get("chip_text") else ""
        sub = f'<div class="attn-meta">{esc(r["sub"])}</div>' if r.get("sub") else ""
        w = max(0.0, min(100.0, float(r["pct_bar"])))
        out.append(
            f'<div class="bar-row">'
            f'<div class="bar-row-top">'
            f'<div><span class="bar-name">{esc(r["label"])}</span>{chip}{sub}</div>'
            f'<span class="bar-val">{esc(r["value"])}</span>'
            f'</div>'
            f'<div class="bar-track"><div class="bar-fill" style="width:{w:.1f}%;background:{r["color"]};"></div></div>'
            f'</div>'
        )
    return "".join(out)


def render_attention_list(items: List[Dict[str, str]]) -> str:
    if not items:
        return (
            f'<div class="attn-row">'
            f'<div><div class="attn-name">Semua indikator dalam batas</div>'
            f'<div class="attn-meta">Filter aktif · tanpa deviasi</div></div>'
            f'<span class="chip chip-ok">Aman</span>'
            f'</div>'
        )
    return "".join(
        f'<div class="attn-row">'
        f'<div><div class="attn-name">{esc(it["title"])}</div>'
        f'<div class="attn-meta">{esc(it["meta"])}</div></div>'
        f'<span class="chip chip-{it["kind"]}">{esc(it["badge"])}</span>'
        f'</div>'
        for it in items
    )


def style_plotly(fig: go.Figure, height: int = 275, show_legend: bool = False) -> go.Figure:
    fig.update_layout(
        height=height,
        margin=dict(l=6, r=8, t=12, b=24),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(
            size=11,
            color=TEXT_SECONDARY,
            family="-apple-system, BlinkMacSystemFont, Inter, Segoe UI, sans-serif",
        ),
        showlegend=show_legend,
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=1.02,
            xanchor="right",
            x=1,
            font=dict(size=11, color=TEXT_SECONDARY),
        ),
        hoverlabel=dict(
            bgcolor=TEXT_PRIMARY,
            bordercolor=TEXT_PRIMARY,
            font=dict(color="#FFFFFF", size=12),
        ),
        bargap=0.28,
    )
    fig.update_xaxes(
        showgrid=False,
        linecolor=BORDER,
        tickfont=dict(color=TEXT_MUTED, size=10.5),
    )
    fig.update_yaxes(
        showgrid=True,
        gridcolor=GRID_COLOR,
        zeroline=False,
        linecolor="rgba(0,0,0,0)",
        tickfont=dict(color=TEXT_MUTED, size=10.5),
    )
    return fig


def make_rp_ticks(max_val: float, n_steps: int = 4) -> Tuple[List[float], List[str]]:
    if max_val <= 0:
        return [0.0], ["Rp0"]
    raw_step = max_val / n_steps
    mag = 10 ** (len(str(int(raw_step))) - 1) if raw_step >= 10 else 1
    step = max(mag, round(raw_step / mag) * mag)
    vals = [0.0]
    while vals[-1] < max_val:
        vals.append(vals[-1] + step)
    labels = ["Rp0" if v == 0 else fmt_rp_compact(v) for v in vals]
    return vals, labels


# ==============================================================================
# 3. PEMUATAN DATA WAREHOUSE & PERHITUNGAN DINAMIS
# ==============================================================================
def _clean_cols(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    return df


@st.cache_data(show_spinner=False)
def load_warehouse(file_source) -> Dict[str, object]:
    xls = pd.ExcelFile(file_source, engine="openpyxl")
    missing = [s for s in REQUIRED_SHEETS if s not in xls.sheet_names]
    if missing:
        raise ValueError(f"Sheet wajib tidak ditemukan: {', '.join(missing)}")

    dim_klas = _clean_cols(pd.read_excel(xls, "Dimensi Klasifikasi")).dropna(subset=["ID_Klasifikasi"]).copy()
    dim_akun = _clean_cols(pd.read_excel(xls, "Dimensi Akun Kas")).dropna(subset=["ID_Akun"]).copy()
    dim_waktu = _clean_cols(pd.read_excel(xls, "Dimensi Waktu")).dropna(subset=["ID_Waktu"]).copy()
    fakta_kas = _clean_cols(pd.read_excel(xls, "Tabel Fakta Kas")).dropna(subset=["Kas_ID"]).copy()
    fakta_target = _clean_cols(pd.read_excel(xls, "Tabel Fakta Target")).dropna(subset=["ID_Waktu"]).copy()

    for c in ["ID_Waktu", "ID_Klasifikasi", "ID_Akun", "Jumlah_Transaksi", "Nominal_Masuk", "Nominal_Keluar", "Nominal_Bersih"]:
        fakta_kas[c] = pd.to_numeric(fakta_kas[c], errors="coerce").fillna(0)
    for c in ["ID_Waktu", "ID_Klasifikasi", "ID_Akun"]:
        fakta_kas[c] = fakta_kas[c].astype(int)
    fakta_kas["Keterangan"] = fakta_kas["Keterangan"].fillna("").astype(str).str.strip()

    dim_waktu["ID_Waktu"] = pd.to_numeric(dim_waktu["ID_Waktu"]).astype(int)
    dim_waktu["Tanggal"] = pd.to_datetime(dim_waktu["Tanggal"])
    dim_waktu["Awal Minggu"] = pd.to_datetime(dim_waktu["Awal Minggu"])
    dim_waktu["Minggu Ke"] = pd.to_numeric(dim_waktu["Minggu Ke"]).astype(int)
    dim_waktu["Bulan"] = pd.to_numeric(dim_waktu["Bulan"]).astype(int)
    dim_waktu["Tahun"] = pd.to_numeric(dim_waktu["Tahun"]).astype(int)

    dim_klas["ID_Klasifikasi"] = pd.to_numeric(dim_klas["ID_Klasifikasi"]).astype(int)
    dim_akun["ID_Akun"] = pd.to_numeric(dim_akun["ID_Akun"]).astype(int)
    fakta_target["ID_Waktu"] = pd.to_numeric(fakta_target["ID_Waktu"]).astype(int)
    fakta_target["Target_Pendapatan"] = pd.to_numeric(fakta_target["Target_Pendapatan"], errors="coerce").fillna(0)

    dm = (
        fakta_kas
        .merge(dim_waktu, on="ID_Waktu", how="left")
        .merge(dim_klas, on="ID_Klasifikasi", how="left")
        .merge(dim_akun, on="ID_Akun", how="left")
    )
    dm["Tanggal_Label"] = dm["Tanggal"].apply(fmt_tgl)
    dm["Minggu_Label"] = dm["Minggu Ke"].apply(lambda w: f"W{w}")

    integrity = {
        "unmatched_waktu": int(dm["Tanggal"].isna().sum()),
        "unmatched_klasifikasi": int(dm["Nama Klasifikasi"].isna().sum()),
        "unmatched_akun": int(dm["Nama Akun"].isna().sum()),
        "dup_kas_id": int(fakta_kas["Kas_ID"].duplicated().sum()),
        "net_diff": float((dm["Nominal_Masuk"] - dm["Nominal_Keluar"] - dm["Nominal_Bersih"]).abs().sum()),
    }

    ref_values: Dict[str, float] = {}
    for sh in xls.sheet_names:
        if sh.strip().lower() == "tabel pivot":
            raw_p = pd.read_excel(xls, sheet_name=sh, header=None)
            matches = raw_p.index[
                raw_p.iloc[:, 0].astype(str).str.contains("Rekonsiliasi dengan Lap Keu", case=False, na=False)
            ].tolist()
            if matches:
                for idx in range(matches[0] + 2, len(raw_p)):
                    lbl = raw_p.iat[idx, 0]
                    val = raw_p.iat[idx, 2] if raw_p.shape[1] > 2 else None
                    if pd.notna(lbl) and pd.notna(val):
                        try:
                            ref_values[str(lbl).strip()] = float(val)
                        except (TypeError, ValueError):
                            pass
            break

    return {
        "dm": dm,
        "dim_waktu": dim_waktu,
        "dim_klas": dim_klas,
        "dim_akun": dim_akun,
        "fakta_target": fakta_target,
        "integrity": integrity,
        "ref_values": ref_values,
    }


def apply_k133_mode(dm: pd.DataFrame, reclassify_nonop: bool) -> pd.DataFrame:
    if not reclassify_nonop:
        return dm
    out = dm.copy()
    mask = out["Keterangan"].str.contains("PENGELOLA", case=False, na=False) & (out["Kelompok"] == "Biaya")
    out.loc[mask, "Kelompok"] = "Biaya Non Operasional"
    out.loc[mask, "Kategori"] = "Bagi Hasil (Simulasi)"
    return out


def compute_kpis(df: pd.DataFrame) -> Dict[str, Optional[float]]:
    p_df = df[df["Kategori"] == "Pendapatan"]
    b_df = df[df["Kelompok"] == "Biaya"]
    h_df = df[df["Kategori"] == "HPP"]
    nb_df = df[df["Kelompok"] == "Biaya Non Operasional"]
    np_df = df[df["Kelompok"] == "Pendapatan Non Operasional"]

    pend = float((p_df["Nominal_Masuk"] - p_df["Nominal_Keluar"]).sum())
    biaya_op = float((b_df["Nominal_Keluar"] - b_df["Nominal_Masuk"]).sum())
    hpp = float((h_df["Nominal_Keluar"] - h_df["Nominal_Masuk"]).sum())
    biaya_nonop = float((nb_df["Nominal_Keluar"] - nb_df["Nominal_Masuk"]).sum())
    pend_nonop = float((np_df["Nominal_Masuk"] - np_df["Nominal_Keluar"]).sum())

    surplus_op = pend - biaya_op
    net_profit = surplus_op + pend_nonop - biaya_nonop
    return {
        "pendapatan": pend,
        "biaya_op": biaya_op,
        "hpp": hpp,
        "biaya_nonop": biaya_nonop,
        "pend_nonop": pend_nonop,
        "surplus_op": surplus_op,
        "net_profit": net_profit,
        "rasio_biaya": (biaya_op / pend) if pend > 0 else None,
        "rasio_hpp": (hpp / pend) if pend > 0 else None,
        "porsi_hpp_biaya": (hpp / biaya_op) if biaya_op > 0 else None,
        "margin_surplus": (surplus_op / pend) if pend > 0 else None,
        "jumlah_tx": int(len(df)),
        "jumlah_hari": int(df["Tanggal"].nunique()),
    }


def compute_weekly(dm: pd.DataFrame, dim_waktu: pd.DataFrame) -> pd.DataFrame:
    rows = []
    prev_complete_rev = None
    for (mk, ml), gw in dim_waktu.groupby(["Minggu Ke", "Minggu Lengkap"], sort=True):
        sub = dm[dm["ID_Waktu"].isin(gw["ID_Waktu"])]
        p = float((sub.loc[sub["Kategori"] == "Pendapatan", "Nominal_Masuk"] - sub.loc[sub["Kategori"] == "Pendapatan", "Nominal_Keluar"]).sum())
        b = float((sub.loc[sub["Kelompok"] == "Biaya", "Nominal_Keluar"] - sub.loc[sub["Kelompok"] == "Biaya", "Nominal_Masuk"]).sum())
        h = float((sub.loc[sub["Kategori"] == "HPP", "Nominal_Keluar"] - sub.loc[sub["Kategori"] == "HPP", "Nominal_Masuk"]).sum())
        is_complete = str(ml).strip().lower() == "ya"
        wow = ((p - prev_complete_rev) / prev_complete_rev) if (is_complete and prev_complete_rev and prev_complete_rev > 0) else None
        if is_complete:
            prev_complete_rev = p
        rows.append({
            "Minggu_Ke": int(mk),
            "Minggu": f"W{int(mk)}",
            "Rentang": fmt_range(gw["Tanggal"].min(), gw["Tanggal"].max()),
            "Hari": int(len(gw)),
            "Lengkap": is_complete,
            "Status_Minggu": "Lengkap" if is_complete else f"Parsial ({len(gw)}h)",
            "Pendapatan": p,
            "Biaya_Op": b,
            "HPP": h,
            "Surplus_Op": p - b,
            "Rasio_Biaya": (b / p) if p > 0 else None,
            "Rasio_HPP": (h / p) if p > 0 else None,
            "Margin": ((p - b) / p) if p > 0 else None,
            "WoW": wow,
        })
    return pd.DataFrame(rows)


def compute_daily(dm: pd.DataFrame, dim_waktu: pd.DataFrame) -> pd.DataFrame:
    base = dim_waktu[["ID_Waktu", "Tanggal", "Hari", "Minggu Ke", "Minggu Lengkap"]].sort_values("Tanggal").copy()
    p_d = dm[dm["Kategori"] == "Pendapatan"].groupby("ID_Waktu", as_index=False)["Nominal_Masuk"].sum().rename(columns={"Nominal_Masuk": "Pendapatan"})
    b_d = dm[dm["Kelompok"] == "Biaya"].groupby("ID_Waktu", as_index=False)["Nominal_Keluar"].sum().rename(columns={"Nominal_Keluar": "Biaya_Op"})
    out = base.merge(p_d, on="ID_Waktu", how="left").merge(b_d, on="ID_Waktu", how="left").fillna({"Pendapatan": 0.0, "Biaya_Op": 0.0})
    out["Net_Op"] = out["Pendapatan"] - out["Biaya_Op"]
    out["Tanggal_Label"] = out["Tanggal"].apply(fmt_tgl)
    return out


# ==============================================================================
# 4. SIDEBAR & MUAT DATA
# ==============================================================================
with st.sidebar:
    st.markdown(
        '<div class="brand-box">'
        '<div class="brand-name">Han&#39;s Laundry</div>'
        '<div class="brand-sub">Business Intelligence · Kelompok E</div>'
        '</div>',
        unsafe_allow_html=True,
    )
    uploaded = st.file_uploader(
        "Sumber Data Warehouse (.xlsx)",
        type=["xlsx"],
        help=f"Kosongkan untuk membaca otomatis '{DEFAULT_FILENAME}'.",
    )
    if uploaded is not None:
        data_source, source_label = uploaded, uploaded.name
    elif Path(DEFAULT_FILENAME).exists():
        data_source, source_label = DEFAULT_FILENAME, DEFAULT_FILENAME
    else:
        st.error(f"File '{DEFAULT_FILENAME}' tidak ditemukan. Unggah file Excel Data Warehouse.")
        st.stop()

try:
    wh = load_warehouse(data_source)
except Exception as exc:
    st.error(f"Gagal membaca Data Warehouse: {exc}")
    st.stop()

dm_raw: pd.DataFrame = wh["dm"]
dim_waktu: pd.DataFrame = wh["dim_waktu"]
dim_akun: pd.DataFrame = wh["dim_akun"]
fakta_target: pd.DataFrame = wh["fakta_target"]
integrity: Dict[str, float] = wh["integrity"]
ref_values: Dict[str, float] = wh["ref_values"]

if dm_raw.empty:
    st.warning("Tabel Fakta Kas kosong.")
    st.stop()

target_default = int(round(float(fakta_target["Target_Pendapatan"].sum()))) or 25_000_000
total_days_all = int(dim_waktu["Tanggal"].nunique())

with st.sidebar:
    st.caption("FILTER")
    week_options = sorted(dim_waktu["Minggu Ke"].unique().tolist())
    week_labels = {
        w: f"W{w} · {fmt_range(dim_waktu.loc[dim_waktu['Minggu Ke'] == w, 'Tanggal'].min(), dim_waktu.loc[dim_waktu['Minggu Ke'] == w, 'Tanggal'].max())}"
        + (" (parsial)" if str(dim_waktu.loc[dim_waktu["Minggu Ke"] == w, "Minggu Lengkap"].iloc[0]).lower() != "ya" else "")
        for w in week_options
    }
    selected_weeks = st.multiselect("Minggu", options=week_options, default=week_options, format_func=lambda w: week_labels[w])

    akun_opts = sorted(dim_akun["Nama Akun"].dropna().unique().tolist())
    active_akuns = dm_raw["Nama Akun"].dropna().unique().tolist()
    selected_akuns = st.multiselect(
        "Akun Kas",
        options=akun_opts,
        default=[a for a in akun_opts if a in active_akuns] or akun_opts,
        help="Bank BCA tidak memiliki transaksi pada data Januari 2026.",
    )

    st.divider()
    st.caption("SIMULASI & AMBANG")
    target_monthly = st.number_input(
        "Target Pendapatan / Bulan (Rp)",
        min_value=1_000_000, max_value=200_000_000, value=target_default, step=500_000,
        help="Nilai awal dari Tabel Fakta Target (ilustratif, belum divalidasi owner).",
    )
    reclassify_k133 = st.toggle(
        "Simulasi K133 sebagai bagi hasil",
        value=False,
        help="Default OFF sesuai Lap Keu (selisih Rp0). Aktifkan untuk melihat dampak jika PENGELOLA 8% dikeluarkan dari Biaya Operasional.",
    )
    th_biaya = st.slider("Batas Rasio Biaya (%)", 30, 90, 60, 5) / 100.0
    th_hpp = st.slider("Batas Rasio HPP (%)", 10, 50, 25, 5) / 100.0
    th_margin = st.slider("Target Margin Surplus (%)", 10, 60, 35, 5) / 100.0

    st.divider()
    st.markdown(
        f'<div style="font-size:0.72rem;color:{TEXT_SIDEBAR_CAPTION};line-height:1.5;">'
        f'<b>Sumber:</b> {esc(source_label)}<br>'
        f'<b>Baris fakta:</b> {len(dm_raw)} tx · {total_days_all} hari<br>'
        f'<b>Mode K133:</b> {"Simulasi non-op" if reclassify_k133 else "Sesuai Lap Keu"}'
        f'</div>',
        unsafe_allow_html=True,
    )

if not selected_weeks or not selected_akuns:
    st.info("Pilih minimal satu Minggu dan satu Akun Kas pada panel kiri.")
    st.stop()

dm_mode = apply_k133_mode(dm_raw, reclassify_k133)
dw_filt = dim_waktu[dim_waktu["Minggu Ke"].isin(selected_weeks)].copy()
dm_filt = dm_mode[dm_mode["Minggu Ke"].isin(selected_weeks) & dm_mode["Nama Akun"].isin(selected_akuns)].copy()

if dm_filt.empty:
    st.info("Tidak ada transaksi pada kombinasi filter yang dipilih.")
    st.stop()

selected_days = int(dw_filt["Tanggal"].nunique())
target_eff = float(target_monthly) * (selected_days / total_days_all) if total_days_all > 0 else float(target_monthly)
is_full = selected_days == total_days_all

kpi = compute_kpis(dm_filt)
kpi_ref = compute_kpis(dm_raw)
weekly_df = compute_weekly(dm_filt, dw_filt)
daily_df = compute_daily(dm_filt, dw_filt)

rekon_diff = 0.0
if ref_values:
    rekon_diff = sum(
        abs(kpi_ref[k] - ref_values.get(lbl, kpi_ref[k]))
        for lbl, k in [
            ("Total Pendapatan", "pendapatan"),
            ("Total Biaya Operasional", "biaya_op"),
            ("Profit (Loss) Operasional", "surplus_op"),
            ("Net Profit (Loss)", "net_profit"),
        ]
    )
integrity_ok = (
    integrity["unmatched_waktu"] == 0
    and integrity["unmatched_klasifikasi"] == 0
    and integrity["unmatched_akun"] == 0
    and integrity["dup_kas_id"] == 0
    and integrity["net_diff"] == 0
    and rekon_diff == 0
)

# ==============================================================================
# 5. HEADER TOOLBAR
# ==============================================================================
pill_cls = "pill-ok" if (integrity_ok and not reclassify_k133) else "pill-warn"
pill_dot = MONEY if (integrity_ok and not reclassify_k133) else WARN
pill_txt = "Tervalidasi · Selisih Rp0" if (integrity_ok and not reclassify_k133) else ("Mode simulasi K133" if reclassify_k133 else "Cek rekonsiliasi")
range_txt = fmt_range(dw_filt["Tanggal"].min(), dw_filt["Tanggal"].max())

st.markdown(
    f'<div class="topbar">'
    f'<div>'
    f'<h1 class="topbar-title">Kinerja Pendapatan &amp; Biaya — Han&#39;s Laundry</h1>'
    f'<p class="topbar-sub">Target, pengendalian HPP, dan surplus operasional</p>'
    f'</div>'
    f'<div class="pill-group">'
    f'<span class="pill">{esc(range_txt)} · {selected_days}h</span>'
    f'<span class="pill">Target ilustratif</span>'
    f'<span class="pill {pill_cls}"><span class="dot" style="background:{pill_dot};"></span>{esc(pill_txt)}</span>'
    f'</div>'
    f'</div>',
    unsafe_allow_html=True,
)

tab_overview, tab_rev, tab_cost = st.tabs([
    "Ringkasan",
    "Pendapatan",
    "Biaya & HPP",
])

# ==============================================================================
# TAB 1 — RINGKASAN
# ==============================================================================
with tab_overview:
    pencapaian = (kpi["pendapatan"] / target_eff) if target_eff > 0 else 0.0
    gap_target = kpi["pendapatan"] - target_eff
    t_kind = "ok" if pencapaian >= 1.0 else "warn"
    t_col = MONEY if pencapaian >= 1.0 else WARN

    rb = kpi["rasio_biaya"] or 0.0
    b_kind = "ok" if rb <= th_biaya else ("warn" if rb <= 0.70 else "bad")
    b_col = MONEY if b_kind == "ok" else (WARN if b_kind == "warn" else BAD)
    b_diff = (kpi["pendapatan"] * th_biaya) - kpi["biaya_op"]

    rh = kpi["rasio_hpp"] or 0.0
    porsi_hpp = kpi["porsi_hpp_biaya"] or 0.0
    h_warn = (rh > th_hpp) or (porsi_hpp > 0.40)
    h_kind = "warn" if h_warn else "ok"
    h_col = WARN if h_warn else ACCENT
    h_diff = (kpi["pendapatan"] * th_hpp) - kpi["hpp"]

    ms = kpi["margin_surplus"] or 0.0
    s_kind = "ok" if ms >= th_margin else ("warn" if kpi["surplus_op"] >= 0 else "bad")
    s_col = MONEY if s_kind == "ok" else (WARN if s_kind == "warn" else BAD)
    ms_gap = f"{(ms - th_margin) * 100.0:+.1f} pp".replace(".", ",") + " vs target"

    c1, c2, c3, c4 = st.columns(4, gap="small")
    c1.markdown(render_kpi_bullet(
        "Pendapatan", fmt_rp(kpi["pendapatan"]), fmt_pct(pencapaian), t_kind,
        pencapaian * 100.0, 100.0 / max(1.04, pencapaian) if pencapaian > 1.0 else 96.0, t_col,
        f'{"Target bulan" if is_full else f"Prorata {selected_days}h"} {fmt_rp_compact(target_eff)}',
        ("lebih " if gap_target >= 0 else "kurang ") + fmt_rp(abs(gap_target)),
    ), unsafe_allow_html=True)
    c2.markdown(render_kpi_bullet(
        "Biaya Operasional", fmt_rp(kpi["biaya_op"]), fmt_pct(rb), b_kind,
        min(100.0, rb * 100.0), th_biaya * 100.0, b_col,
        f"Batas ≤ {int(th_biaya * 100)}%",
        f"sisa {fmt_rp(b_diff)}" if b_diff >= 0 else f"lewat {fmt_rp(abs(b_diff))}",
    ), unsafe_allow_html=True)
    h_scale = max(th_hpp * 1.4, rh, 0.01)
    c3.markdown(render_kpi_bullet(
        "HPP (Bahan & Energi)", fmt_rp(kpi["hpp"]), fmt_pct(rh), h_kind,
        min(100.0, (rh / h_scale) * 100.0), (th_hpp / h_scale) * 100.0, h_col,
        f"Batas ≤ {int(th_hpp * 100)}% · {fmt_pct(porsi_hpp)} biaya",
        f"sisa {fmt_rp(h_diff)}" if h_diff >= 0 else f"lewat {fmt_rp(abs(h_diff))}",
    ), unsafe_allow_html=True)
    c4.markdown(render_kpi_bullet(
        "Surplus Operasional", fmt_rp(kpi["surplus_op"]), fmt_pct(ms), s_kind,
        max(0.0, min(100.0, ms * 100.0)), th_margin * 100.0, s_col,
        f"Net {fmt_rp_compact(kpi['net_profit'])}", ms_gap,
    ), unsafe_allow_html=True)

    st.markdown('<div style="height:0.7rem;"></div>', unsafe_allow_html=True)

    col_main, col_attn = st.columns([2.05, 1.0], gap="medium")
    with col_main:
        with st.container(border=True):
            daily_target = target_monthly / total_days_all if total_days_all > 0 else 0
            avg_daily = float(daily_df["Pendapatan"].mean())
            st.markdown(
                f'<div class="panel-head">'
                f'<span class="panel-title">Pendapatan Harian</span>'
                f'<span class="panel-meta">Rata-rata {fmt_rp(avg_daily)} · Target/hari {fmt_rp(daily_target)}</span>'
                f'</div>',
                unsafe_allow_html=True,
            )
            p_max = float(daily_df["Pendapatan"].max())
            bar_cols = [
                ACCENT if (row["Pendapatan"] == p_max and p_max > 0)
                else (ACCENT_MID if row["Hari"] in ("Sabtu", "Minggu") else ACCENT_SOFT)
                for _, row in daily_df.iterrows()
            ]
            fig_d = go.Figure()
            fig_d.add_bar(
                x=daily_df["Tanggal"],
                y=daily_df["Pendapatan"],
                marker_color=bar_cols,
                marker_line_width=0,
                customdata=list(zip(daily_df["Tanggal_Label"], daily_df["Hari"], daily_df["Biaya_Op"], daily_df["Net_Op"])),
                hovertemplate="<b>%{customdata[0]} (%{customdata[1]})</b><br>Pendapatan: Rp%{y:,.0f}<br>Biaya Op: Rp%{customdata[2]:,.0f}<br>Net Op: Rp%{customdata[3]:,.0f}<extra></extra>",
            )
            fig_d.add_scatter(
                x=daily_df["Tanggal"],
                y=[daily_target] * len(daily_df),
                mode="lines",
                line=dict(color=TEXT_MUTED, width=1.4, dash="dash"),
                hovertemplate="Target/hari: Rp%{y:,.0f}<extra></extra>",
            )
            ymd = max(p_max, daily_target) * 1.12
            tvd, tld = make_rp_ticks(ymd, 4)
            fig_d.update_yaxes(tickvals=tvd, ticktext=tld, range=[0, ymd])
            fig_d.update_xaxes(tickformat="%d", dtick=86400000 * (2 if selected_days > 14 else 1))
            st.plotly_chart(style_plotly(fig_d, height=265), use_container_width=True, config={"displayModeBar": False})

    with col_attn:
        attn: List[Dict[str, str]] = []
        if pencapaian < 1.0:
            attn.append({"title": "Target pendapatan belum tercapai", "meta": f"{fmt_pct(pencapaian)} · kurang {fmt_rp(abs(gap_target))}", "badge": "Perlu aksi", "kind": "warn"})
        if porsi_hpp > 0.40:
            attn.append({"title": "HPP dominan > 40% biaya", "meta": f"{fmt_rp(kpi['hpp'])} · {fmt_pct(porsi_hpp)} biaya op", "badge": "Dominan", "kind": "warn"})
        for _, wr in weekly_df.iterrows():
            if wr["Surplus_Op"] < 0:
                attn.append({"title": f"{wr['Minggu']} defisit operasional", "meta": f"{wr['Status_Minggu']} · {fmt_rp(wr['Surplus_Op'])}", "badge": "Defisit", "kind": "bad"})
            elif wr["Rasio_HPP"] is not None and wr["Rasio_HPP"] > th_hpp and wr["Lengkap"]:
                attn.append({"title": f"{wr['Minggu']} HPP > {int(th_hpp * 100)}%", "meta": f"{wr['Rentang']} · {fmt_pct(wr['Rasio_HPP'])}", "badge": "HPP tinggi", "kind": "warn"})
            elif wr["Rasio_Biaya"] is not None and wr["Rasio_Biaya"] > 0.70 and wr["Lengkap"]:
                attn.append({"title": f"{wr['Minggu']} rasio biaya > 70%", "meta": f"{wr['Rentang']} · {fmt_pct(wr['Rasio_Biaya'])}", "badge": "Biaya tinggi", "kind": "bad"})
        k133 = dm_filt[dm_filt["Keterangan"].str.contains("PENGELOLA", case=False, na=False)]
        if not k133.empty:
            attn.append({
                "title": "K133 · PENGELOLA 8%",
                "meta": f"{fmt_rp(k133['Nominal_Keluar'].sum())} · Temporary",
                "badge": "Simulasi non-op" if reclassify_k133 else "Cek owner",
                "kind": "info" if reclassify_k133 else "warn",
            })
        ll = dm_filt[dm_filt["Nama Klasifikasi"] == "Penjualan Lain-Lain"]
        if not ll.empty:
            attn.append({"title": "Penjualan Lain-Lain ('KAS')", "meta": f"{fmt_rp(ll['Nominal_Masuk'].sum())} · {len(ll)} tx", "badge": "Rincian minim", "kind": "neutral"})

        st.markdown(
            f'<div class="card">'
            f'<div class="panel-head"><span class="panel-title">Perlu Perhatian</span>'
            f'<span class="panel-meta">{len(attn)} temuan</span></div>'
            f'{render_attention_list(attn[:6])}'
            f'</div>',
            unsafe_allow_html=True,
        )

    col_b1, col_b2 = st.columns([1.22, 1.0], gap="medium")
    with col_b1:
        cat_agg = (
            dm_filt[dm_filt["Kelompok"] == "Biaya"]
            .groupby("Kategori", as_index=False)
            .agg(Nominal=("Nominal_Keluar", "sum"), Tx=("Kas_ID", "count"))
            .sort_values("Nominal", ascending=False)
        )
        tot_b = float(cat_agg["Nominal"].sum())
        cat_rows = [
            {
                "label": r["Kategori"],
                "value": f"{fmt_rp(r['Nominal'])} · {fmt_pct(r['Nominal'] / tot_b if tot_b > 0 else 0)}",
                "sub": f"{int(r['Tx'])} tx",
                "pct_bar": (r["Nominal"] / tot_b * 100.0) if tot_b > 0 else 0.0,
                "color": WARN if (tot_b > 0 and r["Nominal"] / tot_b > 0.40) else NEUTRAL_BAR,
                "chip_text": "Dominan" if (tot_b > 0 and r["Nominal"] / tot_b > 0.40) else "",
                "chip_kind": "warn",
            }
            for _, r in cat_agg.iterrows()
        ]
        st.markdown(
            f'<div class="card">'
            f'<div class="panel-head"><span class="panel-title">Komposisi Biaya Operasional</span>'
            f'<span class="panel-meta">Total {fmt_rp(tot_b)}</span></div>'
            f'{render_share_rows(cat_rows)}'
            f'</div>',
            unsafe_allow_html=True,
        )

    with col_b2:
        rev_master = ["Penjualan Coin", "Penjualan Lain-Lain", "Penjualan Setrika"]
        rev_grp = dm_filt[dm_filt["Kategori"] == "Pendapatan"].groupby("Nama Klasifikasi")["Nominal_Masuk"].sum().to_dict()
        rev_tx = dm_filt[dm_filt["Kategori"] == "Pendapatan"].groupby("Nama Klasifikasi")["Kas_ID"].count().to_dict()
        tot_p = kpi["pendapatan"]
        rev_rows = [
            {
                "label": name,
                "value": f"{fmt_rp(rev_grp.get(name, 0))} · {fmt_pct(rev_grp.get(name, 0) / tot_p if tot_p > 0 else 0)}" if rev_grp.get(name, 0) > 0 else "Rp0 · 0%",
                "sub": f"{int(rev_tx.get(name, 0))} tx",
                "pct_bar": (rev_grp.get(name, 0) / tot_p * 100.0) if tot_p > 0 else 0.0,
                "color": ACCENT if name == "Penjualan Coin" else (ACCENT_MID if rev_grp.get(name, 0) > 0 else GREY_BAR),
            }
            for name in rev_master
        ]
        akun_grp = dm_filt.groupby("Nama Akun")["Nominal_Masuk"].sum().to_dict()
        akun_cards = "".join(
            f'<div class="mini-stat">'
            f'<div class="mini-stat-label">{esc(a)}</div>'
            f'<div class="mini-stat-val">{esc(fmt_rp_compact(akun_grp.get(a, 0)))}</div>'
            f'<div class="attn-meta">{esc(fmt_pct(akun_grp.get(a, 0) / tot_p if tot_p > 0 else 0))} masuk</div>'
            f'</div>'
            for a in akun_opts
        )
        st.markdown(
            f'<div class="card">'
            f'<div class="panel-head"><span class="panel-title">Sumber Pendapatan &amp; Akun Kas</span>'
            f'<span class="panel-meta">Total {fmt_rp(tot_p)}</span></div>'
            f'{render_share_rows(rev_rows)}'
            f'<div style="height:0.65rem;"></div>'
            f'<div class="mini-grid">{akun_cards}</div>'
            f'</div>',
            unsafe_allow_html=True,
        )


# ==============================================================================
# TAB 2 — PENDAPATAN & MINGGUAN
# ==============================================================================
with tab_rev:
    comp_wk = weekly_df[weekly_df["Lengkap"]]
    avg_comp = float(comp_wk["Pendapatan"].mean()) if not comp_wk.empty else None
    dow = daily_df.groupby("Hari", as_index=False).agg(Rata=("Pendapatan", "mean"), Total=("Pendapatan", "sum"), N=("Tanggal", "count"))
    dow["Hari"] = pd.Categorical(dow["Hari"], categories=DAY_ORDER, ordered=True)
    dow = dow.sort_values("Hari")
    peak_d = dow.loc[dow["Rata"].idxmax()] if not dow.empty else None
    low_d = dow.loc[dow["Rata"].idxmin()] if not dow.empty else None

    r1, r2, r3, r4 = st.columns(4, gap="small")
    r1.markdown(f'<div class="kpi-card"><div class="kpi-label">Rata-rata Harian</div><div class="kpi-value">{fmt_rp(daily_df["Pendapatan"].mean())}</div><div class="kpi-foot"><span>Median {fmt_rp_compact(daily_df["Pendapatan"].median())}</span><span>{selected_days}h</span></div></div>', unsafe_allow_html=True)
    r2.markdown(f'<div class="kpi-card"><div class="kpi-label">Rata-rata Minggu Lengkap</div><div class="kpi-value">{fmt_rp(avg_comp)}</div><div class="kpi-foot"><span>Basis W2–W4</span><span>{len(comp_wk)} mgg</span></div></div>', unsafe_allow_html=True)
    r3.markdown(f'<div class="kpi-card"><div class="kpi-label">Hari Tertinggi</div><div class="kpi-value">{esc(peak_d["Hari"]) if peak_d is not None else "—"}</div><div class="kpi-foot"><span>{fmt_rp(peak_d["Rata"]) if peak_d is not None else "—"}</span><span>{int(peak_d["N"]) if peak_d is not None else 0}x</span></div></div>', unsafe_allow_html=True)
    r4.markdown(f'<div class="kpi-card"><div class="kpi-label">Hari Terendah</div><div class="kpi-value">{esc(low_d["Hari"]) if low_d is not None else "—"}</div><div class="kpi-foot"><span>{fmt_rp(low_d["Rata"]) if low_d is not None else "—"}</span><span>{int(low_d["N"]) if low_d is not None else 0}x</span></div></div>', unsafe_allow_html=True)

    st.markdown('<div style="height:0.7rem;"></div>', unsafe_allow_html=True)
    cv1, cv2 = st.columns([1.2, 1.0], gap="medium")
    with cv1:
        with st.container(border=True):
            st.markdown(
                '<div class="panel-head"><span class="panel-title">Pendapatan vs Biaya per Minggu</span>'
                '<span class="panel-meta">Abu-abu biru = minggu parsial</span></div>',
                unsafe_allow_html=True,
            )
            fig_w = go.Figure()
            fig_w.add_bar(
                x=weekly_df["Minggu"], y=weekly_df["Pendapatan"], name="Pendapatan",
                marker_color=[ACCENT if ok else GREY_BAR for ok in weekly_df["Lengkap"]],
                customdata=list(zip(weekly_df["Rentang"], weekly_df["Status_Minggu"], weekly_df["Surplus_Op"])),
                hovertemplate="<b>%{x} · %{customdata[0]}</b> (%{customdata[1]})<br>Pendapatan: Rp%{y:,.0f}<br>Surplus Op: Rp%{customdata[2]:,.0f}<extra></extra>",
            )
            fig_w.add_bar(
                x=weekly_df["Minggu"], y=weekly_df["Biaya_Op"], name="Biaya Op",
                marker_color=[WARN if r["Surplus_Op"] < 0 else BAR_SLATE for _, r in weekly_df.iterrows()],
                hovertemplate="<b>%{x}</b><br>Biaya Op: Rp%{y:,.0f}<extra></extra>",
            )
            ymw = max(float(weekly_df["Pendapatan"].max()), float(weekly_df["Biaya_Op"].max())) * 1.15
            tv, tl = make_rp_ticks(ymw, 4)
            fig_w.update_yaxes(tickvals=tv, ticktext=tl, range=[0, ymw])
            fig_w.update_layout(barmode="group")
            st.plotly_chart(style_plotly(fig_w, height=270, show_legend=True), use_container_width=True, config={"displayModeBar": False})

    with cv2:
        with st.container(border=True):
            st.markdown(
                '<div class="panel-head"><span class="panel-title">Pola Rata-rata per Hari</span>'
                '<span class="panel-meta">Biru = tertinggi · Amber = terendah</span></div>',
                unsafe_allow_html=True,
            )
            dmax, dmin = float(dow["Rata"].max()), float(dow["Rata"].min())
            fig_dow = go.Figure(go.Bar(
                x=dow["Hari"], y=dow["Rata"],
                marker_color=[ACCENT if v == dmax else (WARN if v == dmin else ACCENT_SOFT) for v in dow["Rata"]],
                customdata=list(zip(dow["N"], dow["Total"])),
                hovertemplate="<b>%{x}</b> (%{customdata[0]} hari)<br>Rata-rata: Rp%{y:,.0f}<br>Total: Rp%{customdata[1]:,.0f}<extra></extra>",
            ))
            tv2, tl2 = make_rp_ticks(dmax * 1.15, 4)
            fig_dow.update_yaxes(tickvals=tv2, ticktext=tl2, range=[0, dmax * 1.15])
            st.plotly_chart(style_plotly(fig_dow, height=270), use_container_width=True, config={"displayModeBar": False})

    wk_disp = weekly_df[["Minggu", "Rentang", "Status_Minggu", "Pendapatan", "Biaya_Op", "HPP", "Surplus_Op", "Rasio_Biaya", "Rasio_HPP", "Margin", "WoW"]].copy()
    for col in ["Pendapatan", "Biaya_Op", "HPP", "Surplus_Op"]:
        wk_disp[col] = wk_disp[col].apply(fmt_rp)
    for col in ["Rasio_Biaya", "Rasio_HPP", "Margin"]:
        wk_disp[col] = wk_disp[col].apply(fmt_pct)
    wk_disp["WoW"] = wk_disp["WoW"].apply(lambda v: fmt_pct(v, show_sign=True) if pd.notna(v) else "—")
    wk_disp.columns = ["Minggu", "Rentang", "Status", "Pendapatan", "Biaya Op", "HPP", "Surplus Op", "Rasio Biaya", "Rasio HPP", "Margin", "WoW"]
    st.dataframe(wk_disp, use_container_width=True, hide_index=True)


# ==============================================================================
# TAB 3 — BIAYA & HPP
# ==============================================================================
with tab_cost:
    biaya_only = dm_filt[dm_filt["Kelompok"] == "Biaya"].copy()
    hpp_only = biaya_only[biaya_only["Kategori"] == "HPP"].copy()

    cb1, cb2 = st.columns([1.0, 1.08], gap="medium")
    with cb1:
        hpp_grp = hpp_only.groupby("Nama Klasifikasi", as_index=False).agg(Nominal=("Nominal_Keluar", "sum"), Tx=("Kas_ID", "count")).sort_values("Nominal", ascending=False)
        hpp_tot = float(hpp_grp["Nominal"].sum())
        hpp_rows = [
            {
                "label": r["Nama Klasifikasi"],
                "value": f"{fmt_rp(r['Nominal'])} · {fmt_pct(r['Nominal'] / hpp_tot if hpp_tot > 0 else 0)}",
                "sub": f"{int(r['Tx'])} tx",
                "pct_bar": (r["Nominal"] / hpp_tot * 100.0) if hpp_tot > 0 else 0.0,
                "color": WARN if (hpp_tot > 0 and r["Nominal"] / hpp_tot >= 0.35) else ACCENT,
                "chip_text": "Terbesar" if (hpp_tot > 0 and r["Nominal"] / hpp_tot >= 0.35) else "",
                "chip_kind": "warn",
            }
            for _, r in hpp_grp.iterrows()
        ]
        st.markdown(
            f'<div class="card"><div class="panel-head"><span class="panel-title">Rincian HPP (Bahan &amp; Energi)</span>'
            f'<span class="panel-meta">Total {fmt_rp(hpp_tot)} · {fmt_pct(kpi["rasio_hpp"])} omset</span></div>'
            f'{render_share_rows(hpp_rows)}</div>',
            unsafe_allow_html=True,
        )

    with cb2:
        sel_cat = st.selectbox("Telusuri kategori biaya", ["Semua Kategori"] + sorted(biaya_only["Kategori"].dropna().unique().tolist()))
        sub_b = biaya_only if sel_cat == "Semua Kategori" else biaya_only[biaya_only["Kategori"] == sel_cat]
        top_k = sub_b.groupby(["Nama Klasifikasi", "Kategori"], as_index=False).agg(Nominal=("Nominal_Keluar", "sum"), Tx=("Kas_ID", "count")).sort_values("Nominal", ascending=False).head(10)
        with st.container(border=True):
            st.markdown(
                f'<div class="panel-head"><span class="panel-title">Top Klasifikasi Biaya</span>'
                f'<span class="panel-meta">{esc(sel_cat)} · {fmt_rp(sub_b["Nominal_Keluar"].sum())}</span></div>',
                unsafe_allow_html=True,
            )
            fig_bk = go.Figure(go.Bar(
                y=top_k["Nama Klasifikasi"][::-1],
                x=top_k["Nominal"][::-1],
                orientation="h",
                marker_color=[WARN if k == "HPP" else BAR_SLATE for k in top_k["Kategori"][::-1]],
                customdata=list(zip(top_k["Kategori"][::-1], top_k["Tx"][::-1])),
                hovertemplate="<b>%{y}</b> (%{customdata[0]})<br>Total: Rp%{x:,.0f}<br>Frekuensi: %{customdata[1]} tx<extra></extra>",
            ))
            xmb = float(top_k["Nominal"].max()) * 1.18 if not top_k.empty else 1.0
            tvb, tlb = make_rp_ticks(xmb, 4)
            fig_bk.update_xaxes(tickvals=tvb, ticktext=tlb, range=[0, xmb], showgrid=True, gridcolor=GRID_COLOR)
            fig_bk.update_yaxes(showgrid=False)
            st.plotly_chart(style_plotly(fig_bk, height=275), use_container_width=True, config={"displayModeBar": False})

    if len(biaya_only) >= 4:
        q1, q3 = float(biaya_only["Nominal_Keluar"].quantile(0.25)), float(biaya_only["Nominal_Keluar"].quantile(0.75))
        iqr_up = q3 + 1.5 * (q3 - q1)
        out_df = biaya_only[biaya_only["Nominal_Keluar"] > iqr_up].sort_values("Nominal_Keluar", ascending=False)
        st.markdown(
            f'<div class="panel-head"><span class="panel-title">Transaksi Biaya Ekstrem (IQR)</span>'
            f'<span class="panel-meta">Batas atas {fmt_rp(iqr_up)} · {len(out_df)} tx</span></div>',
            unsafe_allow_html=True,
        )
        if not out_df.empty:
            od = out_df[["Kas_ID", "Tanggal_Label", "Kategori", "Nama Klasifikasi", "Keterangan", "Nominal_Keluar"]].copy()
            od["Nominal_Keluar"] = od["Nominal_Keluar"].apply(fmt_rp)
            od.columns = ["Kas ID", "Tanggal", "Kategori", "Klasifikasi", "Keterangan", "Nominal"]
            st.dataframe(od, use_container_width=True, hide_index=True)
