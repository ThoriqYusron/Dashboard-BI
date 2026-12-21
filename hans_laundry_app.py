"""
Dashboard Business Intelligence - Han's Laundry
Membaca langsung file 'Data Warehouse Laundry Hans.xlsx' tanpa modifikasi.
Arsitektur data: Fact Constellation (Tabel Fakta Kas & Tabel Fakta Target).
"""

from pathlib import Path
from typing import Dict, Tuple

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# ==============================================================================
# KONFIGURASI HALAMAN & GAYA VISUAL
# ==============================================================================
st.set_page_config(
    page_title="BI Dashboard | Han's Laundry",
    page_icon="🧺",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Palet warna kalem dan konsisten
NAVY = "#1E3A5F"
TEAL = "#0F766E"
TEAL_SOFT = "#5EEAD4"
ROSE = "#BE123C"
AMBER = "#B45309"
SLATE = "#64748B"
SLATE_LIGHT = "#CBD5E1"
BG_CANVAS = "#F8FAFC"
BORDER_COLOR = "#E2E8F0"

KATEGORI_COLORS = {
    "HPP": "#BE123C",
    "SDM": "#1E3A5F",
    "Rumah Tangga": "#B45309",
    "Marketing": "#0F766E",
    "Fixed Cost/ Overhead": "#64748B",
    "Non Operasional": "#94A3B8",
    "Pendapatan": "#0F766E",
}

DAY_ORDER = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Minggu"]
MONTH_ID = {
    1: "Januari", 2: "Februari", 3: "Maret", 4: "April",
    5: "Mei", 6: "Juni", 7: "Juli", 8: "Agustus",
    9: "September", 10: "Oktober", 11: "November", 12: "Desember",
}
MONTH_SHORT_ID = {
    1: "Jan", 2: "Feb", 3: "Mar", 4: "Apr", 5: "Mei", 6: "Jun",
    7: "Jul", 8: "Agu", 9: "Sep", 10: "Okt", 11: "Nov", 12: "Des",
}

st.markdown(
    f"""
    <style>
        .stApp {{
            background-color: {BG_CANVAS};
            font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif;
            color: #0F172A;
        }}
        .block-container {{
            padding-top: 1.5rem;
            padding-bottom: 2.5rem;
            max-width: 1280px;
        }}
        .app-header {{
            background: #FFFFFF;
            border: 1px solid {BORDER_COLOR};
            border-left: 5px solid {NAVY};
            border-radius: 10px;
            padding: 1.15rem 1.4rem;
            margin-bottom: 1.1rem;
        }}
        .app-header h1 {{
            margin: 0;
            font-size: 1.55rem;
            font-weight: 700;
            color: {NAVY};
            letter-spacing: -0.01em;
        }}
        .app-header p {{
            margin: 0.25rem 0 0 0;
            font-size: 0.9rem;
            color: {SLATE};
        }}
        .kpi-card {{
            background: #FFFFFF;
            border: 1px solid {BORDER_COLOR};
            border-radius: 10px;
            padding: 0.95rem 1.1rem;
            height: 100%;
        }}
        .kpi-label {{
            font-size: 0.78rem;
            font-weight: 600;
            color: {SLATE};
            text-transform: uppercase;
            letter-spacing: 0.03em;
            margin-bottom: 0.3rem;
        }}
        .kpi-value {{
            font-size: 1.38rem;
            font-weight: 700;
            color: {NAVY};
            line-height: 1.25;
        }}
        .kpi-sub {{
            font-size: 0.78rem;
            color: {SLATE};
            margin-top: 0.35rem;
        }}
        .badge-ok {{
            display: inline-block;
            padding: 2px 8px;
            border-radius: 999px;
            font-size: 0.72rem;
            font-weight: 600;
            background: #CCFBF1;
            color: #115E59;
        }}
        .badge-warn {{
            display: inline-block;
            padding: 2px 8px;
            border-radius: 999px;
            font-size: 0.72rem;
            font-weight: 600;
            background: #FEF3C7;
            color: #92400E;
        }}
        .badge-alert {{
            display: inline-block;
            padding: 2px 8px;
            border-radius: 999px;
            font-size: 0.72rem;
            font-weight: 600;
            background: #FFE4E6;
            color: #9F1239;
        }}
        .badge-neutral {{
            display: inline-block;
            padding: 2px 8px;
            border-radius: 999px;
            font-size: 0.72rem;
            font-weight: 600;
            background: #F1F5F9;
            color: #475569;
        }}
        .note-box {{
            background: #FFFFFF;
            border: 1px solid {BORDER_COLOR};
            border-left: 4px solid {AMBER};
            border-radius: 8px;
            padding: 0.85rem 1rem;
            font-size: 0.86rem;
            color: #334155;
            margin-top: 0.75rem;
            margin-bottom: 0.75rem;
        }}
        .section-title {{
            font-size: 1.02rem;
            font-weight: 700;
            color: {NAVY};
            margin: 0.8rem 0 0.45rem 0;
        }}
        div[data-testid="stTabs"] button {{
            font-weight: 600;
            font-size: 0.9rem;
        }}
    </style>
    """,
    unsafe_allow_html=True,
)


# ==============================================================================
# UTILITAS FORMAT INDONESIA (BEBAS MASALAH LOCALE)
# ==============================================================================
def fmt_rp(value: float, show_sign: bool = False) -> str:
    """Format angka ke Rupiah Indonesia, mis. Rp24.606.000."""
    if pd.isna(value):
        return "-"
    v = round(float(value))
    sign = ""
    if v < 0:
        sign = "-"
        v = abs(v)
    elif show_sign and v > 0:
        sign = "+"
    return f"{sign}Rp{v:,}".replace(",", ".")


def fmt_pct(value: float, decimals: int = 2, show_sign: bool = False) -> str:
    """Format rasio desimal (mis. 0.4261) menjadi '42,61%'."""
    if value is None or pd.isna(value):
        return "-"
    pct = float(value) * 100
    sign = "+" if (show_sign and pct > 0) else ""
    return f"{sign}{pct:.{decimals}f}%".replace(".", ",")


def fmt_tgl(dt) -> str:
    """Format tanggal menjadi '31 Jan 2026'."""
    if pd.isna(dt):
        return "-"
    d = pd.to_datetime(dt)
    return f"{d.day:02d} {MONTH_SHORT_ID[d.month]} {d.year}"


def render_kpi_card(label: str, value: str, sub: str = "", badge_text: str = "", badge_type: str = "neutral"):
    badge_html = f'<span class="badge-{badge_type}">{badge_text}</span>' if badge_text else ""
    sub_html = f'<div class="kpi-sub">{badge_html} {sub}</div>' if (sub or badge_html) else ""
    st.markdown(
        f"""
        <div class="kpi-card">
            <div class="kpi-label">{label}</div>
            <div class="kpi-value">{value}</div>
            {sub_html}
        </div>
        """,
        unsafe_allow_html=True,
    )


def style_plotly_fig(fig: go.Figure, height: int = 360) -> go.Figure:
    fig.update_layout(
        height=height,
        margin=dict(l=18, r=18, t=42, b=28),
        paper_bgcolor="#FFFFFF",
        plot_bgcolor="#FFFFFF",
        font=dict(size=12, color="#1E293B"),
        title=dict(font=dict(size=14, color=NAVY), x=0.01),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1, title=None),
        hoverlabel=dict(bgcolor="#FFFFFF", font_size=12, bordercolor=BORDER_COLOR),
    )
    fig.update_xaxes(showgrid=False, linecolor=BORDER_COLOR)
    fig.update_yaxes(gridcolor="#F1F5F9", zerolinecolor=SLATE_LIGHT)
    return fig


# ==============================================================================
# PEMUATAN & PENGOLAHAN DATA (TANPA MODIFIKASI EXCEL)
# ==============================================================================
DEFAULT_FILENAME = "Data Warehouse Laundry Hans.xlsx"
REQUIRED_SHEETS = [
    "Dimensi Klasifikasi",
    "Dimensi Akun Kas",
    "Dimensi Waktu",
    "Tabel Fakta Kas",
    "Tabel Fakta Target",
]


def _clean_cols(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    return df


@st.cache_data(show_spinner=False)
def load_warehouse(file_source) -> Dict[str, object]:
    """Membaca tabel fakta dan dimensi langsung dari Data Warehouse Laundry Hans.xlsx."""
    xls = pd.ExcelFile(file_source, engine="openpyxl")
    missing = [s for s in REQUIRED_SHEETS if s not in xls.sheet_names]
    if missing:
        raise ValueError(f"Sheet wajib tidak ditemukan di file Excel: {', '.join(missing)}")

    dim_klas = _clean_cols(pd.read_excel(xls, sheet_name="Dimensi Klasifikasi"))
    dim_akun = _clean_cols(pd.read_excel(xls, sheet_name="Dimensi Akun Kas"))
    dim_waktu = _clean_cols(pd.read_excel(xls, sheet_name="Dimensi Waktu"))
    fakta_kas = _clean_cols(pd.read_excel(xls, sheet_name="Tabel Fakta Kas"))
    fakta_target = _clean_cols(pd.read_excel(xls, sheet_name="Tabel Fakta Target"))

    # Bersihkan baris kosong (jika ada baris template kosong di masa depan)
    fakta_kas = fakta_kas.dropna(subset=["Kas_ID"]).copy()
    dim_klas = dim_klas.dropna(subset=["ID_Klasifikasi"]).copy()
    dim_akun = dim_akun.dropna(subset=["ID_Akun"]).copy()
    dim_waktu = dim_waktu.dropna(subset=["ID_Waktu"]).copy()
    fakta_target = fakta_target.dropna(subset=["ID_Waktu"]).copy()

    # Pastikan tipe numerik & tanggal seragam
    for col in ["ID_Waktu", "ID_Klasifikasi", "ID_Akun", "Jumlah_Transaksi", "Nominal_Masuk", "Nominal_Keluar", "Nominal_Bersih"]:
        fakta_kas[col] = pd.to_numeric(fakta_kas[col], errors="coerce").fillna(0)
    fakta_kas["ID_Waktu"] = fakta_kas["ID_Waktu"].astype(int)
    fakta_kas["ID_Klasifikasi"] = fakta_kas["ID_Klasifikasi"].astype(int)
    fakta_kas["ID_Akun"] = fakta_kas["ID_Akun"].astype(int)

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

    # Join star schema in-memory (Data Mart Kas)
    dm = (
        fakta_kas
        .merge(dim_waktu, on="ID_Waktu", how="left")
        .merge(dim_klas, on="ID_Klasifikasi", how="left")
        .merge(dim_akun, on="ID_Akun", how="left")
    )
    dm["Tanggal_Label"] = dm["Tanggal"].apply(fmt_tgl)
    dm["Periode_YM"] = dm["Tanggal"].dt.to_period("M").astype(str)
    dm["Minggu_Label"] = dm["Minggu Ke"].apply(lambda w: f"Minggu {w}")

    # Cek integritas join
    integrity = {
        "unmatched_waktu": int(dm["Tanggal"].isna().sum()),
        "unmatched_klasifikasi": int(dm["Nama Klasifikasi"].isna().sum()),
        "unmatched_akun": int(dm["Nama Akun"].isna().sum()),
        "net_check_diff": float((dm["Nominal_Masuk"] - dm["Nominal_Keluar"] - dm["Nominal_Bersih"]).abs().sum()),
    }

    # Join Target dengan Dimensi Waktu
    target_df = fakta_target.merge(
        dim_waktu[["ID_Waktu", "Tanggal", "Bulan", "Nama Bulan", "Tahun"]],
        on="ID_Waktu",
        how="left",
    )
    target_df["Periode_YM"] = target_df["Tanggal"].dt.to_period("M").astype(str)

    # Baca nilai referensi rekonsiliasi jika sheet 'Tabel Pivot ' ada (hanya untuk pembanding audit)
    ref_values = {}
    for sh in xls.sheet_names:
        if sh.strip().lower() == "tabel pivot":
            raw_p = pd.read_excel(xls, sheet_name=sh, header=None)
            # Cari baris 'Rekonsiliasi dengan Lap Keu' secara dinamis
            matches = raw_p.index[raw_p.iloc[:, 0].astype(str).str.contains("Rekonsiliasi dengan Lap Keu", case=False, na=False)].tolist()
            if matches:
                start_idx = matches[0] + 2
                for idx in range(start_idx, len(raw_p)):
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
        "target_df": target_df,
        "integrity": integrity,
        "ref_values": ref_values,
        "sheet_count": len(xls.sheet_names),
    }


def compute_kpis(df: pd.DataFrame) -> Dict[str, float]:
    """Menghitung seluruh KPI secara dinamis dari tabel join Data Mart."""
    pend_df = df[df["Kategori"] == "Pendapatan"]
    biaya_df = df[df["Kelompok"] == "Biaya"]
    hpp_df = df[df["Kategori"] == "HPP"]
    nonop_biaya_df = df[df["Kelompok"] == "Biaya Non Operasional"]
    nonop_pend_df = df[df["Kelompok"] == "Pendapatan Non Operasional"]

    pendapatan = float((pend_df["Nominal_Masuk"] - pend_df["Nominal_Keluar"]).sum())
    biaya_op = float((biaya_df["Nominal_Keluar"] - biaya_df["Nominal_Masuk"]).sum())
    hpp = float((hpp_df["Nominal_Keluar"] - hpp_df["Nominal_Masuk"]).sum())
    biaya_nonop = float((nonop_biaya_df["Nominal_Keluar"] - nonop_biaya_df["Nominal_Masuk"]).sum())
    pend_nonop = float((nonop_pend_df["Nominal_Masuk"] - nonop_pend_df["Nominal_Keluar"]).sum())

    surplus_op = pendapatan - biaya_op
    net_profit = surplus_op + pend_nonop - biaya_nonop

    margin_surplus = (surplus_op / pendapatan) if pendapatan > 0 else None
    rasio_biaya = (biaya_op / pendapatan) if pendapatan > 0 else None
    rasio_hpp = (hpp / pendapatan) if pendapatan > 0 else None
    porsi_hpp_biaya = (hpp / biaya_op) if biaya_op > 0 else None

    return {
        "pendapatan": pendapatan,
        "biaya_op": biaya_op,
        "hpp": hpp,
        "biaya_nonop": biaya_nonop,
        "pend_nonop": pend_nonop,
        "surplus_op": surplus_op,
        "net_profit": net_profit,
        "margin_surplus": margin_surplus,
        "rasio_biaya": rasio_biaya,
        "rasio_hpp": rasio_hpp,
        "porsi_hpp_biaya": porsi_hpp_biaya,
        "jumlah_tx": int(len(df)),
        "jumlah_hari": int(df["Tanggal"].nunique()),
    }


def compute_weekly_table(dm_all: pd.DataFrame, dim_waktu: pd.DataFrame) -> pd.DataFrame:
    """Menghitung ringkasan mingguan + pertumbuhan & perbandingan rata-rata minggu lengkap."""
    week_meta = (
        dim_waktu
        .groupby(["Awal Minggu", "Minggu Ke", "Minggu Lengkap"], as_index=False)
        .agg(Hari_Dalam_Periode=("Tanggal", "nunique"), Tgl_Mulai=("Tanggal", "min"), Tgl_Akhir=("Tanggal", "max"))
        .sort_values("Awal Minggu")
        .reset_index(drop=True)
    )

    rows = []
    complete_revs = []

    for _, wm in week_meta.iterrows():
        wk_df = dm_all[
            (dm_all["Awal Minggu"] == wm["Awal Minggu"]) &
            (dm_all["Minggu Ke"] == wm["Minggu Ke"])
        ]
        k = compute_kpis(wk_df)
        is_complete = str(wm["Minggu Lengkap"]).strip().lower() == "ya"

        growth_prev = None
        pct_vs_avg = None
        status_rek = "-"

        if is_complete:
            if len(complete_revs) >= 1 and complete_revs[-1] != 0:
                growth_prev = (k["pendapatan"] - complete_revs[-1]) / complete_revs[-1]
            if len(complete_revs) >= 2:
                avg_prev = sum(complete_revs) / len(complete_revs)
                if avg_prev != 0:
                    pct_vs_avg = k["pendapatan"] / avg_prev
                    if pct_vs_avg >= 1.0:
                        status_rek = "Baik"
                    elif pct_vs_avg >= 0.7:
                        status_rek = "Waspada"
                    else:
                        status_rek = "Kurang"
            complete_revs.append(k["pendapatan"])

        rentang = f"{fmt_tgl(wm['Tgl_Mulai'])[:6]}–{fmt_tgl(wm['Tgl_Akhir'])}"
        rows.append({
            "Awal Minggu": wm["Awal Minggu"],
            "Minggu Ke": int(wm["Minggu Ke"]),
            "Rentang Tanggal": rentang,
            "Minggu Lengkap": "Ya" if is_complete else "Tidak",
            "Jumlah Hari": int(wm["Hari_Dalam_Periode"]),
            "Pendapatan": k["pendapatan"],
            "Biaya Operasional": k["biaya_op"],
            "Surplus Operasional": k["surplus_op"],
            "Pertumbuhan Mingguan": growth_prev,
            "% vs Rata-rata Sebelumnya": pct_vs_avg,
            "Status Rekomendasi": status_rek,
        })

    return pd.DataFrame(rows)


def compute_category_breakdown(df: pd.DataFrame) -> pd.DataFrame:
    biaya = df[df["Kelompok"] == "Biaya"].copy()
    if biaya.empty:
        return pd.DataFrame(columns=["Kategori", "Transaksi", "Total Biaya", "% Pendapatan", "% Biaya Op", "Status"])
    biaya["Biaya_Net"] = biaya["Nominal_Keluar"] - biaya["Nominal_Masuk"]
    grp = (
        biaya.groupby("Kategori", as_index=False)
        .agg(Transaksi=("Kas_ID", "count"), Total_Biaya=("Biaya_Net", "sum"))
        .sort_values("Total_Biaya", ascending=False)
    )
    tot_biaya = grp["Total_Biaya"].sum()
    pend = compute_kpis(df)["pendapatan"]
    grp["% Pendapatan"] = grp["Total_Biaya"] / pend if pend > 0 else 0.0
    grp["% Biaya Op"] = grp["Total_Biaya"] / tot_biaya if tot_biaya > 0 else 0.0
    grp["Status"] = grp["% Biaya Op"].apply(lambda x: "Dominan" if x > 0.40 else "Normal")
    return grp.rename(columns={"Total_Biaya": "Total Biaya"})


def evaluate_rules(kpis: Dict[str, float], target_val: float, weekly_df: pd.DataFrame, cat_df: pd.DataFrame) -> pd.DataFrame:
    """Evaluasi otomatis seluruh aturan keputusan dari sheet Kebutuhan BI."""
    rules = []

    # 1. Pencapaian Target Pendapatan
    if target_val > 0:
        ach = kpis["pendapatan"] / target_val
        if ach >= 1.0:
            rules.append(("Pencapaian Target Pendapatan", fmt_pct(ach), "Tercapai", "ok", "Pertahankan strategi penjualan."))
        else:
            rules.append((
                "Pencapaian Target Pendapatan",
                f"{fmt_pct(ach)} (kurang {fmt_rp(target_val - kpis['pendapatan'])})",
                "Tidak tercapai",
                "warn",
                "Evaluasi strategi penjualan dan promosi. Catatan: target Rp25 jt bersifat ilustratif.",
            ))

    # 2. Pertumbuhan Pendapatan Mingguan terakhir (minggu lengkap)
    comp_growth = weekly_df.dropna(subset=["Pertumbuhan Mingguan"])
    if not comp_growth.empty:
        last_g = comp_growth.iloc[-1]
        gv = last_g["Pertumbuhan Mingguan"]
        if gv >= 0:
            rules.append((
                f"Pertumbuhan Mingguan (M{int(last_g['Minggu Ke'])})",
                fmt_pct(gv, show_sign=True),
                "Stabil/naik",
                "ok",
                "Pertahankan strategi yang berjalan.",
            ))
        else:
            rules.append((
                f"Pertumbuhan Mingguan (M{int(last_g['Minggu Ke'])})",
                fmt_pct(gv, show_sign=True),
                "Penurunan",
                "alert",
                "Evaluasi penyebab penurunan pendapatan.",
            ))

    # 3. Pendapatan Mingguan vs Rata-rata Minggu Lengkap Sebelumnya
    comp_avg = weekly_df.dropna(subset=["% vs Rata-rata Sebelumnya"])
    if not comp_avg.empty:
        last_a = comp_avg.iloc[-1]
        av = last_a["% vs Rata-rata Sebelumnya"]
        st_lbl = last_a["Status Rekomendasi"]
        btype = "ok" if st_lbl == "Baik" else ("warn" if st_lbl == "Waspada" else "alert")
        rek = (
            "Pertahankan strategi pemasaran." if st_lbl == "Baik"
            else ("Tingkatkan aktivitas pemasaran." if st_lbl == "Waspada" else "Evaluasi promosi secara menyeluruh.")
        )
        rules.append((
            f"M{int(last_a['Minggu Ke'])} vs Rata-rata Minggu Lengkap Sebelumnya",
            fmt_pct(av),
            st_lbl,
            btype,
            rek,
        ))

    # 4. Rasio Biaya
    rb = kpis["rasio_biaya"]
    if rb is not None:
        if rb <= 0.60:
            rules.append(("Rasio Biaya Operasional", fmt_pct(rb), "Baik", "ok", "Pertahankan pengendalian biaya (batas ≤ 60%)."))
        elif rb <= 0.70:
            rules.append(("Rasio Biaya Operasional", fmt_pct(rb), "Waspada", "warn", "Tinjau pos biaya terbesar."))
        else:
            rules.append(("Rasio Biaya Operasional", fmt_pct(rb), "Tinggi", "alert", "Kendalikan biaya, prioritaskan pos terbesar."))

    # 5. Rasio HPP
    rh = kpis["rasio_hpp"]
    if rh is not None:
        if rh <= 0.25:
            rules.append(("Rasio HPP terhadap Pendapatan", fmt_pct(rh), "Baik", "ok", "Pertahankan efisiensi bahan dan energi (batas ≤ 25%)."))
        else:
            rules.append(("Rasio HPP terhadap Pendapatan", fmt_pct(rh), "Tinggi", "alert", "Evaluasi pemakaian gas, listrik, sabun, pewangi, dan plastik."))

    # 6. Surplus Operasional & Margin
    ms = kpis["margin_surplus"]
    if ms is not None:
        if kpis["surplus_op"] < 0:
            rules.append(("Surplus Operasional", f"{fmt_rp(kpis['surplus_op'])} ({fmt_pct(ms)})", "Defisit", "alert", "Tinjau harga layanan dan tekan biaya."))
        elif ms < 0.35:
            rules.append(("Surplus Operasional", f"{fmt_rp(kpis['surplus_op'])} ({fmt_pct(ms)})", "Tipis", "warn", "Tingkatkan pendapatan atau tekan biaya."))
        else:
            rules.append(("Surplus Operasional", f"{fmt_rp(kpis['surplus_op'])} ({fmt_pct(ms)})", "Sehat", "ok", "Pertahankan kinerja operasional (margin ≥ 35%)."))

    # 7. Kontribusi Kategori Biaya terhadap Total Biaya (> 40% = Dominan)
    if not cat_df.empty:
        dom = cat_df[cat_df["% Biaya Op"] > 0.40]
        if not dom.empty:
            for _, row in dom.iterrows():
                rules.append((
                    f"Kontribusi Kategori Biaya ({row['Kategori']})",
                    fmt_pct(row["% Biaya Op"]),
                    "Dominan",
                    "alert",
                    f"Prioritaskan pengendalian biaya kategori {row['Kategori']} (melewati batas 40% dari total biaya operasional).",
                ))
        else:
            top = cat_df.iloc[0]
            rules.append((
                f"Kontribusi Kategori Biaya Terbesar ({top['Kategori']})",
                fmt_pct(top["% Biaya Op"]),
                "Terkendali",
                "ok",
                "Tidak ada kategori biaya yang melebihi ambang 40%.",
            ))

    return pd.DataFrame(rules, columns=["KPI / Aturan", "Nilai Aktual", "Status", "Tipe", "Rekomendasi"])


# ==============================================================================
# SUMBER DATA & SIDEBAR FILTER
# ==============================================================================
with st.sidebar:
    st.markdown(f"<h3 style='color:{NAVY}; margin-bottom:0.2rem;'>Han's Laundry BI</h3>", unsafe_allow_html=True)
    st.caption("Sumber: `Data Warehouse Laundry Hans.xlsx` (dibaca langsung tanpa modifikasi)")

    default_path = Path(DEFAULT_FILENAME)
    uploaded = st.file_uploader(
        "Ganti / unggah file DW (.xlsx)",
        type=["xlsx"],
        help="Biarkan kosong untuk memakai file default di folder aplikasi.",
    )

    if uploaded is not None:
        source_obj = uploaded
        source_label = f"Unggahan: {uploaded.name}"
    elif default_path.exists():
        source_obj = str(default_path)
        source_label = f"Lokal: {DEFAULT_FILENAME}"
    else:
        st.warning(f"File `{DEFAULT_FILENAME}` tidak ditemukan di folder aplikasi. Silakan unggah di atas.")
        st.stop()

    try:
        data = load_warehouse(source_obj)
    except Exception as exc:
        st.error(f"Gagal membaca file Excel: {exc}")
        st.stop()

    dm_all: pd.DataFrame = data["dm"]
    dim_waktu: pd.DataFrame = data["dim_waktu"]
    target_df: pd.DataFrame = data["target_df"]

    st.divider()
    st.markdown("**Filter Analisis**")

    # Filter Periode Bulan (siap bila nanti ada multi-bulan)
    avail_ym = sorted(dm_all["Periode_YM"].unique().tolist())
    selected_ym = st.multiselect("Periode Bulan", options=avail_ym, default=avail_ym)

    min_dt = dm_all["Tanggal"].min().date()
    max_dt = dm_all["Tanggal"].max().date()
    date_range = st.date_input("Rentang Tanggal", value=(min_dt, max_dt), min_value=min_dt, max_value=max_dt)

    avail_weeks = sorted(dm_all["Minggu Ke"].unique().tolist())
    selected_weeks = st.multiselect(
        "Minggu Ke (ISO)",
        options=avail_weeks,
        default=avail_weeks,
        format_func=lambda w: f"Minggu {w}",
    )

    status_lengkap_opt = st.radio(
        "Status Minggu",
        options=["Semua", "Hanya Minggu Lengkap", "Hanya Minggu Parsial"],
        index=0,
    )

    st.caption(f"📁 {source_label}")

# Terapkan filter
if isinstance(date_range, tuple) and len(date_range) == 2:
    start_d, end_d = date_range
else:
    start_d, end_d = min_dt, max_dt

mask = (
    dm_all["Periode_YM"].isin(selected_ym)
    & (dm_all["Tanggal"].dt.date >= start_d)
    & (dm_all["Tanggal"].dt.date <= end_d)
    & dm_all["Minggu Ke"].isin(selected_weeks)
)
if status_lengkap_opt == "Hanya Minggu Lengkap":
    mask &= dm_all["Minggu Lengkap"].str.strip().str.lower() == "ya"
elif status_lengkap_opt == "Hanya Minggu Parsial":
    mask &= dm_all["Minggu Lengkap"].str.strip().str.lower() != "ya"

dm_filt = dm_all.loc[mask].copy()

if dm_filt.empty:
    st.warning("Tidak ada transaksi yang cocok dengan kombinasi filter saat ini. Silakan longgarkan filter di sidebar.")
    st.stop()

is_filtered = len(dm_filt) < len(dm_all)
kpis_full = compute_kpis(dm_all)
kpis_filt = compute_kpis(dm_filt)
weekly_full = compute_weekly_table(dm_all, dim_waktu)
cat_filt = compute_category_breakdown(dm_filt)
target_total = float(target_df[target_df["Periode_YM"].isin(selected_ym)]["Target_Pendapatan"].sum())

# Header Utama
periode_txt = f"{fmt_tgl(dm_filt['Tanggal'].min())} – {fmt_tgl(dm_filt['Tanggal'].max())}"
filter_badge = (
    f'<span class="badge-warn">Filter aktif: {len(dm_filt)} dari {len(dm_all)} transaksi</span>'
    if is_filtered
    else f'<span class="badge-ok">Data penuh: {len(dm_all)} transaksi ({dm_all["Tanggal"].nunique()} hari)</span>'
)

st.markdown(
    f"""
    <div class="app-header">
        <h1>Dashboard Kinerja Pendapatan &amp; Biaya — Han's Laundry</h1>
        <p>Periode ditampilkan: <strong>{periode_txt}</strong> &nbsp;|&nbsp; Sumber: Buku Kas &amp; Bank (Kas Orang 1) &nbsp;|&nbsp; {filter_badge}</p>
    </div>
    """,
    unsafe_allow_html=True,
)

# ==============================================================================
# NAVIGASI 4 TAB UTAMA
# ==============================================================================
tab1, tab2, tab3, tab4 = st.tabs([
    "Ringkasan Eksekutif",
    "Tren & Kinerja Mingguan",
    "Pengendalian Biaya",
    "Drill-Down & Audit Data",
])

# ------------------------------------------------------------------------------
# TAB 1: RINGKASAN EKSEKUTIF
# ------------------------------------------------------------------------------
with tab1:
    # Baris 1 KPI (4 metrik utama)
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        ach_full = (kpis_filt["pendapatan"] / target_total) if target_total > 0 else None
        ach_badge = "ok" if (ach_full is not None and ach_full >= 1) else "warn"
        ach_txt = f"{fmt_pct(ach_full)} target" if (ach_full is not None and not is_filtered) else f"{kpis_filt['jumlah_hari']} hari aktif"
        render_kpi_card(
            "Total Pendapatan",
            fmt_rp(kpis_filt["pendapatan"]),
            sub=f"Rata-rata {fmt_rp(kpis_filt['pendapatan'] / max(kpis_filt['jumlah_hari'], 1))}/hari",
            badge_text=ach_txt,
            badge_type=ach_badge if not is_filtered else "neutral",
        )
    with c2:
        rb = kpis_filt["rasio_biaya"]
        rb_status = "Baik" if (rb is not None and rb <= 0.60) else ("Waspada" if (rb is not None and rb <= 0.70) else "Tinggi")
        rb_type = "ok" if rb_status == "Baik" else ("warn" if rb_status == "Waspada" else "alert")
        render_kpi_card(
            "Total Biaya Operasional",
            fmt_rp(kpis_filt["biaya_op"]),
            sub=f"Rasio {fmt_pct(rb)} dr pendapatan (batas ≤ 60%)",
            badge_text=rb_status,
            badge_type=rb_type,
        )
    with c3:
        ms = kpis_filt["margin_surplus"]
        ms_status = "Defisit" if kpis_filt["surplus_op"] < 0 else ("Tipis" if (ms is not None and ms < 0.35) else "Sehat")
        ms_type = "alert" if ms_status == "Defisit" else ("warn" if ms_status == "Tipis" else "ok")
        render_kpi_card(
            "Surplus Operasional",
            fmt_rp(kpis_filt["surplus_op"]),
            sub=f"Margin {fmt_pct(ms)} (target ≥ 35%)",
            badge_text=ms_status,
            badge_type=ms_type,
        )
    with c4:
        render_kpi_card(
            "Net Profit (Arus Bersih)",
            fmt_rp(kpis_filt["net_profit"]),
            sub=f"Setelah non-op {fmt_rp(kpis_filt['biaya_nonop'])}",
            badge_text=f"{kpis_filt['jumlah_tx']} transaksi",
            badge_type="neutral",
        )

    st.markdown("<div style='height:0.65rem;'></div>", unsafe_allow_html=True)

    # Baris 2 KPI sekunder (Rasio HPP, Porsi HPP terhadap Biaya, Target)
    s1, s2, s3 = st.columns(3)
    with s1:
        rh = kpis_filt["rasio_hpp"]
        rh_status = "Baik" if (rh is not None and rh <= 0.25) else "Tinggi"
        render_kpi_card(
            "Rasio HPP terhadap Pendapatan",
            fmt_pct(rh),
            sub=f"Total HPP {fmt_rp(kpis_filt['hpp'])} (batas ≤ 25%)",
            badge_text=rh_status,
            badge_type="ok" if rh_status == "Baik" else "alert",
        )
    with s2:
        ph = kpis_filt["porsi_hpp_biaya"]
        ph_status = "Dominan" if (ph is not None and ph > 0.40) else "Normal"
        render_kpi_card(
            "Kontribusi HPP ke Total Biaya",
            fmt_pct(ph),
            sub="Ambang kategori dominan: > 40% biaya op",
            badge_text=ph_status,
            badge_type="alert" if ph_status == "Dominan" else "ok",
        )
    with s3:
        gap = kpis_filt["pendapatan"] - target_total
        render_kpi_card(
            "Target Pendapatan Bulanan (Ilustratif)",
            fmt_rp(target_total),
            sub=f"Selisih {fmt_rp(gap, show_sign=True)}" + (" (terfilter)" if is_filtered else ""),
            badge_text="Tercapai" if gap >= 0 else "Di bawah target",
            badge_type="ok" if gap >= 0 else "warn",
        )

    st.markdown("<div style='height:0.5rem;'></div>", unsafe_allow_html=True)

    # Visual baris 1: Target vs Realisasi & Komposisi Pendapatan
    col_l, col_r = st.columns([1.25, 1.0])

    with col_l:
        ach_pct_num = (kpis_filt["pendapatan"] / target_total * 100) if target_total > 0 else 0
        fig_gauge = go.Figure(
            go.Indicator(
                mode="gauge+number+delta",
                value=kpis_filt["pendapatan"],
                number={"prefix": "Rp", "valueformat": ",.0f", "font": {"size": 24, "color": NAVY}},
                delta={
                    "reference": target_total,
                    "prefix": "Rp",
                    "valueformat": ",.0f",
                    "increasing": {"color": TEAL},
                    "decreasing": {"color": AMBER},
                },
                title={
                    "text": f"Realisasi{' (Terfilter)' if is_filtered else ''} vs Target ({ach_pct_num:.2f}%)".replace(".", ","),
                    "font": {"size": 14, "color": NAVY},
                },
                gauge={
                    "axis": {"range": [0, max(target_total * 1.15, kpis_filt["pendapatan"] * 1.1, 1)], "tickformat": ",.0f"},
                    "bar": {"color": TEAL if ach_pct_num >= 100 else "#0284C7", "thickness": 0.65},
                    "bgcolor": "#F1F5F9",
                    "borderwidth": 0,
                    "steps": [
                        {"range": [0, target_total * 0.7], "color": "#FEE2E2"},
                        {"range": [target_total * 0.7, target_total], "color": "#FEF3C7"},
                        {"range": [target_total, max(target_total * 1.15, kpis_filt["pendapatan"] * 1.1, 1)], "color": "#CCFBF1"},
                    ],
                    "threshold": {
                        "line": {"color": NAVY, "width": 3},
                        "thickness": 0.8,
                        "value": target_total,
                    },
                },
            )
        )
        fig_gauge.update_layout(height=310, margin=dict(l=28, r=28, t=54, b=16), paper_bgcolor="#FFFFFF")
        st.plotly_chart(fig_gauge, use_container_width=True)

    with col_r:
        pend_src = (
            dm_filt[dm_filt["Kategori"] == "Pendapatan"]
            .groupby("Nama Klasifikasi", as_index=False)
            .agg(Total=("Nominal_Masuk", "sum"), Transaksi=("Kas_ID", "count"))
            .sort_values("Total", ascending=False)
        )
        fig_donut = px.pie(
            pend_src,
            names="Nama Klasifikasi",
            values="Total",
            hole=0.58,
            title="Komposisi Pendapatan per Sumber",
            color_discrete_sequence=[TEAL, "#3B82F6", "#94A3B8"],
        )
        fig_donut.update_traces(
            textposition="outside",
            texttemplate="%{label}<br>%{percent:.1%}",
            hovertemplate="<b>%{label}</b><br>Total: Rp%{value:,.0f}<br>Porsi: %{percent}<extra></extra>",
        )
        style_plotly_fig(fig_donut, height=310)
        fig_donut.update_layout(showlegend=False)
        st.plotly_chart(fig_donut, use_container_width=True)

    st.markdown(
        """
        <div class="note-box">
            <strong>Catatan Konteks Sumber:</strong> Target pendapatan <strong>Rp25.000.000</strong> pada data warehouse bersifat <em>ilustratif</em> (dibulatkan dari realisasi Januari 2026 sebesar Rp24.606.000), sehingga status <em>Tidak tercapai (98,42%)</em> bukan bukti penurunan kinerja operasional. Seluruh entri <em>Penjualan Coin</em> berasal dari keterangan <code>KARTU</code> (31 baris) dan <em>Penjualan Lain-Lain</em> dari <code>KAS</code> (31 baris) — perlu konfirmasi ke owner terkait arti transaksi <code>KAS</code>.
        </div>
        """,
        unsafe_allow_html=True,
    )

    # Panel Evaluasi Aturan Keputusan & Rekomendasi Otomatis
    st.markdown("<div class='section-title'>Evaluasi Aturan Keputusan &amp; Rekomendasi Otomatis</div>", unsafe_allow_html=True)
    rules_df = evaluate_rules(kpis_filt, target_total, weekly_full, cat_filt)
    st.dataframe(
        rules_df[["KPI / Aturan", "Nilai Aktual", "Status", "Rekomendasi"]],
        use_container_width=True,
        hide_index=True,
    )

# ------------------------------------------------------------------------------
# TAB 2: TREN & KINERJA MINGGUAN
# ------------------------------------------------------------------------------
with tab2:
    # Agregasi harian dinamis (memakai Tanggal asli, bukan ID_Waktu)
    daily_df = (
        dm_filt.groupby("Tanggal", as_index=False)
        .apply(
            lambda g: pd.Series({
                "Pendapatan": float(g[g["Kategori"] == "Pendapatan"]["Nominal_Masuk"].sum()),
                "Biaya_Op": float((g[g["Kelompok"] == "Biaya"]["Nominal_Keluar"] - g[g["Kelompok"] == "Biaya"]["Nominal_Masuk"]).sum()),
                "Biaya_NonOp": float((g[g["Kelompok"] == "Biaya Non Operasional"]["Nominal_Keluar"] - g[g["Kelompok"] == "Biaya Non Operasional"]["Nominal_Masuk"]).sum()),
                "Transaksi": int(len(g)),
                "Hari": g["Hari"].iloc[0],
            }),
            include_groups=False,
        )
        if pd.__version__ >= "2.2"
        else dm_filt.groupby("Tanggal", as_index=False).apply(
            lambda g: pd.Series({
                "Pendapatan": float(g[g["Kategori"] == "Pendapatan"]["Nominal_Masuk"].sum()),
                "Biaya_Op": float((g[g["Kelompok"] == "Biaya"]["Nominal_Keluar"] - g[g["Kelompok"] == "Biaya"]["Nominal_Masuk"]).sum()),
                "Biaya_NonOp": float((g[g["Kelompok"] == "Biaya Non Operasional"]["Nominal_Keluar"] - g[g["Kelompok"] == "Biaya Non Operasional"]["Nominal_Masuk"]).sum()),
                "Transaksi": int(len(g)),
                "Hari": g["Hari"].iloc[0],
            })
        )
    )
    daily_df["Surplus_Op"] = daily_df["Pendapatan"] - daily_df["Biaya_Op"]
    daily_df = daily_df.sort_values("Tanggal")

    fig_daily = go.Figure()
    fig_daily.add_trace(
        go.Bar(
            x=daily_df["Tanggal"],
            y=daily_df["Pendapatan"],
            name="Pendapatan",
            marker_color=TEAL,
            hovertemplate="<b>%{x|%d %b %Y}</b><br>Pendapatan: Rp%{y:,.0f}<extra></extra>",
        )
    )
    fig_daily.add_trace(
        go.Bar(
            x=daily_df["Tanggal"],
            y=daily_df["Biaya_Op"],
            name="Biaya Operasional",
            marker_color=ROSE,
            opacity=0.82,
            hovertemplate="<b>%{x|%d %b %Y}</b><br>Biaya Op: Rp%{y:,.0f}<extra></extra>",
        )
    )
    fig_daily.add_trace(
        go.Scatter(
            x=daily_df["Tanggal"],
            y=daily_df["Surplus_Op"],
            name="Surplus Harian",
            mode="lines+markers",
            line=dict(color=NAVY, width=2.2),
            marker=dict(size=5),
            hovertemplate="<b>%{x|%d %b %Y}</b><br>Surplus Op: Rp%{y:,.0f}<extra></extra>",
        )
    )
    fig_daily.update_layout(barmode="group", title="Tren Pendapatan, Biaya Operasional, dan Surplus Harian", xaxis_tickformat="%d %b")
    style_plotly_fig(fig_daily, height=380)
    st.plotly_chart(fig_daily, use_container_width=True)

    # Ringkasan Mingguan & Pola Hari
    wk_col, dow_col = st.columns([1.25, 1.0])

    with wk_col:
        wk_show = weekly_full[weekly_full["Minggu Ke"].isin(selected_weeks)].copy()
        wk_show["Label_X"] = wk_show.apply(
            lambda r: f"M{r['Minggu Ke']}{' (Parsial)' if r['Minggu Lengkap'] != 'Ya' else ''}<br>{r['Rentang Tanggal']}",
            axis=1,
        )
        fig_wk = go.Figure()
        fig_wk.add_trace(
            go.Bar(
                x=wk_show["Label_X"],
                y=wk_show["Pendapatan"],
                name="Pendapatan",
                marker_color=[TEAL if l == "Ya" else "#6EE7B7" for l in wk_show["Minggu Lengkap"]],
                hovertemplate="<b>%{x}</b><br>Pendapatan: Rp%{y:,.0f}<extra></extra>",
            )
        )
        fig_wk.add_trace(
            go.Bar(
                x=wk_show["Label_X"],
                y=wk_show["Biaya Operasional"],
                name="Biaya Operasional",
                marker_color=[ROSE if l == "Ya" else "#FDA4AF" for l in wk_show["Minggu Lengkap"]],
                hovertemplate="<b>%{x}</b><br>Biaya Op: Rp%{y:,.0f}<extra></extra>",
            )
        )
        fig_wk.add_trace(
            go.Scatter(
                x=wk_show["Label_X"],
                y=wk_show["Surplus Operasional"],
                name="Surplus Op",
                mode="lines+markers+text",
                line=dict(color=NAVY, width=2.2),
                text=[fmt_rp(v) for v in wk_show["Surplus Operasional"]],
                textposition="top center",
                textfont=dict(size=10, color=NAVY),
                hovertemplate="<b>%{x}</b><br>Surplus Op: Rp%{y:,.0f}<extra></extra>",
            )
        )
        fig_wk.update_layout(barmode="group", title="Perbandingan Mingguan (Warna Muda = Minggu Parsial)")
        style_plotly_fig(fig_wk, height=370)
        st.plotly_chart(fig_wk, use_container_width=True)

    with dow_col:
        dow_df = daily_df.copy()
        dow_df["Hari"] = pd.Categorical(dow_df["Hari"], categories=DAY_ORDER, ordered=True)
        dow_agg = (
            dow_df.groupby("Hari", as_index=False, observed=True)
            .agg(
                Avg_Pendapatan=("Pendapatan", "mean"),
                Avg_Biaya_Op=("Biaya_Op", "mean"),
                Jumlah_Hari=("Tanggal", "count"),
            )
        )
        fig_dow = go.Figure()
        fig_dow.add_trace(
            go.Bar(
                x=dow_agg["Hari"].astype(str),
                y=dow_agg["Avg_Pendapatan"],
                name="Rata-rata Pendapatan",
                marker_color=TEAL,
                hovertemplate="<b>%{x}</b><br>Rata-rata Pendapatan: Rp%{y:,.0f}<extra></extra>",
            )
        )
        fig_dow.add_trace(
            go.Bar(
                x=dow_agg["Hari"].astype(str),
                y=dow_agg["Avg_Biaya_Op"],
                name="Rata-rata Biaya Op",
                marker_color=AMBER,
                hovertemplate="<b>%{x}</b><br>Rata-rata Biaya Op: Rp%{y:,.0f}<extra></extra>",
            )
        )
        fig_dow.update_layout(barmode="group", title="Pola Rata-rata per Hari (Senin–Minggu)")
        style_plotly_fig(fig_dow, height=370)
        st.plotly_chart(fig_dow, use_container_width=True)

    st.markdown("<div class='section-title'>Tabel Evaluasi Pertumbuhan Mingguan (Dihitung Dinamis)</div>", unsafe_allow_html=True)
    wk_disp = wk_show[[
        "Minggu Ke", "Rentang Tanggal", "Minggu Lengkap", "Jumlah Hari",
        "Pendapatan", "Biaya Operasional", "Surplus Operasional",
        "Pertumbuhan Mingguan", "% vs Rata-rata Sebelumnya", "Status Rekomendasi",
    ]].copy()
    for col_rp in ["Pendapatan", "Biaya Operasional", "Surplus Operasional"]:
        wk_disp[col_rp] = wk_disp[col_rp].apply(fmt_rp)
    wk_disp["Pertumbuhan Mingguan"] = wk_disp["Pertumbuhan Mingguan"].apply(lambda x: fmt_pct(x, show_sign=True))
    wk_disp["% vs Rata-rata Sebelumnya"] = wk_disp["% vs Rata-rata Sebelumnya"].apply(lambda x: fmt_pct(x))
    st.dataframe(wk_disp, use_container_width=True, hide_index=True)

    st.caption(
        "Catatan: Pertumbuhan mingguan dan rasio terhadap rata-rata hanya dinilai pada minggu lengkap (7 hari penuh, Senin–Minggu) "
        "dari seluruh data periode terkait, agar baseline pembanding tetap akurat."
    )

# ------------------------------------------------------------------------------
# TAB 3: PENGENDALIAN BIAYA
# ------------------------------------------------------------------------------
with tab3:
    col_kat, col_top = st.columns([1.0, 1.2])

    with col_kat:
        if not cat_filt.empty:
            cat_plot = cat_filt.sort_values("% Biaya Op", ascending=True).copy()
            cat_plot["Pct_Num"] = cat_plot["% Biaya Op"] * 100
            fig_kat = px.bar(
                cat_plot,
                x="Pct_Num",
                y="Kategori",
                orientation="h",
                color="Kategori",
                color_discrete_map=KATEGORI_COLORS,
                text=cat_plot.apply(lambda r: f"{fmt_pct(r['% Biaya Op'])}  ({fmt_rp(r['Total Biaya'])})", axis=1),
                title="Porsi Kategori Biaya Operasional (Batas Dominan 40%)",
            )
            fig_kat.add_vline(x=40, line_dash="dash", line_color=ROSE, annotation_text="Batas 40%", annotation_position="top")
            fig_kat.update_traces(
                textposition="outside",
                hovertemplate="<b>%{y}</b><br>Porsi: %{x:.2f}%<extra></extra>",
            )
            fig_kat.update_layout(showlegend=False, xaxis_title="% dari Total Biaya Operasional", yaxis_title=None)
            fig_kat.update_xaxes(range=[0, max(cat_plot["Pct_Num"].max() * 1.45, 52)])
            style_plotly_fig(fig_kat, height=370)
            st.plotly_chart(fig_kat, use_container_width=True)
        else:
            st.info("Tidak ada biaya operasional pada filter saat ini.")

    with col_top:
        biaya_items = dm_filt[dm_filt["Kelompok"] == "Biaya"].copy()
        if not biaya_items.empty:
            biaya_items["Biaya_Net"] = biaya_items["Nominal_Keluar"] - biaya_items["Nominal_Masuk"]
            top_pos = (
                biaya_items.groupby(["Nama Klasifikasi", "Kategori"], as_index=False)
                .agg(Total=("Biaya_Net", "sum"), Transaksi=("Kas_ID", "count"))
                .sort_values("Total", ascending=False)
                .head(10)
                .sort_values("Total", ascending=True)
            )
            fig_top = px.bar(
                top_pos,
                x="Total",
                y="Nama Klasifikasi",
                orientation="h",
                color="Kategori",
                color_discrete_map=KATEGORI_COLORS,
                text=top_pos["Total"].apply(fmt_rp),
                title="10 Pos Biaya Operasional Terbesar",
            )
            fig_top.update_traces(
                textposition="outside",
                hovertemplate="<b>%{y}</b><br>Total: Rp%{x:,.0f}<extra></extra>",
            )
            fig_top.update_layout(xaxis_title="Nominal (Rp)", yaxis_title=None)
            fig_top.update_xaxes(range=[0, top_pos["Total"].max() * 1.28])
            style_plotly_fig(fig_top, height=370)
            st.plotly_chart(fig_top, use_container_width=True)

    # Tabel Kategori Lengkap + Non Operasional terpisah
    st.markdown("<div class='section-title'>Ringkasan Biaya per Kategori</div>", unsafe_allow_html=True)
    if not cat_filt.empty:
        cat_disp = cat_filt.copy()
        cat_disp["Total Biaya"] = cat_disp["Total Biaya"].apply(fmt_rp)
        cat_disp["% Pendapatan"] = cat_disp["% Pendapatan"].apply(fmt_pct)
        cat_disp["% Biaya Op"] = cat_disp["% Biaya Op"].apply(fmt_pct)
        st.dataframe(cat_disp, use_container_width=True, hide_index=True)

    nonop_rows = dm_filt[dm_filt["Kelompok"] == "Biaya Non Operasional"]
    if not nonop_rows.empty:
        st.caption(
            f"Biaya Non Operasional (di luar Total Biaya Operasional): **{fmt_rp(kpis_filt['biaya_nonop'])}** "
            f"dari {len(nonop_rows)} transaksi ({', '.join(nonop_rows['Keterangan'].astype(str).tolist())})."
        )

    # Simulasi Transparan PENGELOLA 8% (Temuan Audit Kritis)
    st.markdown("<div class='section-title'>Simulasi Audit: Dampak Klasifikasi 'PENGELOLA 8%'</div>", unsafe_allow_html=True)
    pengelola_mask = dm_filt["Keterangan"].astype(str).str.contains("PENGELOLA 8%", case=False, na=False)
    if pengelola_mask.any():
        pengelola_val = float(dm_filt.loc[pengelola_mask, "Nominal_Keluar"].sum())
        exclude_pengelola = st.toggle(
            f"Tampilkan simulasi tanpa transaksi 'PENGELOLA 8%' ({fmt_rp(pengelola_val)})",
            value=False,
        )
        base_biaya = kpis_filt["biaya_op"]
        rt_with = float(cat_filt.loc[cat_filt["Kategori"] == "Rumah Tangga", "Total Biaya"].sum()) if not cat_filt.empty else 0
        sim_biaya = base_biaya - pengelola_val
        sim_rt = rt_with - pengelola_val
        sim_surplus = kpis_filt["pendapatan"] - sim_biaya
        sim_margin = (sim_surplus / kpis_filt["pendapatan"]) if kpis_filt["pendapatan"] > 0 else 0

        sc1, sc2, sc3 = st.columns(3)
        with sc1:
            render_kpi_card(
                "Biaya Operasional (Simulasi)" if exclude_pengelola else "Biaya Operasional (Aktual)",
                fmt_rp(sim_biaya if exclude_pengelola else base_biaya),
                sub=f"Selisih: {fmt_rp(-pengelola_val)}" if exclude_pengelola else "Termasuk Temporary / PENGELOLA 8%",
                badge_text="Simulasi" if exclude_pengelola else "Sesuai DW",
                badge_type="warn" if exclude_pengelola else "neutral",
            )
        with sc2:
            porsi_rt = (sim_rt / sim_biaya) if (exclude_pengelola and sim_biaya > 0) else (rt_with / base_biaya if base_biaya > 0 else 0)
            render_kpi_card(
                "Porsi Kategori Rumah Tangga",
                fmt_pct(porsi_rt),
                sub=f"Nominal: {fmt_rp(sim_rt if exclude_pengelola else rt_with)}",
                badge_text="Tanpa fee 8%" if exclude_pengelola else "Termasuk fee 8%",
                badge_type="ok" if exclude_pengelola else "warn",
            )
        with sc3:
            render_kpi_card(
                "Surplus Operasional & Margin",
                fmt_rp(sim_surplus if exclude_pengelola else kpis_filt["surplus_op"]),
                sub=f"Margin {fmt_pct(sim_margin if exclude_pengelola else kpis_filt['margin_surplus'])}",
                badge_text="Simulasi" if exclude_pengelola else "Aktual",
                badge_type="ok",
            )
        st.caption(
            "Nilai PENGELOLA 8% sebesar Rp1.968.480 tepat sama dengan 8% × Rp24.606.000 (omset bulanan Januari 2026). "
            "Di file master Lap Keu, pos ini tercatat pada Rumah Tangga → Temporary; simulasi ini membantu owner melihat "
            "biaya operasional rutin jika fee pengelola dipisahkan sebagai bagi hasil."
        )
    else:
        st.info("Transaksi 'PENGELOLA 8%' tidak berada dalam rentang filter saat ini.")

    # Rincian Outlier IQR
    with st.expander("Lihat Pemeriksaan Outlier Kas Keluar (Metode IQR / QUARTILE.EXC)"):
        keluar_only = dm_all[dm_all["Nominal_Keluar"] > 0].copy()
        # Hitung IQR dengan interpolasi weibull (mendekati QUARTILE.EXC Excel)
        q1 = float(keluar_only["Nominal_Keluar"].quantile(0.25, interpolation="weibull"))
        q3 = float(keluar_only["Nominal_Keluar"].quantile(0.75, interpolation="weibull"))
        iqr = q3 - q1
        ub = q3 + 1.5 * iqr
        outliers = keluar_only[keluar_only["Nominal_Keluar"] > ub][
            ["Kas_ID", "Tanggal_Label", "Nama Klasifikasi", "Kategori", "Keterangan", "Nominal_Keluar"]
        ].sort_values("Nominal_Keluar", ascending=False)
        st.write(f"Q1 = **{fmt_rp(q1)}** | Q3 = **{fmt_rp(q3)}** | IQR = **{fmt_rp(iqr)}** | Batas Atas = **{fmt_rp(ub)}** | Terdeteksi: **{len(outliers)} transaksi** (seluruhnya transaksi nyata, tetap dimuat).")
        out_disp = outliers.copy()
        out_disp["Nominal_Keluar"] = out_disp["Nominal_Keluar"].apply(fmt_rp)
        st.dataframe(out_disp, use_container_width=True, hide_index=True)

# ------------------------------------------------------------------------------
# TAB 4: DRILL-DOWN & AUDIT DATA
# ------------------------------------------------------------------------------
with tab4:
    st.markdown("<div class='section-title'>Penelusuran Detail Transaksi (Drill-Down)</div>", unsafe_allow_html=True)

    f_col1, f_col2, f_col3 = st.columns([1.2, 1.0, 0.8])
    with f_col1:
        search_q = st.text_input("Cari Keterangan", placeholder="Mis: GAS, LISTRIK, GAJI, KARTU...")
    with f_col2:
        kat_opts = sorted(dm_filt["Kategori"].dropna().unique().tolist())
        sel_kat = st.multiselect("Filter Kategori", options=kat_opts, default=kat_opts)
    with f_col3:
        arus_opts = sorted(dm_filt["Arus"].dropna().unique().tolist())
        sel_arus = st.multiselect("Filter Arus", options=arus_opts, default=arus_opts)

    dd = dm_filt[dm_filt["Kategori"].isin(sel_kat) & dm_filt["Arus"].isin(sel_arus)].copy()
    if search_q.strip():
        dd = dd[dd["Keterangan"].astype(str).str.contains(search_q.strip(), case=False, na=False)]

    # Subtotal cepat untuk tabel terfilter
    st.caption(
        f"Menampilkan **{len(dd)} transaksi** &nbsp;|&nbsp; Kas Masuk: **{fmt_rp(dd['Nominal_Masuk'].sum())}** "
        f"&nbsp;|&nbsp; Kas Keluar: **{fmt_rp(dd['Nominal_Keluar'].sum())}** &nbsp;|&nbsp; "
        f"Arus Bersih: **{fmt_rp(dd['Nominal_Bersih'].sum())}**"
    )

    display_cols = [
        "Kas_ID", "Tanggal_Label", "Hari", "Minggu Ke", "Nama Akun",
        "Kategori", "Nama Klasifikasi", "Keterangan",
        "Nominal_Masuk", "Nominal_Keluar", "Nominal_Bersih",
    ]
    dd_raw = dd.sort_values(["Tanggal", "Kas_ID"])[display_cols].rename(columns={"Tanggal_Label": "Tanggal"})
    dd_view = dd_raw.copy()
    for _c in ["Nominal_Masuk", "Nominal_Keluar", "Nominal_Bersih"]:
        dd_view[_c] = dd_view[_c].apply(fmt_rp)
    dd_view = dd_view.rename(columns={
        "Nominal_Masuk": "Nominal Masuk",
        "Nominal_Keluar": "Nominal Keluar",
        "Nominal_Bersih": "Nominal Bersih",
    })
    st.dataframe(dd_view, use_container_width=True, hide_index=True)

    csv_bytes = dd_raw.to_csv(index=False).encode("utf-8-sig")
    st.download_button(
        label="Unduh Data Terfilter (CSV)",
        data=csv_bytes,
        file_name="transaksi_hans_laundry_terfilter.csv",
        mime="text/csv",
    )

    st.divider()

    # Audit Rekonsiliasi Otomatis terhadap sumber DW & Lap Keu
    aud_l, aud_r = st.columns([1.15, 1.0])
    with aud_l:
        st.markdown("<div class='section-title'>Audit Rekonsiliasi Otomatis (Full Data)</div>", unsafe_allow_html=True)
        refs = data["ref_values"]
        rekon_rows = [
            ("Total Pendapatan", kpis_full["pendapatan"], refs.get("Total Pendapatan", 24606000.0)),
            ("Total Biaya Operasional", kpis_full["biaya_op"], refs.get("Total Biaya Operasional", 14120980.0)),
            ("Surplus / Profit Operasional", kpis_full["surplus_op"], refs.get("Profit (Loss) Operasional", 10485020.0)),
            ("Biaya Non Operasional", kpis_full["biaya_nonop"], 218742.0),
            ("Net Profit (Arus Bersih)", kpis_full["net_profit"], refs.get("Net Profit (Loss)", 10266278.0)),
            ("Jumlah Baris Tabel Fakta Kas", float(kpis_full["jumlah_tx"]), refs.get("Jumlah baris Tabel Fakta Kas", 134.0)),
        ]
        rekon_df = pd.DataFrame(rekon_rows, columns=["Pemeriksaan", "Hitungan Dashboard", "Acuan Lap Keu"])
        rekon_df["Selisih"] = rekon_df["Hitungan Dashboard"] - rekon_df["Acuan Lap Keu"]
        rekon_df["Status"] = rekon_df["Selisih"].apply(lambda d: "Cocok" if abs(d) < 1e-6 else "Cek!")
        fmt_rows = []
        for idx, r in rekon_df.iterrows():
            formatter = fmt_rp if idx < 5 else (lambda v: f"{int(round(v))}")
            fmt_rows.append({
                "Pemeriksaan": r["Pemeriksaan"],
                "Hitungan Dashboard": formatter(r["Hitungan Dashboard"]),
                "Acuan Lap Keu": formatter(r["Acuan Lap Keu"]),
                "Selisih": formatter(r["Selisih"]),
                "Status": r["Status"],
            })
        rekon_fmt = pd.DataFrame(fmt_rows)
        st.dataframe(rekon_fmt, use_container_width=True, hide_index=True)

        integ = data["integrity"]
        st.caption(
            f"Integritas Foreign Key → Waktu gagal join: **{integ['unmatched_waktu']}** | "
            f"Klasifikasi gagal join: **{integ['unmatched_klasifikasi']}** | "
            f"Akun gagal join: **{integ['unmatched_akun']}** | "
            f"Selisih cek Masuk−Keluar vs Bersih: **{fmt_rp(integ['net_check_diff'])}**"
        )

    with aud_r:
        st.markdown("<div class='section-title'>Keterbatasan Data &amp; Rekomendasi Lanjutan</div>", unsafe_allow_html=True)
        st.markdown(
            """
            - **Periode data 1 bulan** (Januari 2026): tren antarbulan belum tersedia; hanya 3 minggu lengkap (Minggu 2–4) yang layak dibandingkan.
            - **Sumber XPRO (10 Okt 2026) & laporan kasir WA (12 Okt 2026)** tidak digabung karena berbeda periode dan hanya 1 hari/shift.
            - **Akun Bank BCA** kosong di seluruh 134 baris — semua transaksi tercatat pada `Kas Orang 1`.
            - **KPI belum tersedia:** utilisasi mesin (log IoT), *repeat customer* (nomor WA pelanggan), komposisi per layanan, dan tingkat komplain.
            - **Poin konfirmasi owner:** (1) target omset bulanan sebenarnya, (2) penempatan pos `PENGELOLA 8%` (Rp1.968.480), dan (3) arti keterangan `KAS` pada *Penjualan Lain-Lain*.
            """
        )
        st.info(
            "Dashboard ini menghitung seluruh KPI, pertumbuhan mingguan, dan rasio kategori langsung dari "
            "`Tabel Fakta Kas` & `Dimensi *`, sehingga tetap akurat tanpa perlu mengubah isi file Excel "
            "(termasuk jika ada penambahan data bulan berikutnya)."
        )
