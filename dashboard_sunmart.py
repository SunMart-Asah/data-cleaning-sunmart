# -*- coding: utf-8 -*-
"""Dashboard Inventaris (One-Page Overview) — Minimarket Sun Mart.

Membaca HANYA 3 file Excel _Clean di folder export_v2/:
  1. export_v2/Data_Produk_Clean.xlsx
  2. export_v2/Mutasi_Stok_Clean.xlsx
  3. export_v2/Transaksi_Penjualan_Clean.xlsx

Jalankan dengan:
  python -m streamlit run dashboard_sunmart.py
"""

from pathlib import Path
import altair as alt
import numpy as np
import pandas as pd
import streamlit as st

# ------------------------------------------------------------------------------
# KONSTANTA ANALISIS (SATU SUMBER KEBENARAN)
# ------------------------------------------------------------------------------
TGL_MULAI_56H = "2026-10-06"
TGL_AKHIR_56H = "2026-11-30"
JUMLAH_HARI_JENDELA = 56
LABEL_JENDELA_56H = "6 Okt – 30 Nov 2026"

# Asumsi tim: ambang frekuensi penyesuaian (STOK OPNAME + ITEM KELUAR)
AMBANG_PENYESUAIAN = 2

# ------------------------------------------------------------------------------
# KONFIGURASI HALAMAN & GAYA
# ------------------------------------------------------------------------------
st.set_page_config(
    page_title="Dashboard Inventaris — Minimarket Sun Mart",
    page_icon="🛒",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown(
    """
    <style>
        .block-container {
            padding-top: 1.2rem; padding-bottom: 1.5rem;
            padding-left: 2rem; padding-right: 2rem; max-width: 1480px;
        }
        [data-testid="collapsedControl"] { display: none; }
        section[data-testid="stSidebar"] { display: none; }
        .dash-header {
            display: flex; align-items: baseline; justify-content: space-between;
            border-bottom: 2px solid #e2e8f0; padding-bottom: 0.6rem; margin-bottom: 1rem;
        }
        .dash-title { font-size: 1.65rem; font-weight: 800; color: #0f172a; margin: 0; letter-spacing: -0.02em; }
        .dash-subtitle { font-size: 0.92rem; font-weight: 500; color: #64748b; margin: 0; }
        .kpi-card {
            background: #ffffff; border: 1px solid #e2e8f0; border-radius: 12px;
            padding: 14px 18px; box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04); height: 100%;
        }
        .kpi-label { font-size: 0.8rem; font-weight: 600; text-transform: uppercase; letter-spacing: 0.04em; color: #64748b; margin-bottom: 4px; }
        .kpi-value { font-size: 1.75rem; font-weight: 800; color: #0f172a; line-height: 1.15; letter-spacing: -0.02em; }
        .kpi-sub { font-size: 0.78rem; color: #64748b; margin-top: 5px; }
        .kpi-blue  { border-top: 4px solid #2563eb; }
        .kpi-red   { border-top: 4px solid #dc2626; }
        .kpi-green { border-top: 4px solid #10b981; }
        .kpi-amber { border-top: 4px solid #f59e0b; }
        .chart-title { font-size: 1rem; font-weight: 700; color: #0f172a; margin: 0 0 2px 0; }
        .chart-sub { font-size: 0.76rem; color: #64748b; margin: 0 0 6px 0; }
        @media (prefers-color-scheme: dark) {
            .dash-header { border-bottom-color: #334155; }
            .dash-title, .kpi-value, .chart-title { color: #f8fafc; }
            .dash-subtitle, .kpi-label, .kpi-sub, .chart-sub { color: #94a3b8; }
            .kpi-card { background: #1e293b; border-color: #334155; }
        }
    </style>
    """,
    unsafe_allow_html=True,
)

BASE_DIR = Path(__file__).resolve().parent
EXPORT_V2 = BASE_DIR / "export_v2"

FILE_PRODUK = EXPORT_V2 / "Data_Produk_Clean.xlsx"
FILE_MUTASI = EXPORT_V2 / "Mutasi_Stok_Clean.xlsx"
FILE_PENJUALAN = EXPORT_V2 / "Transaksi_Penjualan_Clean.xlsx"

C_BLUE = "#2563eb"
C_BLUE_LIGHT = "#60a5fa"
C_GREEN = "#10b981"
C_AMBER = "#f59e0b"
C_RED = "#dc2626"

NAMA_BULAN = {
    "2026-06": "Jun", "2026-07": "Jul", "2026-08": "Agu",
    "2026-09": "Sep", "2026-10": "Okt", "2026-11": "Nov",
}


def fmt_int(val) -> str:
    return f"{int(round(float(val))):,}".replace(",", ".")


def fmt_pct(val, dec: int = 1) -> str:
    return f"{float(val):.{dec}f}%".replace(".", ",")


def rapikan_label(nama: str, maks: int = 30) -> str:
    teks = str(nama).replace("_", " ").strip()
    teks = " ".join(teks.split())
    if len(teks) <= maks:
        return teks
    potong = teks[:maks].rsplit(" ", 1)[0]
    return (potong if len(potong) >= maks - 10 else teks[: maks - 1]) + "…"


def render_kpi(label: str, value: str, sub: str, accent: str = "blue"):
    st.markdown(
        f"""
        <div class="kpi-card kpi-{accent}">
            <div class="kpi-label">{label}</div>
            <div class="kpi-value">{value}</div>
            <div class="kpi-sub">{sub}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


# ------------------------------------------------------------------------------
# PEMUATAN & PERHITUNGAN DATA
# ------------------------------------------------------------------------------
@st.cache_data(show_spinner="Memuat data inventaris Sun Mart...")
def load_and_compute():
    prod = pd.read_excel(FILE_PRODUK, sheet_name="Data_Produk", dtype=str)
    mut = pd.read_excel(FILE_MUTASI, sheet_name="Mutasi_Stok", dtype=str)
    trx = pd.read_excel(FILE_PENJUALAN, sheet_name="Transaksi_Penjualan", dtype=str)

    # --- Produk ---
    prod["KODEITEM"] = prod["KODEITEM"].astype(str).str.strip()
    prod["NAMAITEM"] = prod["NAMAITEM"].astype(str).str.strip()
    prod["STOKMIN_NUM"] = pd.to_numeric(prod["STOKMIN"], errors="coerce").fillna(0)

    # --- Mutasi Stok (UTM) ---
    mut["_urut"] = np.arange(len(mut))
    mut["KODEITEM"] = mut["KODEITEM"].astype(str).str.strip()
    mut["DEPT"] = mut["DEPT"].astype(str).str.strip().str.upper()
    mut["TIPETRANSAKSI"] = mut["TIPETRANSAKSI"].astype(str).str.strip().str.upper()
    mut["TANGGAL_DT"] = pd.to_datetime(mut["TANGGAL"], errors="coerce")
    mut["SALDOQTY_NUM"] = pd.to_numeric(mut["SALDOQTY"], errors="coerce")
    mut["NILAIKELUAR_NUM"] = pd.to_numeric(mut["NILAIKELUAR"], errors="coerce").fillna(0)

    utm = (
        mut[mut["DEPT"] == "UTM"]
        .sort_values(["KODEITEM", "TANGGAL_DT", "_urut"], kind="mergesort")
        .reset_index(drop=True)
    )

    # --- Penjualan (satuan dasar = QTY x KONVERSI) ---
    trx["KODEITEM"] = trx["KODEITEM"].astype(str).str.strip()
    trx["NAMAITEM"] = trx["NAMAITEM"].astype(str).str.strip()
    trx["TANGGAL_DT"] = pd.to_datetime(trx["TANGGAL"], errors="coerce")
    trx["QTY_NUM"] = pd.to_numeric(trx["QTY"], errors="coerce").fillna(0)
    trx["KONVERSI_NUM"] = pd.to_numeric(trx["KONVERSI"], errors="coerce").fillna(1)
    trx["UNIT_DASAR"] = trx["QTY_NUM"] * trx["KONVERSI_NUM"]
    trx["SUBTOTAL_NUM"] = pd.to_numeric(trx["SUBTOTAL"], errors="coerce").fillna(0)

    # 1. Tren bulanan
    trx["BULAN_KEY"] = trx["TANGGAL_DT"].dt.strftime("%Y-%m")
    tren = (
        trx.groupby("BULAN_KEY", as_index=False)
        .agg(
            total_unit=("UNIT_DASAR", "sum"),
            jumlah_transaksi=("NOTRANSAKSI", "nunique"),
            omzet=("SUBTOTAL_NUM", "sum"),
        )
        .sort_values("BULAN_KEY")
        .reset_index(drop=True)
    )
    tren["Bulan"] = tren["BULAN_KEY"].map(NAMA_BULAN).fillna(tren["BULAN_KEY"])
    tren["Omzet_Miliar"] = tren["omzet"] / 1e9

    # 2. Status stok & prediksi restock 7 hari (jendela 56 hari)
    # PERBAIKAN: batas akhir eksklusif (hari berikutnya 00:00) agar jam di 30 Nov tetap ikut.
    d_mulai = pd.Timestamp(TGL_MULAI_56H)
    d_akhir_eksklusif = pd.Timestamp(TGL_AKHIR_56H) + pd.Timedelta(days=1)
    df_56 = trx[(trx["TANGGAL_DT"] >= d_mulai) & (trx["TANGGAL_DT"] < d_akhir_eksklusif)]

    g_q1 = df_56.groupby("KODEITEM", as_index=False).agg(
        nama_item=("NAMAITEM", "first"),
        satuan=("SATUAN", "first"),
        total_unit_56h=("UNIT_DASAR", "sum"),
    )
    g_q1["rata_harian"] = g_q1["total_unit_56h"] / float(JUMLAH_HARI_JENDELA)
    g_q1["kebutuhan_7h"] = g_q1["rata_harian"] * 7.0

    last_utm = (
        utm.groupby("KODEITEM")
        .tail(1)[["KODEITEM", "SALDOQTY_NUM"]]
        .rename(columns={"SALDOQTY_NUM": "stok_saat_ini"})
    )
    restock = g_q1.merge(last_utm, on="KODEITEM", how="left")
    restock = restock.merge(prod[["KODEITEM", "STOKMIN_NUM"]], on="KODEITEM", how="left")
    restock["hari_stok"] = np.where(
        (restock["stok_saat_ini"] > 0) & (restock["rata_harian"] > 0),
        restock["stok_saat_ini"] / restock["rata_harian"],
        0.0,
    )
    restock["kekurangan_7h"] = np.maximum(0.0, restock["kebutuhan_7h"] - restock["stok_saat_ini"].fillna(0))
    restock["status"] = np.select(
        [
            restock["stok_saat_ini"].isna() | (restock["stok_saat_ini"] <= 0) | (restock["hari_stok"] <= 7),
            restock["hari_stok"] <= 14,
        ],
        ["Kritis", "Segera Restock"],
        default="Aman",
    )
    restock["detail_status"] = np.select(
        [
            restock["stok_saat_ini"].isna() | (restock["stok_saat_ini"] <= 0),
            restock["hari_stok"] <= 7,
            restock["hari_stok"] <= 14,
        ],
        ["Kritis (Stok Nol)", "Kritis (≤ 7 Hari)", "Segera Restock (8–14 Hari)"],
        default="Aman (> 14 Hari)",
    )
    restock = restock.sort_values(["hari_stok", "kekurangan_7h"], ascending=[True, False]).reset_index(drop=True)

    # 3. Frekuensi penyesuaian stok (STOK OPNAME + ITEM KELUAR di UTM)
    is_op = utm["TIPETRANSAKSI"] == "STOK OPNAME"
    is_ik = utm["TIPETRANSAKSI"] == "ITEM KELUAR"
    is_adj = is_op | is_ik

    tmp_m = utm[["KODEITEM", "NAMAITEM", "TANGGAL_DT"]].copy()
    tmp_m["frek_op"] = is_op.astype(int)
    tmp_m["frek_ik"] = is_ik.astype(int)
    tmp_m["ik_nilai"] = np.where(is_ik, utm["NILAIKELUAR_NUM"], 0.0)
    tmp_m["tgl_adj"] = utm["TANGGAL_DT"].where(is_adj)

    audit = tmp_m.groupby("KODEITEM", as_index=False).agg(
        nama_item=("NAMAITEM", "first"),
        frek_opname=("frek_op", "sum"),
        frek_item_keluar=("frek_ik", "sum"),
        nilai_item_keluar=("ik_nilai", "sum"),
        tgl_terakhir_adj=("tgl_adj", "max"),
    )
    audit["total_kejadian"] = audit["frek_opname"] + audit["frek_item_keluar"]
    audit = audit.sort_values(
        ["total_kejadian", "nilai_item_keluar", "frek_item_keluar"],
        ascending=[False, False, False],
    ).reset_index(drop=True)

    total_produk_utm = int(len(audit))
    produk_di_atas_ambang = int((audit["total_kejadian"] > AMBANG_PENYESUAIAN).sum())

    kpi = {
        "periode_mulai_jendela": TGL_MULAI_56H,
        "periode_akhir_jendela": TGL_AKHIR_56H,
        "total_produk_terjual": int(len(restock)),
        "kritis_total": int((restock["status"] == "Kritis").sum()),
        "kritis_nol": int((restock["detail_status"] == "Kritis (Stok Nol)").sum()),
        "kritis_7h": int((restock["detail_status"] == "Kritis (≤ 7 Hari)").sum()),
        "segera_total": int((restock["status"] == "Segera Restock").sum()),
        "aman_total": int((restock["status"] == "Aman").sum()),
        "total_opname": int(is_op.sum()),
        "total_item_keluar": int(is_ik.sum()),
        "total_penyesuaian": int(is_adj.sum()),
        "total_produk_utm": total_produk_utm,
        "produk_di_atas_ambang": produk_di_atas_ambang,
        "persen_di_atas_ambang": (produk_di_atas_ambang / max(total_produk_utm, 1)) * 100.0,
        "total_transaksi": int(trx["NOTRANSAKSI"].nunique()),
        "total_unit_dasar": int(trx["UNIT_DASAR"].sum()),
    }

    return tren, restock, audit, kpi


# ------------------------------------------------------------------------------
# VALIDASI FILE & MUAT DATA
# ------------------------------------------------------------------------------
missing_files = [p.name for p in (FILE_PRODUK, FILE_MUTASI, FILE_PENJUALAN) if not p.exists()]
if missing_files:
    st.error(f"File tidak ditemukan di `export_v2/`: {', '.join(missing_files)}")
    st.stop()

df_tren, df_restock, df_audit, kpi = load_and_compute()

# ------------------------------------------------------------------------------
# HEADER
# ------------------------------------------------------------------------------
st.markdown(
    """
    <div class="dash-header">
        <h1 class="dash-title">Dashboard Inventaris — Minimarket Sun Mart</h1>
        <p class="dash-subtitle">Periode Data: Juni – November 2026</p>
    </div>
    """,
    unsafe_allow_html=True,
)

# ------------------------------------------------------------------------------
# BARIS 1: 4 KPI
# ------------------------------------------------------------------------------
k1, k2, k3, k4 = st.columns(4)
with k1:
    render_kpi(
        "Total Produk Terjual",
        fmt_int(kpi["total_produk_terjual"]),
        f"Aktif terjual ({LABEL_JENDELA_56H})",
        "blue",
    )
with k2:
    pct_kritis = kpi["kritis_total"] / max(kpi["total_produk_terjual"], 1) * 100
    render_kpi(
        "Barang Kritis (≤ 7 Hari)",
        f"{fmt_int(kpi['kritis_total'])} ({fmt_pct(pct_kritis, 1)})",
        f"{fmt_int(kpi['kritis_nol'])} stok nol • {fmt_int(kpi['kritis_7h'])} sisa ≤ 7 hari",
        "red",
    )
with k3:
    render_kpi(
        "Frekuensi Penyesuaian Stok",
        fmt_int(kpi["total_penyesuaian"]),
        (
            f"{fmt_int(kpi['produk_di_atas_ambang'])} produk > {AMBANG_PENYESUAIAN} kali "
            f"({fmt_pct(kpi['persen_di_atas_ambang'], 2)} dari {fmt_int(kpi['total_produk_utm'])} produk UTM)"
        ),
        "amber",
    )
with k4:
    render_kpi(
        "Total Unit Terjual",
        fmt_int(kpi["total_unit_dasar"]),
        f"Satuan dasar (QTY × KONVERSI) • {fmt_int(kpi['total_transaksi'])} transaksi",
        "green",
    )

st.markdown("<div style='height: 14px;'></div>", unsafe_allow_html=True)

# ------------------------------------------------------------------------------
# BARIS 2: TREN BULANAN & DONUT STATUS STOK
# ------------------------------------------------------------------------------
b2_left, b2_right = st.columns([1.45, 1])

with b2_left:
    with st.container(border=True):
        st.markdown('<p class="chart-title">Pola Tren Penjualan Bulanan (Juni–November 2026)</p>', unsafe_allow_html=True)
        st.markdown('<p class="chart-sub">Total unit terjual per bulan dalam satuan dasar (QTY × KONVERSI)</p>', unsafe_allow_html=True)

        bulan_order = list(NAMA_BULAN.values())
        val_min = float(df_tren["total_unit"].min())
        val_max = float(df_tren["total_unit"].max())
        rentang = max(val_max - val_min, val_max * 0.05)
        y_min = max(0.0, np.floor((val_min - rentang * 0.35) / 500.0) * 500.0)
        y_max = np.ceil((val_max + rentang * 0.35) / 500.0) * 500.0

        base_enc = {
            "x": alt.X("Bulan:N", sort=bulan_order, title=None, axis=alt.Axis(labelAngle=0, labelFontSize=12)),
            "tooltip": [
                alt.Tooltip("Bulan:N"),
                alt.Tooltip("total_unit:Q", title="Total Unit (Satuan Dasar)", format=",.0f"),
                alt.Tooltip("jumlah_transaksi:Q", title="Jumlah Transaksi", format=",.0f"),
                alt.Tooltip("Omzet_Miliar:Q", title="Omzet (Rp Miliar)", format=".2f"),
            ],
        }
        y_scale = alt.Scale(domain=[y_min, y_max], nice=False)
        y_axis = alt.Axis(gridColor="rgba(148, 163, 184, 0.25)", format=",.0f", titlePadding=14, labelLimit=80)

        area = (
            alt.Chart(df_tren)
            .mark_area(
                clip=True,
                color=alt.Gradient(
                    gradient="linear",
                    stops=[
                        alt.GradientStop(color="rgba(37, 99, 235, 0.32)", offset=0),
                        alt.GradientStop(color="rgba(37, 99, 235, 0.02)", offset=1),
                    ],
                    x1=1, x2=1, y1=1, y2=0,
                ),
            )
            .encode(
                y=alt.Y("total_unit:Q", title="Unit Terjual (Satuan Dasar)", scale=y_scale, axis=y_axis),
                y2=alt.datum(y_min),
                **base_enc,
            )
        )
        line = (
            alt.Chart(df_tren)
            .mark_line(color=C_BLUE_LIGHT, strokeWidth=3)
            .encode(y=alt.Y("total_unit:Q", scale=y_scale), **base_enc)
        )
        pts = (
            alt.Chart(df_tren)
            .mark_point(size=90, filled=True, color=C_BLUE, stroke="#f8fafc", strokeWidth=2)
            .encode(y=alt.Y("total_unit:Q", scale=y_scale), **base_enc)
        )
        lbl = (
            alt.Chart(df_tren)
            .mark_text(dy=-15, fontSize=11.5, fontWeight="bold", color="#93c5fd")
            .encode(
                x=alt.X("Bulan:N", sort=bulan_order),
                y=alt.Y("total_unit:Q", scale=y_scale),
                text=alt.Text("total_unit:Q", format=",.0f"),
            )
        )
        chart_tren = (
            (area + line + pts + lbl)
            .properties(height=290, padding={"left": 12, "right": 18, "top": 20, "bottom": 10})
            .configure_view(stroke=None)
        )
        st.altair_chart(chart_tren, width="stretch")

with b2_right:
    with st.container(border=True):
        st.markdown('<p class="chart-title">Status Stok Produk</p>', unsafe_allow_html=True)
        st.markdown(
            f'<p class="chart-sub">Klasifikasi sisa stok per 30 Nov 2026 ({fmt_int(kpi["total_produk_terjual"])} produk terjual, {LABEL_JENDELA_56H})</p>',
            unsafe_allow_html=True,
        )

        donut_df = pd.DataFrame([
            {"Status": "Aman (> 14 hari)", "Jumlah": kpi["aman_total"]},
            {"Status": "Segera Restock (8–14 hari)", "Jumlah": kpi["segera_total"]},
            {"Status": "Kritis (≤ 7 hari / stok 0)", "Jumlah": kpi["kritis_total"]},
        ])
        donut_df["Persen"] = donut_df["Jumlah"] / max(kpi["total_produk_terjual"], 1) * 100
        donut_df["Legenda"] = donut_df.apply(
            lambda r: f"{r['Status']}: {fmt_int(r['Jumlah'])} ({fmt_pct(r['Persen'], 1)})", axis=1
        )
        color_scale_status = alt.Scale(domain=donut_df["Legenda"].tolist(), range=[C_GREEN, C_AMBER, C_RED])

        donut = (
            alt.Chart(donut_df)
            .mark_arc(innerRadius=68, outerRadius=106, cornerRadius=3, padAngle=0.02)
            .encode(
                theta=alt.Theta("Jumlah:Q", stack=True),
                color=alt.Color(
                    "Legenda:N",
                    scale=color_scale_status,
                    legend=alt.Legend(orient="bottom", columns=1, title=None, labelFontSize=11.5, labelLimit=300),
                ),
                tooltip=[
                    alt.Tooltip("Status:N"),
                    alt.Tooltip("Jumlah:Q", format=","),
                    alt.Tooltip("Persen:Q", title="Persentase (%)", format=".1f"),
                ],
            )
        )
        center_num = (
            alt.Chart(pd.DataFrame({"txt": [fmt_int(kpi["total_produk_terjual"])]}))
            .mark_text(fontSize=30, fontWeight="bold", color="#f8fafc", dy=-7)
            .encode(text="txt:N")
        )
        center_lbl = (
            alt.Chart(pd.DataFrame({"txt": ["Produk"]}))
            .mark_text(fontSize=12.5, color="#cbd5e1", dy=17)
            .encode(text="txt:N")
        )
        st.altair_chart(
            (donut + center_num + center_lbl)
            .properties(height=290, padding={"top": 6, "bottom": 6})
            .configure_view(stroke=None),
            width="stretch",
        )

st.markdown("<div style='height: 10px;'></div>", unsafe_allow_html=True)

# ------------------------------------------------------------------------------
# BARIS 3: TOP 10 BARANG KRITIS & TOP 10 PENYESUAIAN STOK
# ------------------------------------------------------------------------------
b3_left, b3_right = st.columns(2)

with b3_left:
    with st.container(border=True):
        st.markdown('<p class="chart-title">Top 10 Barang Kritis (Stok vs Kebutuhan 7 Hari)</p>', unsafe_allow_html=True)
        st.markdown(
            f'<p class="chart-sub">Satuan dasar (QTY × KONVERSI), jendela {LABEL_JENDELA_56H}</p>',
            unsafe_allow_html=True,
        )

        top10_k = (
            df_restock[df_restock["status"] == "Kritis"]
            .sort_values("kekurangan_7h", ascending=False)
            .head(10)
            .copy()
        )
        top10_k["Label"] = top10_k["nama_item"].apply(lambda s: rapikan_label(s, 30))
        order_k = top10_k["Label"].tolist()

        long_k = top10_k.melt(
            id_vars=["KODEITEM", "Label", "nama_item", "hari_stok"],
            value_vars=["stok_saat_ini", "kebutuhan_7h"],
            var_name="Jenis",
            value_name="Unit",
        )
        long_k["Jenis"] = long_k["Jenis"].map({
            "stok_saat_ini": "Stok Saat Ini (30 Nov)",
            "kebutuhan_7h": "Estimasi Kebutuhan 7 Hari",
        })

        chart_k10 = (
            alt.Chart(long_k)
            .mark_bar(cornerRadiusEnd=3)
            .encode(
                y=alt.Y("Label:N", sort=order_k, title=None, axis=alt.Axis(labelLimit=215, labelFontSize=11)),
                x=alt.X("Unit:Q", title="Unit (Satuan Dasar)", axis=alt.Axis(gridColor="rgba(148, 163, 184, 0.25)")),
                yOffset=alt.YOffset("Jenis:N", sort=["Stok Saat Ini (30 Nov)", "Estimasi Kebutuhan 7 Hari"]),
                color=alt.Color(
                    "Jenis:N",
                    scale=alt.Scale(
                        domain=["Stok Saat Ini (30 Nov)", "Estimasi Kebutuhan 7 Hari"],
                        range=[C_BLUE, C_RED],
                    ),
                    legend=alt.Legend(orient="top", title=None, labelFontSize=11),
                ),
                tooltip=[
                    alt.Tooltip("nama_item:N", title="Produk"),
                    alt.Tooltip("KODEITEM:N", title="Kode"),
                    alt.Tooltip("Jenis:N"),
                    alt.Tooltip("Unit:Q", format=",.1f"),
                    alt.Tooltip("hari_stok:Q", title="Sisa Hari", format=".1f"),
                ],
            )
            .properties(height=300)
            .configure_view(stroke=None)
        )
        st.altair_chart(chart_k10, width="stretch")

with b3_right:
    with st.container(border=True):
        st.markdown(
            '<p class="chart-title">Top 10 Produk Paling Sering Disesuaikan (Stok Opname / Item Keluar)</p>',
            unsafe_allow_html=True,
        )
        st.markdown(
            '<p class="chart-sub">Sumber: Mutasi_Stok_Clean.xlsx, lokasi UTM (Juni–November 2026)</p>',
            unsafe_allow_html=True,
        )

        top10_a = (
            df_audit[df_audit["total_kejadian"] > 0]
            .sort_values(["total_kejadian", "nilai_item_keluar"], ascending=[False, False])
            .head(10)
            .copy()
        )
        top10_a["Label"] = top10_a["nama_item"].apply(lambda s: rapikan_label(s, 30))
        order_a = top10_a["Label"].tolist()

        long_a = top10_a.melt(
            id_vars=["KODEITEM", "Label", "nama_item", "nilai_item_keluar"],
            value_vars=["frek_opname", "frek_item_keluar"],
            var_name="Jenis",
            value_name="Frekuensi",
        )
        long_a["Jenis"] = long_a["Jenis"].map({
            "frek_opname": "Stok Opname",
            "frek_item_keluar": "Item Keluar (Non-Penjualan)",
        })

        chart_a10 = (
            alt.Chart(long_a)
            .mark_bar(cornerRadiusEnd=3)
            .encode(
                y=alt.Y("Label:N", sort=order_a, title=None, axis=alt.Axis(labelLimit=215, labelFontSize=11)),
                x=alt.X(
                    "Frekuensi:Q",
                    title="Jumlah Kejadian",
                    axis=alt.Axis(gridColor="rgba(148, 163, 184, 0.25)", tickMinStep=1),
                ),
                color=alt.Color(
                    "Jenis:N",
                    scale=alt.Scale(
                        domain=["Stok Opname", "Item Keluar (Non-Penjualan)"],
                        range=[C_AMBER, C_RED],
                    ),
                    legend=alt.Legend(orient="top", title=None, labelFontSize=11),
                ),
                tooltip=[
                    alt.Tooltip("nama_item:N", title="Produk"),
                    alt.Tooltip("KODEITEM:N", title="Kode"),
                    alt.Tooltip("Jenis:N"),
                    alt.Tooltip("Frekuensi:Q"),
                    alt.Tooltip("nilai_item_keluar:Q", title="Nilai Item Keluar (Rp)", format=",.0f"),
                ],
            )
            .properties(height=300)
            .configure_view(stroke=None)
        )
        st.altair_chart(chart_a10, width="stretch")

# ------------------------------------------------------------------------------
# BARIS 4: TABEL DETAIL (DEFAULT TERTUTUP)
# ------------------------------------------------------------------------------
st.markdown("<div style='height: 6px;'></div>", unsafe_allow_html=True)

with st.expander("Lihat Detail Tabel Data", expanded=False):
    cari = st.text_input("Cari Kode Item atau Nama Produk:", placeholder="Ketik kata kunci, mis. SoNice, Makarizo, 899...")
    col_tbl1, col_tbl2 = st.columns(2)

    with col_tbl1:
        st.markdown(f"**Daftar Barang Kritis ({LABEL_JENDELA_56H}, satuan dasar)**")
        tbl_k = df_restock[df_restock["status"] == "Kritis"].copy()
        if cari.strip():
            kw = cari.strip().lower()
            tbl_k = tbl_k[
                tbl_k["KODEITEM"].str.lower().str.contains(kw, na=False)
                | tbl_k["nama_item"].str.lower().str.contains(kw, na=False)
            ]
        tampil_k = tbl_k[[
            "KODEITEM", "nama_item", "stok_saat_ini", "kebutuhan_7h", "kekurangan_7h", "hari_stok",
        ]].rename(columns={
            "KODEITEM": "Kode", "nama_item": "Nama Produk", "stok_saat_ini": "Stok",
            "kebutuhan_7h": "Butuh 7H", "kekurangan_7h": "Kurang", "hari_stok": "Sisa Hari",
        })
        st.dataframe(
            tampil_k, width="stretch", hide_index=True, height=300,
            column_config={
                "Stok": st.column_config.NumberColumn(format="%d"),
                "Butuh 7H": st.column_config.NumberColumn(format="%.1f"),
                "Kurang": st.column_config.NumberColumn(format="%.1f"),
                "Sisa Hari": st.column_config.NumberColumn(format="%.1f"),
            },
        )
        st.download_button(
            "Unduh CSV Barang Kritis",
            data=tampil_k.to_csv(index=False).encode("utf-8-sig"),
            file_name="barang_kritis_sunmart.csv",
            mime="text/csv",
        )

    with col_tbl2:
        st.markdown("**Daftar Prioritas Cek Fisik & Penyesuaian Stok**")
        tbl_a = df_audit[df_audit["total_kejadian"] > 0].copy()
        if cari.strip():
            kw = cari.strip().lower()
            tbl_a = tbl_a[
                tbl_a["KODEITEM"].str.lower().str.contains(kw, na=False)
                | tbl_a["nama_item"].str.lower().str.contains(kw, na=False)
            ]
        tbl_a["tgl_terakhir_str"] = tbl_a["tgl_terakhir_adj"].dt.strftime("%Y-%m-%d")
        tampil_a = tbl_a[[
            "KODEITEM", "nama_item", "frek_opname", "frek_item_keluar", "total_kejadian", "tgl_terakhir_str",
        ]].rename(columns={
            "KODEITEM": "Kode", "nama_item": "Nama Produk", "frek_opname": "Opname",
            "frek_item_keluar": "Item Keluar", "total_kejadian": "Total Kejadian",
            "tgl_terakhir_str": "Tanggal Terakhir",
        })
        st.dataframe(
            tampil_a, width="stretch", hide_index=True, height=300,
            column_config={
                "Opname": st.column_config.NumberColumn(format="%d"),
                "Item Keluar": st.column_config.NumberColumn(format="%d"),
                "Total Kejadian": st.column_config.NumberColumn(format="%d"),
            },
        )
        st.download_button(
            "Unduh CSV Prioritas Cek Fisik",
            data=tampil_a.to_csv(index=False).encode("utf-8-sig"),
            file_name="prioritas_cek_fisik_sunmart.csv",
            mime="text/csv",
        )

# ------------------------------------------------------------------------------
# BARIS 5: EKSPOR DATA UNTUK TIM FULLSTACK
# ------------------------------------------------------------------------------
KAMUS_KOLOM = [
    ("kpi.csv", "periode_mulai_jendela / periode_akhir_jendela", "Jendela 56 hari yang dipakai (YYYY-MM-DD)"),
    ("kpi.csv", "total_produk_terjual", "Jumlah produk unik yang terjual di jendela 56 hari"),
    ("kpi.csv", "kritis_total / kritis_nol / kritis_7h", "Produk Kritis; kritis_nol = stok 0; kritis_7h = sisa stok <= 7 hari"),
    ("kpi.csv", "segera_total / aman_total", "Produk Segera Restock (8-14 hari) dan Aman (>14 hari)"),
    ("kpi.csv", "total_opname / total_item_keluar / total_penyesuaian", "Jumlah kejadian STOK OPNAME, ITEM KELUAR, dan jumlah keduanya (UTM)"),
    ("kpi.csv", "total_produk_utm", "Jumlah produk yang punya mutasi di UTM"),
    ("kpi.csv", "produk_di_atas_ambang / persen_di_atas_ambang", "Produk dengan kejadian penyesuaian > 2 kali dan persennya (ambang = asumsi tim)"),
    ("kpi.csv", "total_transaksi / total_unit_dasar", "Jumlah nomor transaksi unik dan total unit terjual (QTY x KONVERSI), Jun-Nov 2026"),
    ("tren_bulanan.csv", "BULAN_KEY, total_unit, jumlah_transaksi, omzet", "Bulan (YYYY-MM), unit satuan dasar, transaksi unik, omzet (Rp)"),
    ("restock_status.csv", "KODEITEM, nama_item, satuan", "Identitas produk"),
    ("restock_status.csv", "total_unit_56h", "Total unit terjual (QTY x KONVERSI) selama 56 hari"),
    ("restock_status.csv", "rata_harian", "total_unit_56h / 56"),
    ("restock_status.csv", "kebutuhan_7h", "rata_harian x 7"),
    ("restock_status.csv", "stok_saat_ini", "Saldo stok terakhir di UTM (satuan dasar)"),
    ("restock_status.csv", "hari_stok", "stok_saat_ini / rata_harian (0 jika stok <= 0)"),
    ("restock_status.csv", "kekurangan_7h", "max(0, kebutuhan_7h - stok_saat_ini)"),
    ("restock_status.csv", "status / detail_status", "Kritis / Segera Restock / Aman beserta rinciannya"),
    ("penyesuaian_stok.csv", "frek_opname / frek_item_keluar / total_kejadian", "Jumlah kejadian STOK OPNAME, ITEM KELUAR, dan totalnya per produk"),
    ("penyesuaian_stok.csv", "nilai_item_keluar", "Nilai rupiah ITEM KELUAR (data keuangan, gunakan seperlunya)"),
    ("penyesuaian_stok.csv", "tgl_terakhir_adj", "Tanggal penyesuaian terakhir (kosong jika tidak pernah)"),
]

RUMUS_TEKS = f"""Data snapshot per {TGL_AKHIR_56H}. Jendela permintaan: {TGL_MULAI_56H} s/d {TGL_AKHIR_56H} ({JUMLAH_HARI_JENDELA} hari).
Semua satuan permintaan dan stok = satuan dasar (QTY x KONVERSI).

rata_harian   = SUM(QTY x KONVERSI) di jendela / {JUMLAH_HARI_JENDELA}
kebutuhan_7h  = rata_harian x 7
hari_stok     = stok_saat_ini / rata_harian
Kritis        : stok <= 0 atau hari_stok <= 7
Segera Restock: hari_stok > 7 dan <= 14
Aman          : hari_stok > 14
Penyesuaian   : jumlah baris mutasi UTM bertipe STOK OPNAME atau ITEM KELUAR
Ambang penyesuaian > {AMBANG_PENYESUAIAN} kali dan batas 7/14 hari = ASUMSI TIM.
"""

with st.expander("Ekspor data untuk tim FullStack", expanded=False):
    if st.button("Buat file CSV"):
        out = BASE_DIR / "data_dashboard"
        out.mkdir(exist_ok=True)
        pd.DataFrame([kpi]).to_csv(out / "kpi.csv", index=False, encoding="utf-8-sig")
        df_tren[["BULAN_KEY", "total_unit", "jumlah_transaksi", "omzet"]].to_csv(
            out / "tren_bulanan.csv", index=False, encoding="utf-8-sig"
        )
        df_restock.drop(columns=["STOKMIN_NUM"], errors="ignore").to_csv(
            out / "restock_status.csv", index=False, encoding="utf-8-sig"
        )
        a = df_audit.copy()
        a["tgl_terakhir_adj"] = a["tgl_terakhir_adj"].dt.strftime("%Y-%m-%d")
        a.to_csv(out / "penyesuaian_stok.csv", index=False, encoding="utf-8-sig")
        pd.DataFrame(KAMUS_KOLOM, columns=["file", "kolom", "arti"]).to_csv(
            out / "kamus_kolom.csv", index=False, encoding="utf-8-sig"
        )
        (out / "rumus.txt").write_text(RUMUS_TEKS, encoding="utf-8")
        st.success(f"Tersimpan di {out} (6 file)")