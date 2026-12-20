from pathlib import Path
import numpy as np
import pandas as pd

BASE = Path(__file__).resolve().parent
C, OUT = BASE / "clean_v2", BASE / "hasil_analisis"
OUT.mkdir(exist_ok=True)

def baca(n):
    return pd.read_csv(C / n, dtype=str, keep_default_na=False, encoding="utf-8-sig")
def num(s):
    return pd.to_numeric(s, errors="coerce")
def tulis(df, nama):
    df.to_csv(OUT / nama, index=False, encoding="utf-8-sig")

pj, mt = baca("penjualan_clean.csv"), baca("mutasi_clean.csv")

# --- Siapkan penjualan: tanpa kode uji, pakai qty_bersih ---
pj = pj[pj["is_kode_test"] != "True"].copy()
pj["tanggal"] = pd.to_datetime(pj["tanggal"])
pj["qty"] = num(pj["qty_bersih"])
pj["subtotal"] = num(pj["subtotal"])
pj = pj[pj["qty"].notna()]
akhir = pj["tanggal"].max()
print("Penjualan dipakai:", len(pj), "| rentang:", pj["tanggal"].min().date(), "s/d", akhir.date())

# --- Q1: permintaan harian per produk ---
def rata(hari):
    d = pj[pj["tanggal"] > akhir - pd.Timedelta(days=hari)]
    return d.groupby("kode_item")["qty"].sum() / hari

total = pj.groupby("kode_item").agg(nama_item=("nama_item", "first"),
                                    total_qty=("qty", "sum"),
                                    hari_terjual=("tanggal", "nunique"))
q1 = total.join(rata(30).rename("rata_harian_30h")).join(rata(90).rename("rata_harian_90h")).fillna(0)
q1 = q1.sort_values("rata_harian_30h", ascending=False).reset_index()
tulis(q1, "q1_permintaan_harian.csv")
print("\nTop 10 permintaan harian (30 hari terakhir):")
print(q1.head(10)[["kode_item", "nama_item", "rata_harian_30h"]].to_string(index=False))

# --- Siapkan mutasi UTM ---
mt["_urut"] = np.arange(len(mt))
mt["tanggal"] = pd.to_datetime(mt["tanggal"])
utm = mt[mt["lokasi"] == "UTM"].sort_values(["tanggal", "_urut"])

# --- Q3: produk sering berselisih atau minus (di toko) ---
utm["selisih"] = utm["flag_saldo_transisi_tidak_cocok"] == "True"
utm["minus"] = utm["is_stok_minus"] == "True"
q3 = utm.groupby("kode_item").agg(nama_item=("nama_item", "first"),
                                  jumlah_mutasi=("kode_item", "size"),
                                  jumlah_selisih=("selisih", "sum"),
                                  jumlah_minus=("minus", "sum")).reset_index()
q3["persen_selisih"] = (q3["jumlah_selisih"] / q3["jumlah_mutasi"] * 100).round(1)
q3 = q3.sort_values(["jumlah_selisih", "jumlah_minus"], ascending=False)
tulis(q3, "q3_produk_sering_selisih_minus.csv")
print("\nTop 10 produk sering selisih:")
print(q3.head(10)[["kode_item", "nama_item", "jumlah_selisih", "jumlah_minus"]].to_string(index=False))

# --- Q2: risiko habis dalam 7 hari (stok terakhir di toko / permintaan harian) ---
last = utm.groupby("kode_item").tail(1)[["kode_item", "saldo_qty", "tanggal"]].copy()
last["stok_terakhir"] = num(last["saldo_qty"])
last = last.rename(columns={"tanggal": "tanggal_stok_terakhir"}).drop(columns="saldo_qty")
q2 = q1[q1["rata_harian_30h"] > 0].merge(last, on="kode_item", how="left")
q2 = q2.merge(q3[["kode_item", "persen_selisih"]], on="kode_item", how="left")
q2["hari_stok"] = np.where(q2["stok_terakhir"] > 0, q2["stok_terakhir"] / q2["rata_harian_30h"], 0).round(1)
q2["prioritas"] = np.select(
    [q2["stok_terakhir"].isna(), q2["stok_terakhir"] <= 0, q2["hari_stok"] <= 7, q2["hari_stok"] <= 14],
    ["TIDAK ADA DATA STOK", "KRITIS (stok nol/minus)", "KRITIS (<=7 hari)", "SEGERA RESTOCK (<=14 hari)"],
    default="AMAN")
q2["data_stok_perlu_diverifikasi"] = q2["persen_selisih"].fillna(0) > 30
q2 = q2.sort_values(["prioritas", "hari_stok"])
tulis(q2, "q2_risiko_habis_7_hari.csv")
print("\nJumlah produk per prioritas:")
print(q2["prioritas"].value_counts().to_string())

# --- Q4: tren bulanan ---
bln = pj.groupby(pj["tanggal"].dt.to_period("M").astype(str)).agg(
    total_qty=("qty", "sum"), jumlah_transaksi=("no_transaksi", "nunique"),
    omzet=("subtotal", "sum")).reset_index().rename(columns={"tanggal": "bulan"})
tulis(bln, "q4_tren_bulanan.csv")
print("\nTren bulanan:")
print(bln.to_string(index=False))

# --- Cek ketepatan: penjualan vs mutasi keluar (UTM) per bulan ---
mj = utm[utm["jenis_mutasi"] == "PENJUALAN"].copy()
mj["keluar"] = num(mj["qty_keluar"]).fillna(0)
mut_bln = mj.groupby(mj["tanggal"].dt.to_period("M").astype(str))["keluar"].sum()
cek = bln.set_index("bulan")[["total_qty"]].join(mut_bln.rename("qty_keluar_mutasi"))
cek["selisih_persen"] = ((cek["total_qty"] - cek["qty_keluar_mutasi"]) / cek["qty_keluar_mutasi"] * 100).round(1)
tulis(cek.reset_index(), "cek_ketepatan.csv")
print("\nCek silang penjualan vs mutasi (selisih % kecil = bagus):")
print(cek.to_string())

# --- Cek otomatis ---
print("\nCek otomatis:")
print("[%s] qty_bersih tidak ada yang negatif" % ("OK" if (pj["qty"] >= 0).all() else "GAGAL"))
print("[%s] tidak ada duplikat kode di q1" % ("OK" if q1["kode_item"].is_unique else "GAGAL"))
print("[%s] jumlah bulan = 6" % ("OK" if len(bln) == 6 else "CEK"))

# --- Grafik (opsional) ---
try:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    t = q1.head(15).iloc[::-1]
    plt.figure(figsize=(9, 6)); plt.barh(t["nama_item"].str[:35], t["rata_harian_30h"])
    plt.title("15 produk dengan permintaan harian tertinggi"); plt.tight_layout()
    plt.savefig(OUT / "grafik_top_permintaan.png", dpi=150); plt.close()
    plt.figure(figsize=(8, 4)); plt.plot(bln["bulan"], bln["total_qty"], marker="o")
    plt.title("Total qty terjual per bulan"); plt.tight_layout()
    plt.savefig(OUT / "grafik_tren_bulanan.png", dpi=150); plt.close()
    plt.figure(figsize=(7, 4)); q2["prioritas"].value_counts().plot(kind="bar")
    plt.title("Produk per prioritas restock"); plt.tight_layout()
    plt.savefig(OUT / "grafik_prioritas_restock.png", dpi=150); plt.close()
    print("Grafik tersimpan.")
except Exception as e:
    print("Grafik dilewati:", e)
print("Selesai. Hasil di hasil_analisis/")