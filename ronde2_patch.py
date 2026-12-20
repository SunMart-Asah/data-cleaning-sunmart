from pathlib import Path
import re
import numpy as np
import pandas as pd

BASE = Path(__file__).resolve().parent
CLEAN, OUT_C, OUT_E = BASE / "clean", BASE / "clean_v2", BASE / "export_v2"
OUT_C.mkdir(exist_ok=True); OUT_E.mkdir(exist_ok=True)

def baca(nama):
    # semua dibaca sebagai teks supaya nilai asli (nol depan, format angka) tidak berubah
    return pd.read_csv(CLEAN / nama, dtype=str, keep_default_na=False, encoding="utf-8-sig")

def num(s):
    return pd.to_numeric(s, errors="coerce")

def tulis(df, path):
    df.to_csv(path, index=False, encoding="utf-8-sig")

produk = baca("produk_clean.csv")
mt = baca("mutasi_clean.csv")
pj = baca("penjualan_clean.csv")
master = set(produk["kode_item"])
print("Terbaca:", len(produk), len(mt), len(pj))

# ---------- 1. Kode: selaraskan beda nol depan, flag kode test / tidak di master ----------
def proses_kode(df):
    df["kode_item_asli"] = df["kode_item"]
    baru = df["kode_item"].copy()
    angka = df["kode_item"].str.fullmatch(r"\d+")
    for nol in ("0", "00"):
        cand = nol + df["kode_item"]
        pakai = (~baru.isin(master)) & cand.isin(master) & angka
        baru = baru.where(~pakai, cand)
    df["kode_item"] = baru
    df["is_kode_diselaraskan"] = (baru != df["kode_item_asli"]).astype(str)
    k = df["kode_item"]
    df["is_kode_ada_di_produk"] = k.isin(master).astype(str)
    df["is_kode_tidak_di_master"] = (~k.isin(master)).astype(str)
    uji = k.str.upper().str.fullmatch(r"BRG-BARU|99999|TEST\w*")
    panjang = (k.str.len() >= 16) & (~k.isin(master))
    df["is_kode_test"] = (uji | panjang).astype(str)
    return df

pj = proses_kode(pj)
mt = proses_kode(mt)
print("Kode diselaraskan  -> penjualan:", (pj["is_kode_diselaraskan"] == "True").sum(),
      "| mutasi:", (mt["is_kode_diselaraskan"] == "True").sum())
print("Kode test          -> penjualan:", (pj["is_kode_test"] == "True").sum(),
      "| mutasi:", (mt["is_kode_test"] == "True").sum())

# ---------- 2. Penjualan: qty_bersih berdasarkan bukti subtotal ----------
q, qu = num(pj["qty"]), num(pj["qty_usulan"])
h = num(pj["harga_jual"])
pot = num(pj["potongan_persen"]).fillna(0)
sub = num(pj["subtotal"])

def cocok(subtotal, qty):
    harapan = h * qty * (1 - pot / 100)
    return (harapan > 0) & ((subtotal - harapan).abs() <= 0.05 * harapan.abs() + 1)

typo = pj["status_validasi_qty"] == "KEMUNGKINAN_TYPO"
dukung_usulan = typo & qu.notna() & cocok(sub, qu)
dukung_asli = typo & cocok(sub, q)

pj["status_qty_v2"] = np.select(
    [dukung_usulan, dukung_asli, typo],
    ["TYPO_TERBUKTI_DIKOREKSI", "BESAR_DIDUKUNG_SUBTOTAL", "TYPO_TIDAK_TERBUKTI_REVIEW"],
    default="NORMAL")
qty_bersih = q.where(~dukung_usulan, qu)
pj["qty_bersih"] = qty_bersih.round().astype("Int64").astype(str).replace("<NA>", "")

neg = pj["label_qty"] == "ERROR_TANDA_DIPERBAIKI"
pj["flag_negatif_bukti_lemah"] = (neg & ~((sub > 0) & cocok(sub, q.abs()))).astype(str)
print(pj["status_qty_v2"].value_counts().to_string())
print("Negatif diperbaiki dgn bukti lemah:", (pj["flag_negatif_bukti_lemah"] == "True").sum())

# ---------- 3. Mutasi: BARANG_RUSAK dan saldo per transisi ----------
mt["_urut"] = np.arange(len(mt))
mt["jenis_mutasi"] = mt["jenis_mutasi"].where(
    ~mt["tipe_transaksi"].str.upper().str.contains("RUSAK"), "BARANG_RUSAK")
mt["_tgl"] = pd.to_datetime(mt["tanggal"])
mt = mt.sort_values(["lokasi", "kode_item", "_tgl", "_urut"], kind="mergesort")

net = num(mt["qty_masuk"]).fillna(0) - num(mt["qty_keluar"]).fillna(0)
saldo = num(mt["saldo_qty"])
prev = saldo.groupby([mt["lokasi"], mt["kode_item"]]).shift(1)
harapan = prev + net
mt["saldo_sebelumnya"] = prev.round().astype("Int64").astype(str).replace("<NA>", "")
mt["selisih_transisi"] = (saldo - harapan).round().astype("Int64").astype(str).replace("<NA>", "")
mt["flag_saldo_transisi_tidak_cocok"] = ((saldo - harapan).abs() > 0.5).astype(str)
mt = mt.sort_values("_urut")

mt["_bad"] = mt["flag_saldo_transisi_tidak_cocok"] == "True"
print("\n% saldo tidak cocok per transisi, per jenis_mutasi:")
print((mt.groupby("jenis_mutasi")["_bad"].mean() * 100).round(1).to_string())
print("Per lokasi:")
print((mt.groupby("lokasi")["_bad"].mean() * 100).round(1).to_string())
print("Total:", round(mt["_bad"].mean() * 100, 1), "%")

mapping = mt.groupby(["tipe_transaksi", "jenis_mutasi"]).size().reset_index(name="jumlah_baris")
tulis(mapping, OUT_C / "jenis_mutasi_mapping.csv")

mt = mt.drop(columns=["_urut", "_tgl", "_bad"])

# ---------- 4. Tulis hasil ----------
tulis(produk, OUT_C / "produk_clean.csv")
tulis(mt, OUT_C / "mutasi_clean.csv")
tulis(pj, OUT_C / "penjualan_clean.csv")
tulis(pj[pj["status_validasi_qty"] != "NORMAL"], OUT_C / "anomali_qty_review_v2.csv")

# ---------- 5. Export ----------
tulis(produk, OUT_E / "produk_clean.csv")

pj["_urut"] = np.arange(len(pj))
pj["_bulan"] = pj["tanggal"].str[:7]
total = 0
for bulan, d in pj.groupby("_bulan"):
    d = d.sort_values(["waktu_transaksi", "no_transaksi", "_urut"], kind="mergesort")
    tulis(d.drop(columns=["_urut", "_bulan"]), OUT_E / f"penjualan_{bulan}.csv")
    total += len(d)
    print("penjualan", bulan, len(d))
assert total == len(pj), "Total baris penjualan bulanan tidak sama"

kolom_angka = ["konversi", "qty_masuk", "qty_keluar", "saldo_qty", "saldo_hitung", "selisih_saldo",
               "harga_pokok", "nilai_masuk", "nilai_keluar", "saldo_sebelumnya", "selisih_transisi"]
mx = mt.copy()
for c in kolom_angka:
    if c in mx.columns:
        mx[c] = num(mx[c])
mx["_urut"] = np.arange(len(mx))
mx = mx.sort_values(["tanggal", "_urut"], kind="mergesort").drop(columns="_urut")
gudang = mx[mx["dept"] == "GD2"]
mini = mx[mx["dept"] != "GD2"]
assert len(gudang) + len(mini) == len(mx), "Ada baris mutasi yang tidak masuk sheet"
with pd.ExcelWriter(OUT_E / "mutasi_stok.xlsx", engine="xlsxwriter") as w:
    for nama, d in (("Gudang", gudang), ("Minimarket", mini)):
        d.to_excel(w, sheet_name=nama, index=False)
        w.sheets[nama].freeze_panes(1, 0)
        w.sheets[nama].autofilter(0, 0, len(d), len(d.columns) - 1)
print("mutasi_stok.xlsx  Gudang:", len(gudang), "Minimarket:", len(mini))

# ---------- 6. Pemeriksaan ringan + data dictionary ----------
for nama, d in (("produk", produk), ("mutasi", mt), ("penjualan", pj)):
    ada_nan = d.isin(["nan", "NaT", "None", "inf"]).any().any()
    print(f"[{'GAGAL' if ada_nan else 'OK'}] teks nan/NaT/None/inf di {nama}")

arti = {
    "kode_item_asli": "Kode sebelum diselaraskan ke kode master (beda nol di depan).",
    "is_kode_diselaraskan": "True jika kode diubah agar cocok dengan master produk.",
    "is_kode_tidak_di_master": "True jika kode tidak ada di master produk (yatim).",
    "is_kode_test": "True jika kode uji/dummy (BRG-BARU, 99999, TEST..., kode sangat panjang). Sebaiknya dikeluarkan dari analisis.",
    "qty_bersih": "Qty yang disarankan dipakai. Memakai qty_usulan hanya jika subtotal membuktikan qty asli salah ketik.",
    "status_qty_v2": "NORMAL / TYPO_TERBUKTI_DIKOREKSI / BESAR_DIDUKUNG_SUBTOTAL (qty besar tapi sah) / TYPO_TIDAK_TERBUKTI_REVIEW.",
    "flag_negatif_bukti_lemah": "True jika qty negatif yang di-abs() tidak didukung subtotal.",
    "saldo_sebelumnya": "saldo_qty baris sebelumnya untuk produk dan lokasi yang sama.",
    "selisih_transisi": "saldo_qty dikurangi (saldo_sebelumnya + masuk - keluar).",
    "flag_saldo_transisi_tidak_cocok": "True jika selisih_transisi tidak 0. Lebih adil daripada flag kumulatif lama.",
}
with open(OUT_C / "data_dictionary.md", "w", encoding="utf-8") as f:
    f.write("# Kamus data (tambahan ronde 2)\n\nKolom lain: lihat log_cleaning.md di folder clean/.\n\n")
    f.write("| Kolom | Arti |\n|---|---|\n")
    for k, v in arti.items():
        f.write(f"| {k} | {v} |\n")
    for nama, d in (("produk_clean", produk), ("mutasi_clean", mt), ("penjualan_clean", pj)):
        f.write(f"\n## Daftar kolom {nama}\n\n" + ", ".join(d.columns.drop(["_urut", "_bulan"], errors="ignore")) + "\n")
print("Selesai. Hasil di clean_v2/ dan export_v2/")