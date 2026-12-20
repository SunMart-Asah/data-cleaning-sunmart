"""Bandingkan daftar restock hasil Data Science (rata-rata 56 hari) dengan ekspor restock layanan AI.

Cara pakai:
1. Minta Clarence/Jeremy mengunduh Excel dari GET /restock/export (atau perintah /export di Telegram).
   Simpan di folder ini, mis. restock_ai.xlsx.
2. Jalankan sekali dulu. Skrip mencetak nama sheet dan kolom file AI.
3. Isi tiga pengaturan di bawah (SHEET_AI, KOLOM_KODE_AI, KOLOM_STATUS_AI) dan peta status, lalu jalankan lagi.
"""
from pathlib import Path
import pandas as pd

BASE = Path(__file__).resolve().parent
FILE_AI = BASE / "restock_ai.xlsx"
FILE_DS = BASE / "data_dashboard" / "restock_status.csv"

# ---- ISI SETELAH MELIHAT KOLOM FILE AI ----
SHEET_AI = None           # mis. "Restock"
KOLOM_KODE_AI = None      # mis. "kode_item"
KOLOM_STATUS_AI = None    # mis. "status"
# Peta nama status AI -> nama status DS (sesuaikan dengan isi kolom status AI)
PETA_STATUS = {"Kritis": "Kritis", "Segera restock": "Segera Restock", "Aman": "Aman"}
# --------------------------------------------

ds = pd.read_csv(FILE_DS, encoding="utf-8-sig", dtype={"KODEITEM": str})[["KODEITEM", "nama_item", "status"]]
ds = ds.rename(columns={"KODEITEM": "kode", "status": "status_ds"})

xl = pd.ExcelFile(FILE_AI)
print("Sheet di file AI:", xl.sheet_names)
if not (SHEET_AI and KOLOM_KODE_AI and KOLOM_STATUS_AI):
    for s in xl.sheet_names:
        d = xl.parse(s, nrows=3)
        print(f"\nSheet '{s}': kolom = {list(d.columns)}")
    print("\nIsi SHEET_AI, KOLOM_KODE_AI, KOLOM_STATUS_AI di bagian atas skrip, lalu jalankan lagi.")
    raise SystemExit

ai = xl.parse(SHEET_AI, dtype={KOLOM_KODE_AI: str})[[KOLOM_KODE_AI, KOLOM_STATUS_AI]]
ai.columns = ["kode", "status_ai_asli"]
ai["status_ai"] = ai["status_ai_asli"].map(PETA_STATUS).fillna(ai["status_ai_asli"])
print("\nStatus AI:", ai["status_ai_asli"].value_counts().to_dict())

m = ds.merge(ai, on="kode", how="left")
print(f"\nProduk DS: {len(ds)} | ditemukan di file AI: {m['status_ai'].notna().sum()}")

print("\nTabel silang (baris = DS, kolom = AI):")
print(pd.crosstab(m["status_ds"], m["status_ai"].fillna("TIDAK ADA DI AI")).to_string())

kritis_ds = set(m.loc[m.status_ds == "Kritis", "kode"])
kritis_ai = set(ai.loc[ai.status_ai == "Kritis", "kode"])
irisan = kritis_ds & kritis_ai
print(f"\nKritis DS: {len(kritis_ds)} | Kritis AI (semua produk): {len(kritis_ai)} | beririsan: {len(irisan)}")
if kritis_ds:
    print(f"{len(irisan) / len(kritis_ds) * 100:.1f}% produk Kritis DS juga Kritis menurut AI")

out = BASE / "hasil_analisis" / "perbandingan_ds_vs_ai.csv"
out.parent.mkdir(exist_ok=True)
m.to_csv(out, index=False, encoding="utf-8-sig")
print("\nTersimpan:", out)