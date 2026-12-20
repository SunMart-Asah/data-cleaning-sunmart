# -*- coding: utf-8 -*-
"""Skrip Data Cleaning IPOS 5 Toko Retail (Sun Mart).

Menjalankan investigasi ringkas (Tahap 0), standardisasi struktur (Tahap 2),
cleaning isi data (Tahap 3), validasi anomali qty, validasi silang antar tabel,
serta export hasil bersih ke folder clean/ dan export/.
"""

import re
import time
from pathlib import Path
import numpy as np
import pandas as pd

# Pengaturan tampilan pandas agar seluruh kolom terlihat saat dicetak
pd.set_option("display.max_columns", None)
pd.set_option("display.max_colwidth", None)
pd.set_option("display.width", 1000)

t_awal_skrip = time.perf_counter()

def cetak_progres(tahap: str, t_mulai: float) -> float:
    """Cetak progres singkat beserta durasi tahap dan kembalikan timestamp baru."""
    sekarang = time.perf_counter()
    print(f"[PROGRES] {tahap} (selesai dalam {sekarang - t_mulai:.2f} dtk)")
    return sekarang


# ==============================================================================
# KONFIGURASI PATH LOKAL (File mentah dibaca dari folder skrip & tidak diubah)
# ==============================================================================
BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR
OUTPUT_DIR = BASE_DIR / "clean"
EXPORT_DIR = BASE_DIR / "export"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
EXPORT_DIR.mkdir(parents=True, exist_ok=True)

FILE_PRODUK_1 = DATA_DIR / "Data Produk.xlsx"
FILE_PRODUK_2 = DATA_DIR / "Data_Produk.xlsx"
FILE_MUTASI = DATA_DIR / "Mutasi_Stok.xlsx"
FILE_PENJUALAN = DATA_DIR / "Transaksi_Penjualan.xlsx"

PLACEHOLDERS = {"", "-", "?", "N/A", "NA", "NULL", "NONE", "NAN", "nan", "None", "(lihat sistem)"}

BULAN_MAP = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "mei": 5, "may": 5,
    "jun": 6, "jul": 7, "agu": 8, "agt": 8, "ags": 8, "aug": 8,
    "sep": 9, "okt": 10, "oct": 10, "nov": 11, "des": 12, "dec": 12,
}

# Pemetaan satuan baku agar konsisten antar tabel
MAP_SATUAN = {
    "BKS.": "BKS", "BUNGKUS": "BKS",
    "BOTOL": "BTL",
    "KOTAK": "KTK",
    "KALENG": "KLG",
    "TUBE": "TUB",
    "PC": "PCS",
    "PACK": "PAK", "PAC": "PAC",
    "ROLL": "RLL",
}

# Pemetaan normalisasi tipe transaksi dan pengelompokan jenis_mutasi
MAP_TIPE_TRANSAKSI = {
    "SALDO AWAL": "SALDO AWAL", "SA": "SALDO AWAL", "SALDOAWAL": "SALDO AWAL",
    "PENJUALAN": "PENJUALAN", "JUAL": "PENJUALAN", "PJ": "PENJUALAN",
    "KASIR": "KASIR", "POS": "POS",
    "PEMBELIAN": "PEMBELIAN", "BELI": "PEMBELIAN",
    "RETUR JUAL": "RETUR JUAL", "RETUR PENJUALAN": "RETUR JUAL", "RETUR": "RETUR JUAL", "RJ": "RETUR JUAL",
    "TRANSFER MASUK": "TRANSFER MASUK", "MUTASI MASUK": "TRANSFER MASUK", "TRF MASUK": "TRANSFER MASUK", "TRANSFER IN": "TRANSFER MASUK",
    "TRANSFER KELUAR": "TRANSFER KELUAR", "MUTASI KELUAR": "TRANSFER KELUAR", "TRF KELUAR": "TRANSFER KELUAR", "TRANSFER OUT": "TRANSFER KELUAR",
    "STOK OPNAME": "STOK OPNAME", "STOCK OPNAME": "STOK OPNAME", "OPNAME": "STOK OPNAME", "SO": "STOK OPNAME",
    "ITEM KELUAR": "ITEM KELUAR", "BARANG KELUAR": "ITEM KELUAR",
    "RUSAK": "RUSAK",
}

MAP_JENIS_MUTASI = {
    "SALDO AWAL": "SALDO_AWAL",
    "PENJUALAN": "PENJUALAN",
    "KASIR": "PENJUALAN",
    "POS": "PENJUALAN",
    "PEMBELIAN": "PEMBELIAN",
    "RETUR JUAL": "RETUR",
    "TRANSFER MASUK": "MUTASI_ANTAR_LOKASI",
    "TRANSFER KELUAR": "MUTASI_ANTAR_LOKASI",
    "STOK OPNAME": "PENYESUAIAN_OPNAME",
    "ITEM KELUAR": "LAINNYA",
    "RUSAK": "LAINNYA",
}

# Kamus baku nama kolom per tabel -> snake_case
KAMUS_KOLOM_PRODUK = {
    "KODEITEM": "kode_item", "NAMAITEM": "nama_item", "JENIS": "jenis", "MEREK": "merek",
    "SATUAN1": "satuan1", "SATUAN2": "satuan2", "SATUAN3": "satuan3", "SATUAN4": "satuan4",
    "BARCODE1": "barcode1", "BARCODE2": "barcode2", "BARCODE3": "barcode3", "BARCODE4": "barcode4",
    "KONVERSI1": "konversi1", "KONVERSI2": "konversi2", "KONVERSI3": "konversi3", "KONVERSI4": "konversi4",
    "HARGAPOKOK1": "harga_pokok1", "HARGAPOKOK2": "harga_pokok2", "HARGAPOKOK3": "harga_pokok3", "HARGAPOKOK4": "harga_pokok4",
    "HARGAJUAL1": "harga_jual1", "HARGAJUAL2": "harga_jual2", "HARGAJUAL3": "harga_jual3", "HARGAJUAL4": "harga_jual4",
    "POIN1": "poin1", "POIN2": "poin2", "POIN3": "poin3", "POIN4": "poin4",
    "KOMISISALES1": "komisi_sales1", "KOMISISALES2": "komisi_sales2", "KOMISISALES3": "komisi_sales3", "KOMISISALES4": "komisi_sales4",
    "STOK": "stok", "STOKMIN": "stok_min", "TIPE": "tipe", "SERIAL": "serial",
    "RAK": "rak", "DEPT": "dept", "SUPPLIER": "supplier", "KONSINYASI": "konsinyasi",
    "SISTEMHPP": "sistem_hpp", "KETERANGAN": "keterangan", "PAJAKINCLUDE": "pajak_include",
    "SUMBER_FILE": "sumber_file",
}

KAMUS_KOLOM_MUTASI = {
    "TANGGAL": "tanggal", "NOTRANSAKSI": "no_transaksi", "TIPETRANSAKSI": "tipe_transaksi",
    "DEPT": "dept", "DEPTTUJUAN": "dept_tujuan", "KODEITEM": "kode_item", "NAMAITEM": "nama_item",
    "SATUAN": "satuan", "KONVERSI": "konversi", "QTYMASUK": "qty_masuk", "QTYKELUAR": "qty_keluar",
    "SALDOQTY": "saldo_qty", "HARGAPOKOK": "harga_pokok", "NILAIMASUK": "nilai_masuk",
    "NILAIKELUAR": "nilai_keluar", "REFERENSI": "referensi", "USER": "user", "KETERANGAN": "keterangan",
}

KAMUS_KOLOM_PENJUALAN = {
    "NOTRANSAKSI": "no_transaksi", "NO TRANS": "no_transaksi", "NO TRANSAKSI": "no_transaksi",
    "TANGGAL": "tanggal", "JAM": "jam", "TIPETRANSAKSI": "tipe_transaksi", "DEPT": "dept",
    "KODEPELANGGAN": "kode_pelanggan", "NAMAPELANGGAN": "nama_pelanggan",
    "KODESALES": "kode_sales", "USERKASIR": "user_kasir", "CARABAYAR": "cara_bayar",
    "JATUHTEMPO": "jatuh_tempo", "NOURUT": "no_urut", "NO URUT": "no_urut",
    "KODEITEM": "kode_item", "KODE ITEM": "kode_item",
    "NAMAITEM": "nama_item", "NAMA ITEM": "nama_item",
    "JENIS": "jenis", "MEREK": "merek", "SATUAN": "satuan", "KONVERSI": "konversi",
    "QTY": "qty", "JUMLAH": "qty",
    "HARGAJUAL": "harga_jual", "HARGA": "harga_jual",
    "POTONGANPERSEN": "potongan_persen", "POT%": "potongan_persen",
    "SUBTOTAL": "subtotal", "SUB TOTAL": "subtotal",
    "HARGAPOKOK": "harga_pokok", "POTONGANFAKTUR": "potongan_faktur", "PAJAK": "pajak",
    "TOTALFAKTUR": "total_faktur", "TOTAL": "total_faktur",
    "BAYARTUNAI": "bayar_tunai", "BAYARKARTU": "bayar_kartu", "NAMAKARTU": "nama_kartu",
    "KEMBALI": "kembali", "KETERANGAN": "keterangan", "SUMBER_SHEET": "sumber_sheet",
}

KOLOM_KODE_TEKS = ("kode_item", "kode_item_asli", "barcode1", "no_transaksi", "kode_pelanggan", "referensi")


# ==============================================================================
# FUNGSI BANTU UMUM (VECTORIZED)
# ==============================================================================
def bersihkan_teks(s: pd.Series, upper: bool = False) -> pd.Series:
    """Rapikan spasi/newline dan ganti nilai placeholder menjadi NaN."""
    res = s.astype("string").str.replace(r"[\r\n]+", " ", regex=True).str.strip()
    res = res.str.replace(r"\s+", " ", regex=True)
    res = res.mask(res.isin(PLACEHOLDERS))
    if upper:
        res = res.str.upper()
    return res


def normalisasi_kode(s: pd.Series) -> pd.Series:
    """Bersihkan kode item/barcode tanpa menghilangkan nol di depan."""
    res = s.astype("string").str.replace(r"[\r\n]+", "", regex=True).str.strip()
    res = res.mask(res.isin(PLACEHOLDERS))
    return res


def normalisasi_no_transaksi(s: pd.Series) -> pd.Series:
    """Bersihkan no_transaksi, ekstrak nomor jika sel korup (repr pandas), dan samakan '/' -> '-'."""
    res = s.astype("string").str.strip()
    # Tangani 234 sel korup pada sheet Nov 2026 yang berisi repr string pandas
    korup = res.str.contains(r"dtype:\s*object|Name:", case=False, na=False)
    ekstrak = res.str.extract(r"((?:KSR|PJ|RJ|TR|SA|SA2|BL|OP|IK)[-/]\d{8}[-/]\d+)", flags=re.I)[0]
    res = res.where(~korup, ekstrak)
    res = res.str.upper().str.replace("/", "-", regex=False)
    res = res.mask(res.isin(PLACEHOLDERS))
    return res


def ekstrak_brand_dari_nama(s_nama: pd.Series) -> pd.Series:
    """Ambil awalan merek sebelum karakter '_' pada nama_item tanpa menimpa merek asli."""
    ada_underscore = s_nama.str.contains("_", regex=False, na=False)
    brand = s_nama.where(ada_underscore).str.split("_", n=1).str[0].str.strip()
    return brand.mask(brand.eq("") | brand.isna())


def klasifikasi_pola_tanggal(s: pd.Series) -> pd.Series:
    """Klasifikasikan pola string tanggal sebelum parsing."""
    st = s.astype("string").str.strip()
    pola = pd.Series("LAINNYA", index=s.index, dtype="object")
    pola = pola.mask(s.isna() | st.isin(PLACEHOLDERS), "<NaN>")
    pola = pola.mask(st.str.match(r"^\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}:\d{2}(\.\d+)?$", na=False), "YYYY-MM-DD HH:MM:SS")
    pola = pola.mask(st.str.match(r"^\d{4}-\d{2}-\d{2}$", na=False), "YYYY-MM-DD")
    pola = pola.mask(st.str.match(r"^\d{1,2}/\d{1,2}/\d{4}$", na=False), "DD/MM/YYYY atau MM/DD/YYYY")
    pola = pola.mask(st.str.match(r"^\d{1,2}-\d{1,2}-\d{2}$", na=False), "DD-MM-YY")
    pola = pola.mask(st.str.match(r"^\d{1,2}\s+[A-Za-z]+\.?\s+\d{4}$", na=False), "D Mon YYYY")
    pola = pola.mask(st.str.match(r"^\d{5}(\.0+)?$", na=False), "EXCEL_SERIAL_5DIGIT")
    return pola


def parse_tanggal_konteks(
    df: pd.DataFrame,
    col_tgl: str,
    col_trx: str,
    min_date: pd.Timestamp,
    max_date: pd.Timestamp,
    col_sheet: str = None,
) -> tuple[pd.Series, pd.Series, pd.Series, pd.Series, pd.Series]:
    """Parse tanggal eksplisit per pola dan selesaikan ambiguitas berdasarkan konteks."""
    raw = df[col_tgl]
    pola_awal = klasifikasi_pola_tanggal(raw)
    st = raw.astype("string").str.strip()

    hasil = pd.Series(pd.NaT, index=df.index, dtype="datetime64[ns]")

    # 1a. Pola pasti YYYY-MM-DD[ HH:MM:SS]
    m_iso = pola_awal.isin(["YYYY-MM-DD HH:MM:SS", "YYYY-MM-DD"])
    dt_iso = pd.to_datetime(st.where(m_iso).str.slice(0, 10), format="%Y-%m-%d", errors="coerce")
    hasil = hasil.mask(m_iso & dt_iso.between(min_date, max_date), dt_iso)

    # 1b. Pola pasti D Mon YYYY (mendukung nama bulan Indonesia & Inggris)
    m_mon = pola_awal.eq("D Mon YYYY")
    if m_mon.any():
        parts_mon = st.loc[m_mon].str.extract(r"^(\d{1,2})\s+([A-Za-z]+)\.?\s+(\d{4})$")
        bulan_num = parts_mon[1].str.lower().str.slice(0, 3).map(BULAN_MAP)
        dt_mon = pd.to_datetime(
            pd.DataFrame({
                "year": pd.to_numeric(parts_mon[2], errors="coerce"),
                "month": pd.to_numeric(bulan_num, errors="coerce"),
                "day": pd.to_numeric(parts_mon[0], errors="coerce"),
            }).dropna(),
            errors="coerce",
        )
        dt_mon_valid = dt_mon[dt_mon.between(min_date, max_date)]
        hasil.loc[dt_mon_valid.index] = dt_mon_valid

    # 1c. Pola DD-MM-YY
    m_dmy2 = pola_awal.eq("DD-MM-YY")
    if m_dmy2.any():
        dt_dmy2 = pd.to_datetime(st.loc[m_dmy2], format="%d-%m-%y", errors="coerce")
        dt_dmy2_valid = dt_dmy2[dt_dmy2.between(min_date, max_date)]
        hasil.loc[dt_dmy2_valid.index] = dt_dmy2_valid

    # 1d. Serial Excel 5 digit
    m_ser = pola_awal.eq("EXCEL_SERIAL_5DIGIT")
    if m_ser.any():
        dt_ser = pd.to_datetime(
            pd.to_numeric(st.loc[m_ser], errors="coerce").astype(float),
            unit="D",
            origin="1899-12-30",
            errors="coerce",
        )
        dt_ser_valid = dt_ser[dt_ser.between(min_date, max_date)]
        hasil.loc[dt_ser_valid.index] = dt_ser_valid

    # 2. Pola slash D/M/YYYY vs M/D/YYYY (tanpa dayfirst global)
    m_slash = pola_awal.eq("DD/MM/YYYY atau MM/DD/YYYY")
    dmy = pd.to_datetime(st.where(m_slash), format="%d/%m/%Y", errors="coerce")
    mdy = pd.to_datetime(st.where(m_slash), format="%m/%d/%Y", errors="coerce")
    dmy_ok = dmy.between(min_date, max_date)
    mdy_ok = mdy.between(min_date, max_date)

    hasil = hasil.mask(m_slash & dmy_ok & ~mdy_ok, dmy)
    hasil = hasil.mask(m_slash & mdy_ok & ~dmy_ok, mdy)
    hasil = hasil.mask(m_slash & dmy_ok & (dmy == mdy), dmy)

    tgl_trx = pd.to_datetime(
        df[col_trx].astype("string").str.extract(r"(\d{8})")[0],
        format="%Y%m%d",
        errors="coerce",
    )
    tgl_trx_ok = tgl_trx.where(tgl_trx.between(min_date, max_date))

    # Prioritas (a): cocokkan dengan tanggal yang tertanam di no_transaksi
    ambigu_slash = m_slash & dmy_ok & mdy_ok & (dmy != mdy) & hasil.isna()
    hasil = hasil.mask(ambigu_slash & (dmy == tgl_trx_ok), dmy)
    hasil = hasil.mask(ambigu_slash & (mdy == tgl_trx_ok), mdy)

    # Jika ada SUMBER_SHEET bulan, cek kecocokan bulan sheet
    if col_sheet is not None and col_sheet in df.columns:
        sh_parts = df[col_sheet].astype("string").str.extract(r"([A-Za-z]+)\s+(\d{4})")
        sh_mon = sh_parts[0].str.lower().str.slice(0, 3).map(BULAN_MAP)
        sh_yr = pd.to_numeric(sh_parts[1], errors="coerce")
        dmy_sh = (dmy.dt.month == sh_mon) & (dmy.dt.year == sh_yr)
        mdy_sh = (mdy.dt.month == sh_mon) & (mdy.dt.year == sh_yr)
        sisa_slash = m_slash & hasil.isna() & dmy_ok & mdy_ok & (dmy != mdy)
        hasil = hasil.mask(sisa_slash & dmy_sh & ~mdy_sh, dmy)
        hasil = hasil.mask(sisa_slash & mdy_sh & ~dmy_sh, mdy)

    # Prioritas (b): baris tetangga yang berurutan (hanya jika tepat 1 kandidat di antara jangkar)
    sisa_slash = m_slash & hasil.isna() & dmy_ok & mdy_ok & (dmy != mdy)
    if sisa_slash.any():
        jangkar = hasil.copy()
        prev_j = jangkar.ffill()
        next_j = jangkar.bfill()
        dmy_antara = (dmy >= prev_j) & (dmy <= next_j)
        mdy_antara = (mdy >= prev_j) & (mdy <= next_j)
        hasil = hasil.mask(sisa_slash & dmy_antara & ~mdy_antara, dmy)
        hasil = hasil.mask(sisa_slash & mdy_antara & ~dmy_antara, mdy)

    # 3. Perbaikan tahun salah / konflik dengan no_transaksi (hanya jika tgl_trx_ok valid)
    tahun_salah_iso = m_iso & dt_iso.notna() & ~dt_iso.between(min_date, max_date)
    konflik_trx = hasil.notna() & tgl_trx_ok.notna() & (hasil != tgl_trx_ok)
    bisa_fix_tahun = (tahun_salah_iso | hasil.isna()) & tgl_trx_ok.notna() & raw.notna()

    perlu_fix = konflik_trx | bisa_fix_tahun
    hasil = hasil.mask(perlu_fix, tgl_trx_ok)
    diperbaiki = perlu_fix

    # 4. Tandai tanggal yang tetap tidak bisa diputuskan (tidak ditebak)
    ambigu_final = raw.notna() & ~st.isin(PLACEHOLDERS) & hasil.isna()
    return hasil, raw.astype("string"), diperbaiki, ambigu_final, pola_awal


def parse_angka_series(s: pd.Series, mode: str = "money") -> pd.Series:
    """Konversi teks angka/rupiah ke float64 secara vectorized."""
    st = s.astype("string").str.strip()
    st = st.mask(st.isin(PLACEHOLDERS))

    if mode == "qty":
        st_q = st.str.lower().replace({"lima": "5"})
        ekstrak = st_q.str.extract(r"^(-?\d+(?:[,\.]\d+)?)")[0]
        ekstrak = ekstrak.str.replace(",", ".", regex=False)
        return pd.to_numeric(ekstrak, errors="coerce")

    if mode == "percent":
        st_p = st.str.replace("%", "", regex=False).str.strip().str.replace(",", ".", regex=False)
        return pd.to_numeric(st_p, errors="coerce")

    if mode == "p1_float":
        st_f = st.str.replace(r"[^\d.\-]", "", regex=True)
        return pd.to_numeric(st_f, errors="coerce")

    has_rp = st.str.contains(r"rp", case=False, na=False)
    bersih = st.str.replace(r"(?i)rp[\s,]*", "", regex=True).str.replace(r"\s+", "", regex=True)
    bersih = bersih.str.replace(r"[^\d,.\-]", "", regex=True)

    ada_titik = bersih.str.contains(".", regex=False, na=False)
    ada_koma = bersih.str.contains(",", regex=False, na=False)

    keduanya = ada_titik & ada_koma
    pos_dot = bersih.str.rfind(".")
    pos_com = bersih.str.rfind(",")
    id_style = keduanya & (pos_com > pos_dot)
    us_style = keduanya & (pos_dot > pos_com)

    res = bersih.copy()
    res = res.mask(id_style, bersih.str.replace(".", "", regex=False).str.replace(",", ".", regex=False))
    res = res.mask(us_style, bersih.str.replace(",", "", regex=False))

    rp_titik = (~keduanya) & has_rp & ada_titik
    res = res.mask(rp_titik, res.str.replace(".", "", regex=False))

    multi_koma = (~keduanya) & (res.str.count(r",") > 1)
    koma_ribuan = (~keduanya) & (~multi_koma) & res.str.match(r"^-?\d+,\d{3}$", na=False)
    koma_desimal = (~keduanya) & ada_koma & ~multi_koma & ~koma_ribuan
    res = res.mask(multi_koma | koma_ribuan, res.str.replace(",", "", regex=False))
    res = res.mask(koma_desimal, res.str.replace(",", ".", regex=False))

    multi_titik = (~keduanya) & (~rp_titik) & (res.str.count(r"\.") > 1)
    titik_ribuan = (~keduanya) & (~rp_titik) & (~multi_titik) & res.str.match(r"^-?\d{1,3}\.\d{3}$", na=False)
    res = res.mask(multi_titik | titik_ribuan, res.str.replace(".", "", regex=False))

    return pd.to_numeric(res, errors="coerce")


def jadikan_int_jika_bulat(s: pd.Series) -> pd.Series:
    """Ubah float ke int64/Int64 jika seluruh nilai non-null merupakan bilangan bulat."""
    num = pd.to_numeric(s, errors="coerce")
    non_na = num.dropna()
    if len(non_na) > 0 and ((non_na % 1) == 0).all():
        if num.isna().any():
            return num.round().astype("Int64")
        return num.round().astype("int64")
    return num


def seragamkan_satuan(s: pd.Series) -> pd.Series:
    """Seragamkan penulisan satuan ke huruf besar baku."""
    st = bersihkan_teks(s, upper=True)
    return st.replace(MAP_SATUAN)


def cek_kolom_konstan_kosong(df: pd.DataFrame, kecuali: set = None) -> list[str]:
    """Deteksi kolom yang seluruhnya kosong atau bernilai konstan."""
    kecuali = kecuali or set()
    buang = []
    for c in df.columns:
        if c in kecuali:
            continue
        if df[c].dropna().nunique() <= 1:
            buang.append(c)
    return buang


def pilih_nama_sheet(path_excel: Path, target_sheets: list[str]) -> list[str]:
    """Baca daftar sheet Excel tanpa membaca isi data dan cocokkan target sheet."""
    daftar_sheet = pd.ExcelFile(path_excel).sheet_names
    print(f"  Daftar sheet di {path_excel.name}: {daftar_sheet}")
    terpilih = []
    peta_lower = {sh.strip().lower(): sh for sh in daftar_sheet}
    for target in target_sheets:
        if target in daftar_sheet:
            terpilih.append(target)
        elif target.strip().lower() in peta_lower:
            cocok = peta_lower[target.strip().lower()]
            print(f"  [INFO] Sheet '{target}' dipetakan ke '{cocok}'")
            terpilih.append(cocok)
    return terpilih


# ==============================================================================
# TAHAP 0: BACA DATA MENTAH LOKAL (dtype=str) & REKAM PEMETAAN KOLOM
# ==============================================================================
print("=== TAHAP 0: MEMBACA DATA MENTAH LOKAL DENGAN dtype=str ===")
t_tahap = time.perf_counter()

sheet_p1 = pilih_nama_sheet(FILE_PRODUK_1, ["Satuan"])
sheet_p2 = pilih_nama_sheet(FILE_PRODUK_2, ["Satuan"])
sheet_mutasi = pilih_nama_sheet(FILE_MUTASI, ["Mutasi UTM", "Gudang 2"])
sheet_penjualan_ada = pd.ExcelFile(FILE_PENJUALAN).sheet_names
print(f"  Daftar sheet di {FILE_PENJUALAN.name}: {sheet_penjualan_ada}")

raw_p1 = pd.read_excel(FILE_PRODUK_1, sheet_name=sheet_p1[0] if sheet_p1 else 0, skiprows=1, dtype=str)
raw_p2 = pd.read_excel(FILE_PRODUK_2, sheet_name=sheet_p2[0] if sheet_p2 else 0, skiprows=1, dtype=str)
raw_p1["SUMBER_FILE"] = "Data Produk.xlsx"
raw_p2["SUMBER_FILE"] = "Data_Produk.xlsx"
# Prioritaskan Data_Produk.xlsx karena harga pokok & harga jualnya selaras dengan mutasi & penjualan
df_produk_raw = pd.concat([raw_p2, raw_p1], ignore_index=True)

sh_utm = sheet_mutasi[0] if len(sheet_mutasi) >= 1 else "Mutasi UTM"
sh_gd2 = sheet_mutasi[1] if len(sheet_mutasi) >= 2 else "Gudang 2"
df_mutasi_utm_raw = pd.read_excel(FILE_MUTASI, sheet_name=sh_utm, skiprows=4, dtype=str)
df_mutasi_gudang_raw = pd.read_excel(FILE_MUTASI, sheet_name=sh_gd2, skiprows=1, dtype=str)

target_sheet_jual = ["Jun 2026", "Jul 2026", "Agu 2026", "Sep 2026", "Okt 2026", "Nov 2026"]
sheet_jual_baca = [sh for sh in target_sheet_jual if sh in sheet_penjualan_ada]
if len(sheet_jual_baca) != len(sheet_penjualan_ada):
    print(f"  [INFO] Membaca seluruh sheet yang tersedia di {FILE_PENJUALAN.name}: {sheet_penjualan_ada}")
    sheet_jual_baca = sheet_penjualan_ada
semua_sheet_raw = pd.read_excel(FILE_PENJUALAN, sheet_name=sheet_jual_baca, skiprows=4, dtype=str)

# Rekam pemetaan kolom asli -> nama baku untuk pemetaan_kolom.csv
daftar_pemetaan_kolom = []
for col_asli in raw_p1.columns:
    daftar_pemetaan_kolom.append({
        "tabel": "produk",
        "sumber_sheet_atau_file": "Data Produk.xlsx & Data_Produk.xlsx",
        "nama_kolom_asli": col_asli,
        "nama_kolom_baku": KAMUS_KOLOM_PRODUK.get(col_asli, col_asli.lower()),
    })
for col_asli in df_mutasi_utm_raw.columns:
    daftar_pemetaan_kolom.append({
        "tabel": "mutasi_utm",
        "sumber_sheet_atau_file": sh_utm,
        "nama_kolom_asli": col_asli,
        "nama_kolom_baku": KAMUS_KOLOM_MUTASI.get(col_asli, col_asli.lower()),
    })
for col_asli in df_mutasi_gudang_raw.columns:
    daftar_pemetaan_kolom.append({
        "tabel": "mutasi_gudang",
        "sumber_sheet_atau_file": sh_gd2,
        "nama_kolom_asli": col_asli,
        "nama_kolom_baku": KAMUS_KOLOM_MUTASI.get(col_asli, col_asli.lower()),
    })

list_penjualan = []
for nama_sheet, d_sh in semua_sheet_raw.items():
    d_tmp = d_sh.copy()
    cols_baru = []
    for col_asli in d_tmp.columns:
        col_norm = str(col_asli).strip().upper()
        col_baku = KAMUS_KOLOM_PENJUALAN.get(col_norm, col_norm.lower().replace(" ", "_"))
        cols_baru.append(col_baku)
        daftar_pemetaan_kolom.append({
            "tabel": "penjualan",
            "sumber_sheet_atau_file": nama_sheet,
            "nama_kolom_asli": col_asli,
            "nama_kolom_baku": col_baku,
        })
    d_tmp.columns = cols_baru
    d_tmp["sumber_sheet"] = nama_sheet
    list_penjualan.append(d_tmp)

df_penjualan_raw = pd.concat(list_penjualan, ignore_index=True)

log_ringkas = {
    "alasan_buang": [],
    "kolom_konstan_kosong": {},
    "catatan": [],
}

print("Shape mentah:")
print("  produk        :", df_produk_raw.shape)
print("  mutasi_utm    :", df_mutasi_utm_raw.shape)
print("  mutasi_gudang :", df_mutasi_gudang_raw.shape)
print("  penjualan     :", df_penjualan_raw.shape)
t_tahap = cetak_progres("Tahap 0 - Baca data mentah", t_tahap)


# ==============================================================================
# BAGIAN 1: CLEANING TABEL PRODUK
# ==============================================================================
print("\n=== BAGIAN 1: CLEANING TABEL PRODUK ===")
df_produk = df_produk_raw.rename(columns=KAMUS_KOLOM_PRODUK).copy()

# Buang kolom tanpa nama jika ada
unnamed_prod = [c for c in df_produk.columns if str(c).lower().startswith("unnamed")]
if unnamed_prod:
    df_produk = df_produk.drop(columns=unnamed_prod)

# Buang baris kosong total, baris header berulang ('KODEITEM'), dan kode_item kosong
mask_kosong_prod = df_produk.drop(columns=["sumber_file"]).isna().all(axis=1)
n_kosong_prod = int(mask_kosong_prod.sum())
df_produk = df_produk[~mask_kosong_prod].copy()

mask_hdr_prod = df_produk["kode_item"].astype("string").str.strip().str.upper().eq("KODEITEM")
n_hdr_prod = int(mask_hdr_prod.sum())
df_produk = df_produk[~mask_hdr_prod].copy()

mask_na_kode_prod = df_produk["kode_item"].isna()
n_na_kode_prod = int(mask_na_kode_prod.sum())
df_produk = df_produk[~mask_na_kode_prod].copy()

# Bersihkan kode_item dan barcode1 tanpa membuang nol di depan
df_produk["kode_item"] = normalisasi_kode(df_produk["kode_item"])
df_produk["barcode1"] = normalisasi_kode(df_produk["barcode1"])

# Parse angka per file (Data Produk.xlsx memakai titik desimal; Data_Produk.xlsx memakai ribuan titik)
is_p1 = df_produk["sumber_file"].eq("Data Produk.xlsx")
kolom_angka_produk = [
    "konversi1", "konversi2", "konversi3", "konversi4",
    "harga_pokok1", "harga_pokok2", "harga_pokok3", "harga_pokok4",
    "harga_jual1", "harga_jual2", "harga_jual3", "harga_jual4",
    "poin1", "poin2", "poin3", "poin4",
    "komisi_sales1", "komisi_sales2", "komisi_sales3", "komisi_sales4",
]
for col in kolom_angka_produk:
    s_p2 = parse_angka_series(df_produk[col].where(~is_p1), mode="money")
    s_p1 = parse_angka_series(df_produk[col].where(is_p1), mode="p1_float")
    df_produk[col] = s_p2.fillna(s_p1)

# Parse stok dan stok_min (termasuk teks seperti '30 pcs', 'lima', '-')
df_produk["stok"] = parse_angka_series(df_produk["stok"], mode="qty")
df_produk["stok_min"] = parse_angka_series(df_produk["stok_min"], mode="qty")
df_produk["konversi1"] = df_produk["konversi1"].fillna(1)

for col in ["konversi1", "konversi2", "konversi3", "konversi4", "stok", "stok_min"]:
    df_produk[col] = jadikan_int_jika_bulat(df_produk[col])

# Keluarkan kolom kosong/konstan dari output bersih dan catat di log
kolom_drop_prod = cek_kolom_konstan_kosong(df_produk, kecuali={"sumber_file"})
log_ringkas["kolom_konstan_kosong"]["produk"] = kolom_drop_prod
df_produk = df_produk.drop(columns=kolom_drop_prod)

stokmin_nonzero = int((df_produk["stok_min"].fillna(0) > 0).sum())
log_ringkas["catatan"].append(
    f"STOKMIN produk TIDAK semuanya 0: {stokmin_nonzero} baris sebelum dedup memiliki stok_min > 0."
)

# Seragamkan teks, merek, satuan, departemen, dan supplier
df_produk["nama_item"] = bersihkan_teks(df_produk["nama_item"])
df_produk["brand_dari_nama"] = ekstrak_brand_dari_nama(df_produk["nama_item"])
df_produk["jenis"] = bersihkan_teks(df_produk["jenis"], upper=True)
df_produk["merek"] = bersihkan_teks(df_produk["merek"])
df_produk["satuan1"] = seragamkan_satuan(df_produk["satuan1"])
df_produk["satuan2"] = seragamkan_satuan(df_produk["satuan2"])
df_produk["dept"] = bersihkan_teks(df_produk["dept"], upper=True).replace({"UTAMA": "UTM", "GD UTAMA": "UTM", "TOKO": "UTM"})
df_produk["konsinyasi"] = bersihkan_teks(df_produk["konsinyasi"], upper=True).replace({"NO": "N", "T": "N"})
df_produk["sistem_hpp"] = bersihkan_teks(df_produk["sistem_hpp"], upper=True)
df_produk["serial"] = bersihkan_teks(df_produk["serial"], upper=True)
df_produk["pajak_include"] = bersihkan_teks(df_produk["pajak_include"], upper=True).replace({"FALSE": "0", "N": "0"})
df_produk["keterangan"] = bersihkan_teks(df_produk["keterangan"])

sup_raw = df_produk["supplier"].astype("string")
df_produk["supplier_asli"] = bersihkan_teks(sup_raw)
df_produk["supplier"] = bersihkan_teks(sup_raw, upper=True)

df_supplier_map = (
    pd.DataFrame({"supplier_asli": df_produk["supplier_asli"], "supplier_bersih": df_produk["supplier"]})
    .dropna(subset=["supplier_asli"])
    .assign(jumlah_baris=1)
    .groupby(["supplier_asli", "supplier_bersih"], as_index=False)["jumlah_baris"]
    .sum()
    .sort_values(["supplier_bersih", "supplier_asli"])
    .reset_index(drop=True)
)
df_produk = df_produk.drop(columns=["supplier_asli"])

# Hapus duplikat exact & duplikat kode_item (prioritas Data_Produk.xlsx)
n_exact_dup_prod = int(df_produk.drop(columns=["sumber_file"]).duplicated().sum())
n_before_dedup_prod = len(df_produk)
df_produk = df_produk.drop_duplicates(subset=["kode_item"], keep="first").reset_index(drop=True)
n_kode_dup_prod = n_before_dedup_prod - len(df_produk)

log_ringkas["alasan_buang"].extend([
    ("produk", "Baris kosong total", n_kosong_prod),
    ("produk", "Baris header berulang ('KODEITEM')", n_hdr_prod),
    ("produk", "Baris kode_item kosong", n_na_kode_prod),
    ("produk", "Duplikat exact seluruh kolom", n_exact_dup_prod),
    ("produk", "Duplikat kode_item antar/dalam file (diprioritaskan Data_Produk.xlsx)", n_kode_dup_prod - n_exact_dup_prod),
])

# Penanda stok minus, harga jual negatif, dan kode mencurigakan tanpa menghapus data
df_produk["is_stok_minus"] = df_produk["stok"].fillna(0) < 0
df_produk["is_harga_jual_negatif"] = df_produk["harga_jual1"].fillna(0) < 0
df_produk["is_kode_non_angka"] = ~df_produk["kode_item"].str.match(r"^\d+$", na=False)
df_produk["is_kode_o_mencurigakan"] = (
    df_produk["kode_item"].str.match(r"^[0-9Oo]+$", na=False)
    & df_produk["kode_item"].str.contains(r"[Oo]", na=False)
)
df_produk["is_kode_barcode_beda_nol"] = (
    df_produk["barcode1"].notna()
    & (df_produk["kode_item"] != df_produk["barcode1"])
    & (df_produk["kode_item"].str.lstrip("0") == df_produk["barcode1"].str.lstrip("0"))
)

t_tahap = cetak_progres("Bagian 1 - Cleaning tabel produk", t_tahap)


# ==============================================================================
# BAGIAN 2 & 3: CLEANING MUTASI UTM, MUTASI GUDANG 2, & VALIDASI SALDO
# ==============================================================================
def siapkan_mutasi(df_raw: pd.DataFrame, lokasi_kode: str, tabel_label: str) -> tuple[pd.DataFrame, pd.Series]:
    """Bersihkan tabel mutasi (UTM atau Gudang 2) dan seragamkan skemanya."""
    d = df_raw.rename(columns=KAMUS_KOLOM_MUTASI).copy()
    d["lokasi"] = lokasi_kode
    if "dept" not in d.columns:
        # Sheet Gudang 2 tidak memiliki kolom DEPT dari ekspor; diisi 'GD2' dari sumber file
        d["dept"] = lokasi_kode
    if "referensi" not in d.columns:
        d["referensi"] = pd.NA

    # Buang baris kosong total, header berulang, dan kode_item kosong
    mask_kosong = d.drop(columns=["lokasi", "dept"]).isna().all(axis=1)
    n_kosong = int(mask_kosong.sum())
    d = d[~mask_kosong].copy()

    mask_hdr = d["kode_item"].astype("string").str.strip().str.upper().eq("KODEITEM")
    n_hdr = int(mask_hdr.sum())
    d = d[~mask_hdr].copy()

    mask_na_kode = d["kode_item"].isna()
    n_na_kode = int(mask_na_kode.sum())
    d = d[~mask_na_kode].reset_index(drop=True)

    # Normalisasi kode, no_transaksi, teks, satuan, dan dept
    d["kode_item"] = normalisasi_kode(d["kode_item"])
    d["no_transaksi"] = normalisasi_no_transaksi(d["no_transaksi"])
    d["nama_item"] = bersihkan_teks(d["nama_item"])
    d["brand_dari_nama"] = ekstrak_brand_dari_nama(d["nama_item"])
    d["dept"] = bersihkan_teks(d["dept"], upper=True).replace({"UTAMA": "UTM", "TOKO": "UTM"})
    d["dept_tujuan"] = bersihkan_teks(d["dept_tujuan"], upper=True)
    d["satuan"] = seragamkan_satuan(d["satuan"])
    d["referensi"] = bersihkan_teks(d["referensi"])
    d["user"] = bersihkan_teks(d["user"], upper=True)
    d["keterangan"] = bersihkan_teks(d["keterangan"])

    # Normalisasi tipe_transaksi dan pengelompokan jenis_mutasi
    tipe_norm = bersihkan_teks(d["tipe_transaksi"], upper=True).replace(MAP_TIPE_TRANSAKSI)
    d["tipe_transaksi"] = tipe_norm
    d["jenis_mutasi"] = tipe_norm.map(MAP_JENIS_MUTASI).fillna("LAINNYA")

    # Parsing tanggal eksplisit per pola dengan konteks no_transaksi
    tgl, tgl_asli, is_fix, is_amb, pola_tgl = parse_tanggal_konteks(
        d, "tanggal", "no_transaksi", pd.Timestamp("2026-06-01"), pd.Timestamp("2026-11-30")
    )
    d["tanggal"] = tgl
    d["tanggal_asli"] = tgl_asli
    d["is_tanggal_diperbaiki"] = is_fix
    d["is_tanggal_ambigu"] = is_amb

    # Parsing kolom angka & nilai rupiah
    d["konversi"] = parse_angka_series(d["konversi"], mode="qty").fillna(1)
    d["qty_masuk"] = parse_angka_series(d["qty_masuk"], mode="qty")
    d["qty_keluar"] = parse_angka_series(d["qty_keluar"], mode="qty")
    d["saldo_qty"] = parse_angka_series(d["saldo_qty"], mode="qty")
    d["harga_pokok"] = parse_angka_series(d["harga_pokok"], mode="money")
    d["nilai_masuk"] = parse_angka_series(d["nilai_masuk"], mode="money")
    d["nilai_keluar"] = parse_angka_series(d["nilai_keluar"], mode="money")

    # Isi qty_masuk/qty_keluar NaN jadi 0 hanya jika jelas bukan arah transaksi tersebut
    arah_masuk_kosong = d["qty_masuk"].isna() & (d["nilai_masuk"].isna() | (d["nilai_masuk"] == 0)) & (d["qty_keluar"].fillna(0) > 0)
    arah_keluar_kosong = d["qty_keluar"].isna() & (d["nilai_keluar"].isna() | (d["nilai_keluar"] == 0)) & (d["qty_masuk"].fillna(0) > 0)
    arah_masuk_kosong = arah_masuk_kosong | (d["qty_masuk"].isna() & (d["nilai_masuk"].fillna(0) == 0) & d["jenis_mutasi"].isin(["PENJUALAN", "MUTASI_ANTAR_LOKASI"]) & (d["qty_keluar"].notna()))
    arah_keluar_kosong = arah_keluar_kosong | (d["qty_keluar"].isna() & (d["nilai_keluar"].fillna(0) == 0) & d["jenis_mutasi"].isin(["SALDO_AWAL", "PEMBELIAN", "RETUR", "PENYESUAIAN_OPNAME"]) & (d["qty_masuk"].notna()))

    d.loc[arah_masuk_kosong, "qty_masuk"] = 0
    d.loc[arah_keluar_kosong, "qty_keluar"] = 0
    d["is_qty_mutasi_ambigu"] = d["qty_masuk"].isna() | d["qty_keluar"].isna()

    # Hitung nilai kosong yang bisa diturunkan secara matematis
    bisa_hp_masuk = d["harga_pokok"].isna() & (d["qty_masuk"].fillna(0) > 0) & (d["nilai_masuk"].fillna(0) > 0)
    d.loc[bisa_hp_masuk, "harga_pokok"] = (d.loc[bisa_hp_masuk, "nilai_masuk"] / d.loc[bisa_hp_masuk, "qty_masuk"]).round(2)
    bisa_hp_keluar = d["harga_pokok"].isna() & (d["qty_keluar"].fillna(0) > 0) & (d["nilai_keluar"].fillna(0) > 0)
    d.loc[bisa_hp_keluar, "harga_pokok"] = (d.loc[bisa_hp_keluar, "nilai_keluar"] / d.loc[bisa_hp_keluar, "qty_keluar"]).round(2)

    bisa_nm = d["nilai_masuk"].isna() & d["qty_masuk"].notna() & d["harga_pokok"].notna()
    d.loc[bisa_nm, "nilai_masuk"] = (d.loc[bisa_nm, "qty_masuk"] * d.loc[bisa_nm, "harga_pokok"]).round(2)
    bisa_nm_nol = d["nilai_masuk"].isna() & (d["qty_masuk"] == 0)
    d.loc[bisa_nm_nol, "nilai_masuk"] = 0.0

    bisa_nk = d["nilai_keluar"].isna() & d["qty_keluar"].notna() & d["harga_pokok"].notna()
    d.loc[bisa_nk, "nilai_keluar"] = (d.loc[bisa_nk, "qty_keluar"] * d.loc[bisa_nk, "harga_pokok"]).round(2)
    bisa_nk_nol = d["nilai_keluar"].isna() & (d["qty_keluar"] == 0)
    d.loc[bisa_nk_nol, "nilai_keluar"] = 0.0

    # Buang duplikat sejati setelah normalisasi
    dup_mask = d.drop(columns=["tanggal_asli"]).duplicated()
    n_dup = int(dup_mask.sum())
    d = d.loc[~dup_mask].reset_index(drop=True)

    log_ringkas["alasan_buang"].extend([
        (tabel_label, "Baris kosong total", n_kosong),
        (tabel_label, "Baris header berulang", n_hdr),
        (tabel_label, "Baris kode_item kosong", n_na_kode),
        (tabel_label, "Duplikat sejati setelah normalisasi", n_dup),
    ])
    return d, pola_tgl

print("\n=== BAGIAN 2: CLEANING TABEL MUTASI UTM ===")
df_utm, pola_tgl_utm = siapkan_mutasi(df_mutasi_utm_raw, "UTM", "mutasi_utm")
t_tahap = cetak_progres("Bagian 2 - Cleaning mutasi UTM", t_tahap)

print("\n=== BAGIAN 3: CLEANING TABEL MUTASI GUDANG 2 & VALIDASI SALDO ===")
df_gd2, pola_tgl_gd2 = siapkan_mutasi(df_mutasi_gudang_raw, "GD2", "mutasi_gudang")

kolom_mutasi_baku = [
    "tanggal", "tanggal_asli", "no_transaksi", "tipe_transaksi", "jenis_mutasi",
    "lokasi", "dept", "dept_tujuan", "kode_item", "nama_item", "brand_dari_nama",
    "satuan", "konversi", "qty_masuk", "qty_keluar", "saldo_qty",
    "harga_pokok", "nilai_masuk", "nilai_keluar", "referensi", "user", "keterangan",
    "is_tanggal_diperbaiki", "is_tanggal_ambigu", "is_qty_mutasi_ambigu",
]
df_mutasi = pd.concat([df_utm[kolom_mutasi_baku], df_gd2[kolom_mutasi_baku]], ignore_index=True)

for col in ["konversi", "qty_masuk", "qty_keluar", "saldo_qty"]:
    df_mutasi[col] = jadikan_int_jika_bulat(df_mutasi[col])

# Simpan indeks urutan asli sebelum diurutkan untuk perhitungan saldo berjalan
df_mutasi["_orig_idx"] = np.arange(len(df_mutasi))
df_mutasi["_rank_tipe"] = np.where(df_mutasi["jenis_mutasi"].eq("SALDO_AWAL"), 0, 1)
df_mutasi = df_mutasi.sort_values(
    ["kode_item", "lokasi", "tanggal", "_rank_tipe", "no_transaksi", "_orig_idx"],
    na_position="last",
).reset_index(drop=True)

# Validasi saldo berjalan per (kode_item, lokasi) tanpa menimpa saldo_qty asli
net_qty = df_mutasi["qty_masuk"].fillna(0).astype(float) - df_mutasi["qty_keluar"].fillna(0).astype(float)
df_mutasi["saldo_hitung"] = net_qty.groupby([df_mutasi["kode_item"], df_mutasi["lokasi"]]).cumsum()
df_mutasi["saldo_hitung"] = jadikan_int_jika_bulat(df_mutasi["saldo_hitung"])
df_mutasi["selisih_saldo"] = df_mutasi["saldo_qty"].astype(float) - df_mutasi["saldo_hitung"].astype(float)
df_mutasi["flag_saldo_tidak_cocok"] = df_mutasi["selisih_saldo"].abs() > 1e-6
df_mutasi["is_stok_minus"] = df_mutasi["saldo_qty"] < 0

mutasi_urutan_asli = df_mutasi["_orig_idx"].copy()
df_mutasi = df_mutasi.drop(columns=["_orig_idx", "_rank_tipe"])
t_tahap = cetak_progres("Bagian 3 - Cleaning mutasi gudang & validasi saldo", t_tahap)


# ==============================================================================
# BAGIAN 4: CLEANING TABEL TRANSAKSI PENJUALAN & VALIDASI ANOMALI QTY
# ==============================================================================
print("\n=== BAGIAN 4: CLEANING TABEL TRANSAKSI PENJUALAN ===")
df_trx = df_penjualan_raw.copy()

# Buang baris kosong total, baris subtotal harian, header berulang, dan kode_item kosong
mask_kosong_trx = df_trx.drop(columns=["sumber_sheet"]).isna().all(axis=1)
n_kosong_trx = int(mask_kosong_trx.sum())
df_trx = df_trx[~mask_kosong_trx].copy()

mask_subtotal_trx = (
    df_trx["no_transaksi"].astype("string").str.strip().str.upper().str.startswith("TOTAL", na=False)
    | df_trx["subtotal"].astype("string").str.contains("lihat sistem", case=False, na=False)
)
n_subtotal_trx = int(mask_subtotal_trx.sum())
df_trx = df_trx[~mask_subtotal_trx].copy()

mask_hdr_trx = df_trx["kode_item"].astype("string").str.strip().str.upper().isin(["KODEITEM", "KODE ITEM"])
n_hdr_trx = int(mask_hdr_trx.sum())
df_trx = df_trx[~mask_hdr_trx].copy()

mask_na_kode_trx = df_trx["kode_item"].isna()
n_na_kode_trx = int(mask_na_kode_trx.sum())
df_trx = df_trx[~mask_na_kode_trx].reset_index(drop=True)

# Keluarkan kolom konstan/kosong (pajak selalu 0)
kolom_drop_trx = cek_kolom_konstan_kosong(df_trx, kecuali={"sumber_sheet"})
log_ringkas["kolom_konstan_kosong"]["penjualan"] = kolom_drop_trx
df_trx = df_trx.drop(columns=kolom_drop_trx)

# Normalisasi nomor transaksi, kode item, nama item, dept, satuan, dan kategori
df_trx["no_transaksi"] = normalisasi_no_transaksi(df_trx["no_transaksi"])
df_trx["kode_item"] = normalisasi_kode(df_trx["kode_item"])
df_trx["nama_item"] = bersihkan_teks(df_trx["nama_item"])
df_trx["brand_dari_nama"] = ekstrak_brand_dari_nama(df_trx["nama_item"])
df_trx["dept"] = bersihkan_teks(df_trx["dept"], upper=True).replace({"UTAMA": "UTM", "TOKO": "UTM"})
df_trx["satuan"] = seragamkan_satuan(df_trx["satuan"])
df_trx["jenis"] = bersihkan_teks(df_trx["jenis"], upper=True)
df_trx["merek"] = bersihkan_teks(df_trx["merek"])
df_trx["kode_sales"] = bersihkan_teks(df_trx["kode_sales"], upper=True)
df_trx["keterangan"] = bersihkan_teks(df_trx["keterangan"])

df_trx["user_kasir"] = (
    bersihkan_teks(df_trx["user_kasir"], upper=True)
    .str.replace(r"\s+", "", regex=True)
    .replace({"KSR1": "KASIR1", "SUPERVISOR": "SPV1"})
)

df_trx["cara_bayar"] = bersihkan_teks(df_trx["cara_bayar"], upper=True).replace({
    "CASH": "TUNAI",
    "NONTUNAI": "NON TUNAI", "NON-TUNAI": "NON TUNAI",
    "E-WALLET": "NON TUNAI", "EDC": "NON TUNAI", "QRIS": "NON TUNAI", "DEBIT": "NON TUNAI",
    "TEMPO": "KREDIT", "HUTANG": "KREDIT",
})
df_trx["nama_kartu"] = bersihkan_teks(df_trx["nama_kartu"], upper=True).replace({
    "Q-RIS": "QRIS",
    "SPAY": "SHOPEEPAY",
    "DEBIT BCA": "BCA DEBIT", "BCA": "BCA DEBIT",
    "DEBIT MANDIRI": "MANDIRI DEBIT", "MANDIRI": "MANDIRI DEBIT",
    "BRI": "BRI DEBIT",
    "BNI": "BNI DEBIT",
})

df_trx["tipe_transaksi"] = bersihkan_teks(df_trx["tipe_transaksi"], upper=True).replace(MAP_TIPE_TRANSAKSI)
df_trx["jenis_mutasi"] = df_trx["tipe_transaksi"].map(MAP_JENIS_MUTASI).fillna("LAINNYA")

# Normalisasi pelanggan UMUM/MEMBER dan isi nama kosong member dari modus
df_trx["kode_pelanggan"] = normalisasi_kode(df_trx["kode_pelanggan"]).str.upper().replace({"0": "UMUM"}).fillna("UMUM")
df_trx["tipe_pelanggan"] = np.where(df_trx["kode_pelanggan"].eq("UMUM"), "UMUM", "MEMBER")
df_trx["nama_pelanggan"] = bersihkan_teks(df_trx["nama_pelanggan"]).str.title()

valid_plg = df_trx.dropna(subset=["nama_pelanggan"])
modus_plg = valid_plg.groupby("kode_pelanggan")["nama_pelanggan"].agg(lambda x: x.mode().iloc[0])
df_trx["nama_pelanggan"] = df_trx["nama_pelanggan"].fillna(df_trx["kode_pelanggan"].map(modus_plg))
df_trx.loc[df_trx["kode_pelanggan"].eq("UMUM") & df_trx["nama_pelanggan"].isna(), "nama_pelanggan"] = "Pelanggan Umum"

# Lengkapi jenis & merek yang kosong dari master produk
ref_produk = df_produk.set_index("kode_item")
df_trx["jenis"] = df_trx["jenis"].fillna(df_trx["kode_item"].map(ref_produk["jenis"]))
df_trx["merek"] = df_trx["merek"].fillna(df_trx["kode_item"].map(ref_produk["merek"]))

# Parsing tanggal kontekstual & penggabungan tanggal + jam -> waktu_transaksi
tgl_trx_parsed, tgl_trx_asli, is_fix_trx, is_amb_trx, pola_tgl_trx = parse_tanggal_konteks(
    df_trx, "tanggal", "no_transaksi", pd.Timestamp("2026-06-01"), pd.Timestamp("2026-11-30"), col_sheet="sumber_sheet"
)
df_trx["tanggal"] = tgl_trx_parsed
df_trx["tanggal_asli"] = tgl_trx_asli
df_trx["is_tanggal_diperbaiki"] = is_fix_trx
df_trx["is_tanggal_ambigu"] = is_amb_trx

df_trx["jatuh_tempo"] = pd.to_datetime(df_trx["jatuh_tempo"], format="%Y-%m-%d %H:%M:%S", errors="coerce")

jam_raw = bersihkan_teks(df_trx["jam"])
df_trx["is_jam_kosong"] = jam_raw.isna()
jam_norm = jam_raw.str.replace(".", ":", regex=False)
jam_dt = pd.to_datetime(jam_norm, format="mixed", errors="coerce")
df_trx["jam"] = jam_dt.dt.strftime("%H:%M:%S").astype("string")
td_jam = pd.to_timedelta(df_trx["jam"].fillna("00:00:00"))
df_trx["waktu_transaksi"] = df_trx["tanggal"] + td_jam

# Konversi angka qty, persen, harga, subtotal, total, dan pembayaran
df_trx["no_urut"] = jadikan_int_jika_bulat(parse_angka_series(df_trx["no_urut"], mode="qty"))
df_trx["konversi"] = jadikan_int_jika_bulat(parse_angka_series(df_trx["konversi"], mode="qty").fillna(1))
df_trx["qty"] = parse_angka_series(df_trx["qty"], mode="qty")
df_trx["potongan_persen"] = parse_angka_series(df_trx["potongan_persen"], mode="percent").fillna(0.0)

for col in ["harga_jual", "subtotal", "harga_pokok", "potongan_faktur", "total_faktur", "bayar_tunai", "bayar_kartu", "kembali"]:
    df_trx[col] = parse_angka_series(df_trx[col], mode="money")

# Hapus hanya duplikat sejati seluruh kolom penting
kolom_cek_dup_trx = [c for c in df_trx.columns if c not in {"sumber_sheet", "tanggal_asli"}]
n_dup_trx = int(df_trx.duplicated(subset=kolom_cek_dup_trx).sum())
df_trx = df_trx.drop_duplicates(subset=kolom_cek_dup_trx, keep="first").reset_index(drop=True)

log_ringkas["alasan_buang"].extend([
    ("penjualan", "Baris kosong total", n_kosong_trx),
    ("penjualan", "Baris subtotal harian ('Total ... / lihat sistem')", n_subtotal_trx),
    ("penjualan", "Baris header berulang", n_hdr_trx),
    ("penjualan", "Baris kode_item kosong", n_na_kode_trx),
    ("penjualan", "Duplikat sejati seluruh kolom penting", n_dup_trx),
])

# Penanganan qty <= 0 secara konservatif dengan bukti mutasi UTM & subtotal
df_trx["qty_asli"] = df_trx["qty"]
df_trx["label_qty"] = "NORMAL"

mut_utm_jual = df_mutasi[df_mutasi["lokasi"].eq("UTM") & df_mutasi["jenis_mutasi"].isin(["PENJUALAN", "RETUR"])].copy()
mut_per_trx = (
    mut_utm_jual.dropna(subset=["no_transaksi"])
    .groupby(["no_transaksi", "kode_item"], as_index=False)
    .agg(qty_mutasi=("qty_keluar", "sum"), satuan_mutasi=("satuan", "first"))
)
df_trx = df_trx.merge(mut_per_trx, on=["no_transaksi", "kode_item"], how="left")

is_neg = df_trx["qty"] < 0
is_retur = df_trx["jenis_mutasi"].eq("RETUR")
df_trx.loc[is_neg & is_retur, "label_qty"] = "RETUR"

qty_dari_sub = (df_trx["subtotal"] / df_trx["harga_jual"].replace(0, np.nan)).round()
bukti_tanda = (
    is_neg
    & ~is_retur
    & (df_trx["subtotal"].fillna(0) > 0)
    & ((df_trx["qty"].abs() == df_trx["qty_mutasi"]) | (df_trx["qty"].abs() == qty_dari_sub))
)
df_trx.loc[bukti_tanda, "qty"] = df_trx.loc[bukti_tanda, "qty"].abs()
df_trx.loc[bukti_tanda, "label_qty"] = "ERROR_TANDA_DIPERBAIKI"
df_trx.loc[is_neg & ~is_retur & ~bukti_tanda, "label_qty"] = "ERROR_NEGATIF"

is_nol = df_trx["qty"] == 0
bukti_nol_mut = is_nol & (df_trx["subtotal"].fillna(0) > 0) & df_trx["qty_mutasi"].between(1, 499)
df_trx.loc[bukti_nol_mut, "qty"] = df_trx.loc[bukti_nol_mut, "qty_mutasi"]
df_trx.loc[bukti_nol_mut, "label_qty"] = "NOL_DIPERBAIKI_MUTASI"

sisa_nol_sub = (df_trx["qty"] == 0) & (df_trx["subtotal"].fillna(0) > 0) & (df_trx["harga_jual"].fillna(0) > 0) & qty_dari_sub.between(1, 499)
df_trx.loc[sisa_nol_sub, "qty"] = qty_dari_sub.loc[sisa_nol_sub]
df_trx.loc[sisa_nol_sub, "label_qty"] = "NOL_DIPERBAIKI_SUBTOTAL"

df_trx.loc[(df_trx["qty"] == 0) & (df_trx["subtotal"].fillna(0) > 0), "label_qty"] = "NOL_BERNILAI"
df_trx.loc[(df_trx["qty"] == 0) & (df_trx["subtotal"].fillna(0) <= 0), "label_qty"] = "NOL_KOSONG"

df_trx["qty"] = jadikan_int_jika_bulat(df_trx["qty"])
df_trx["qty_asli"] = jadikan_int_jika_bulat(df_trx["qty_asli"])

# Validasi anomali qty terhadap mutasi UTM, harga normal, konversi satuan, & pola member
pos_qty = df_trx[df_trx["qty"] > 0].groupby("kode_item")["qty"]
stat_qty = pos_qty.agg(
    n_riwayat="size",
    q1=lambda s: s.quantile(0.25),
    q3=lambda s: s.quantile(0.75),
).reset_index()
stat_qty["iqr"] = stat_qty["q3"] - stat_qty["q1"]
stat_qty["batas_outlier"] = np.where(
    stat_qty["n_riwayat"] >= 5,
    np.maximum(stat_qty["q3"] + 3.0 * stat_qty["iqr"], 20.0),
    50.0,
)
df_trx = df_trx.merge(stat_qty[["kode_item", "n_riwayat", "batas_outlier"]], on="kode_item", how="left")
df_trx["is_outlier_qty"] = (df_trx["qty"] > df_trx["batas_outlier"]) | (df_trx["qty"] >= 500)

mut_utm_only = df_mutasi[df_mutasi["lokasi"].eq("UTM")].copy()
mut_utm_only["saldo_sebelum"] = mut_utm_only.groupby("kode_item")["saldo_qty"].shift(1).fillna(0)
mut_utm_only["_kode_lstrip"] = mut_utm_only["kode_item"].str.lstrip("0")
saldo_trx_utm = (
    mut_utm_only[mut_utm_only["jenis_mutasi"].isin(["PENJUALAN", "RETUR"])]
    .dropna(subset=["no_transaksi"])
    .groupby(["no_transaksi", "kode_item"], as_index=False)
    .agg(saldo_sebelum_mutasi=("saldo_sebelum", "first"))
)
df_trx = df_trx.merge(saldo_trx_utm, on=["no_transaksi", "kode_item"], how="left")

# Fallback pencocokan mutasi via kode tanpa nol depan jika persis tidak ketemu
mut_jual_lstrip = (
    mut_utm_only[mut_utm_only["jenis_mutasi"].isin(["PENJUALAN", "RETUR"])]
    .dropna(subset=["no_transaksi"])
    .groupby(["no_transaksi", "_kode_lstrip"], as_index=False)
    .agg(qty_mutasi_ls=("qty_keluar", "sum"), saldo_sebelum_ls=("saldo_sebelum", "first"))
)
df_trx["_kode_lstrip"] = df_trx["kode_item"].str.lstrip("0")
df_trx = df_trx.merge(mut_jual_lstrip, on=["no_transaksi", "_kode_lstrip"], how="left")
df_trx["qty_mutasi"] = df_trx["qty_mutasi"].fillna(df_trx["qty_mutasi_ls"])
df_trx["saldo_sebelum_mutasi"] = df_trx["saldo_sebelum_mutasi"].fillna(df_trx["saldo_sebelum_ls"])
df_trx = df_trx.drop(columns=["_kode_lstrip", "qty_mutasi_ls", "saldo_sebelum_ls"])

df_trx["harga_per_unit"] = np.where(df_trx["qty"] > 0, df_trx["subtotal"] / df_trx["qty"], np.nan)
harga_normal_map = (
    df_trx.loc[~df_trx["is_outlier_qty"] & (df_trx["harga_jual"] > 0)]
    .groupby(["kode_item", "satuan"])["harga_jual"]
    .median()
)
df_trx["harga_normal"] = df_trx.set_index(["kode_item", "satuan"]).index.map(harga_normal_map).to_numpy()
df_trx["harga_normal"] = df_trx["harga_normal"].fillna(df_trx["kode_item"].map(ref_produk["harga_jual1"]))
df_trx["harga_normal"] = df_trx["harga_normal"].fillna(df_trx["harga_jual"]).replace(0, np.nan)
df_trx["rasio_harga_unit"] = (df_trx["harga_per_unit"] / df_trx["harga_normal"]).astype("float64")
# Cek kemungkinan satuan konversi (qty dalam satuan terkecil sementara harga per DOS/KRT)
df_trx["rasio_harga_konversi"] = np.where(
    df_trx["konversi"] > 1,
    (df_trx["subtotal"] / ((df_trx["qty"] / df_trx["konversi"]) * df_trx["harga_normal"])).astype("float64"),
    np.nan,
)

# Hitung frekuensi pembelian besar (qty >= 20) oleh member yang sama pada item yang sama
is_beli_besar = (df_trx["tipe_pelanggan"].eq("MEMBER") & (df_trx["qty"] >= 20)).astype(int)
df_trx["n_beli_besar_pelanggan"] = np.where(
    is_beli_besar == 1,
    is_beli_besar.groupby([df_trx["kode_pelanggan"], df_trx["kode_item"]]).transform("sum"),
    0,
)
df_trx["n_baris_trx_item"] = df_trx.groupby(["no_transaksi", "kode_item"])["qty"].transform("size")

out = df_trx["is_outlier_qty"].fillna(False).to_numpy(dtype=bool)
ada_mut = df_trx["qty_mutasi"].notna().to_numpy(dtype=bool)
cocok_mut = ada_mut & (df_trx["qty_mutasi"].fillna(0) > 0).to_numpy(dtype=bool) & (
    (df_trx["qty"] - df_trx["qty_mutasi"]).abs() <= np.maximum(1.0, 0.05 * df_trx["qty_mutasi"].fillna(0))
).fillna(False).to_numpy(dtype=bool)
harga_terlalu_kecil = (df_trx["rasio_harga_unit"] < 0.2).fillna(False).to_numpy(dtype=bool)
cocok_konversi = df_trx["rasio_harga_konversi"].between(0.5, 1.5).fillna(False).to_numpy(dtype=bool)
harga_wajar = (df_trx["rasio_harga_unit"].between(0.5, 1.5).fillna(False).to_numpy(dtype=bool)) | cocok_konversi

status_val = pd.Series("NORMAL", index=df_trx.index, dtype="object")
status_val = status_val.mask(out & ~ada_mut, "TIDAK_ADA_PEMBANDING")
status_val = status_val.mask(out & ada_mut & ~cocok_mut, "TIDAK_COCOK_MUTASI")
status_val = status_val.mask(
    out & ~cocok_konversi & (
        harga_terlalu_kecil
        | (ada_mut & (df_trx["qty_mutasi"].fillna(0) > 0).to_numpy(dtype=bool) & (df_trx["qty"] >= 500).to_numpy(dtype=bool) & (df_trx["qty_mutasi"].fillna(0) < 500).to_numpy(dtype=bool))
    ),
    "KEMUNGKINAN_TYPO",
)
status_val = status_val.mask(
    out & ~status_val.isin(["KEMUNGKINAN_TYPO", "TIDAK_COCOK_MUTASI"]) & (
        ((df_trx["tipe_pelanggan"].eq("MEMBER")).to_numpy(dtype=bool) & harga_wajar)
        | (df_trx["n_beli_besar_pelanggan"] >= 2).to_numpy(dtype=bool)
    ),
    "KEMUNGKINAN_GROSIR",
)
status_val = status_val.mask(out & cocok_mut & ~status_val.eq("KEMUNGKINAN_GROSIR"), "VALID_COCOK_MUTASI")
df_trx["status_validasi_qty"] = status_val

qty_implisit = (df_trx["subtotal"] / df_trx["harga_normal"]).round()
df_trx["qty_usulan"] = np.where(
    out & df_trx["status_validasi_qty"].isin(["KEMUNGKINAN_TYPO", "TIDAK_COCOK_MUTASI"]),
    np.where(df_trx["qty_mutasi"].fillna(0) > 0, df_trx["qty_mutasi"], qty_implisit),
    np.nan,
)

kolom_review = [
    "tanggal", "no_transaksi", "sumber_sheet", "kode_pelanggan", "tipe_pelanggan",
    "kode_item", "nama_item", "satuan", "konversi", "qty", "qty_mutasi", "qty_usulan",
    "saldo_sebelum_mutasi", "harga_jual", "subtotal", "harga_per_unit", "harga_normal",
    "rasio_harga_unit", "rasio_harga_konversi", "n_beli_besar_pelanggan", "n_baris_trx_item", "status_validasi_qty",
]
df_anomali_review = df_trx.loc[out, kolom_review].sort_values(["status_validasi_qty", "qty"], ascending=[True, False]).reset_index(drop=True)
t_tahap = cetak_progres("Bagian 4 - Cleaning penjualan & validasi anomali qty", t_tahap)


# ==============================================================================
# BAGIAN 5: VALIDASI SILANG ANTAR TABEL & KELENGKAPAN PERIODE
# ==============================================================================
print("\n=== BAGIAN 5: VALIDASI SILANG ANTAR TABEL ===")
set_prod = set(df_produk["kode_item"].dropna())
set_prod_lstrip = set(df_produk["kode_item"].dropna().str.lstrip("0"))
set_bc1 = set(df_produk["barcode1"].dropna())

df_mutasi["is_kode_ada_di_produk"] = df_mutasi["kode_item"].isin(set_prod)
df_trx["is_kode_ada_di_produk"] = df_trx["kode_item"].isin(set_prod)

mut_miss = set(df_mutasi.loc[~df_mutasi["is_kode_ada_di_produk"], "kode_item"].dropna())
trx_miss = set(df_trx.loc[~df_trx["is_kode_ada_di_produk"], "kode_item"].dropna())

mut_match_lstrip = {k for k in mut_miss if k.lstrip("0") in set_prod_lstrip}
trx_match_lstrip = {k for k in trx_miss if k.lstrip("0") in set_prod_lstrip}
mut_match_bc = {k for k in (mut_miss - mut_match_lstrip) if k in set_bc1}
trx_match_bc = {k for k in (trx_miss - trx_match_lstrip) if k in set_bc1}

set_nt_trx = set(df_trx["no_transaksi"].dropna())
set_nt_utm_jual = set(mut_utm_only.loc[mut_utm_only["jenis_mutasi"].isin(["PENJUALAN", "RETUR"]), "no_transaksi"].dropna())
nt_hanya_trx = set_nt_trx - set_nt_utm_jual
nt_hanya_utm = set_nt_utm_jual - set_nt_trx

cek_nama_trx = df_trx.dropna(subset=["nama_item"]).assign(_nm=lambda x: x["kode_item"].map(ref_produk["nama_item"]))
nama_trx_beda = int((cek_nama_trx["_nm"].notna() & (cek_nama_trx["nama_item"].str.upper() != cek_nama_trx["_nm"].str.upper())).sum())
cek_sat_trx = df_trx.assign(
    _s1=lambda x: x["kode_item"].map(ref_produk["satuan1"]),
    _s2=lambda x: x["kode_item"].map(ref_produk["satuan2"]),
)
sat_trx_beda = int((cek_sat_trx["_s1"].notna() & (cek_sat_trx["satuan"] != cek_sat_trx["_s1"]) & (cek_sat_trx["satuan"] != cek_sat_trx["_s2"])).sum())

tgl_range_all = pd.date_range("2026-06-01", "2026-11-30", freq="D")
hari_trx = set(df_trx["tanggal"].dropna().dt.normalize())
hari_mut_utm = set(df_mutasi.loc[df_mutasi["lokasi"].eq("UTM"), "tanggal"].dropna().dt.normalize())
hari_bolong_trx = sorted(set(tgl_range_all) - hari_trx)
hari_bolong_utm = sorted(set(tgl_range_all) - hari_mut_utm)
trx_per_bulan = df_trx["tanggal"].dt.to_period("M").value_counts().sort_index()
trx_per_sheet = df_trx["sumber_sheet"].value_counts()

t_tahap = cetak_progres("Bagian 5 - Validasi silang antar tabel", t_tahap)


# ==============================================================================
# BAGIAN 6: FINALISASI TIPE DATA, VALIDASI AKHIR, & EXPORT SEMUA DATA
# ==============================================================================
trx_urutan_asli = pd.Series(np.arange(len(df_trx)), index=df_trx.index)
df_trx = df_trx.drop(
    columns=["n_riwayat", "batas_outlier", "qty_mutasi", "satuan_mutasi", "saldo_sebelum_mutasi",
             "harga_per_unit", "harga_normal", "rasio_harga_unit", "rasio_harga_konversi",
             "n_beli_besar_pelanggan", "n_baris_trx_item"],
    errors="ignore",
)

kat_prod = ["jenis", "merek", "satuan1", "satuan2", "dept", "supplier", "konsinyasi", "sistem_hpp", "sumber_file"]
for c in kat_prod:
    if c in df_produk.columns:
        df_produk[c] = df_produk[c].astype("category")

kat_mut = ["tipe_transaksi", "jenis_mutasi", "lokasi", "dept", "dept_tujuan", "satuan", "user"]
for c in kat_mut:
    if c in df_mutasi.columns:
        df_mutasi[c] = df_mutasi[c].astype("category")

kat_trx = ["tipe_transaksi", "jenis_mutasi", "dept", "tipe_pelanggan", "user_kasir", "cara_bayar",
           "nama_kartu", "jenis", "merek", "satuan", "sumber_sheet", "label_qty", "status_validasi_qty"]
for c in kat_trx:
    if c in df_trx.columns:
        df_trx[c] = df_trx[c].astype("category")

for col in ["kode_item", "barcode1"]:
    if col in df_produk.columns:
        df_produk[col] = df_produk[col].astype("string")
for col in ["no_transaksi", "kode_item"]:
    df_mutasi[col] = df_mutasi[col].astype("string")
    df_trx[col] = df_trx[col].astype("string")
df_trx["kode_pelanggan"] = df_trx["kode_pelanggan"].astype("string")


def hitung_pola_tanggal_sesudah(s: pd.Series) -> dict:
    """Pastikan seluruh tanggal valid sudah berada dalam satu format YYYY-MM-DD."""
    valid = s.dropna()
    return {
        "YYYY-MM-DD (datetime64)": int(len(valid)),
        "NaT": int(s.isna().sum()),
    }

print("\n" + "=" * 80)
print("VALIDASI AKHIR HASIL CLEANING")
print("=" * 80)

for nama, df_before, df_after in [
    ("produk", df_produk_raw, df_produk),
    ("mutasi (UTM + GD2)", pd.concat([df_mutasi_utm_raw, df_mutasi_gudang_raw], ignore_index=True), df_mutasi),
    ("penjualan", df_penjualan_raw, df_trx),
]:
    print(f"\n--- TABEL: {nama} ---")
    print(f"Baris/kolom sebelum : {df_before.shape} | sesudah : {df_after.shape}")
    print("Missing per kolom:")
    print(df_after.isna().sum().to_string())
    print("Tipe data tiap kolom:")
    print(df_after.dtypes.to_string())

print("\n--- DUPLIKAT SEJATI SESUDAH CLEANING ---")
print("produk (kode_item) :", df_produk.duplicated(subset=["kode_item"]).sum())
print("mutasi (all-excl-asli):", df_mutasi.drop(columns=["tanggal_asli"]).duplicated().sum())
print("penjualan (key cols):", df_trx.drop(columns=["sumber_sheet", "tanggal_asli"]).duplicated().sum())

print("\n--- RENTANG & POLA TANGGAL SEBELUM vs SESUDAH ---")
print("Mutasi UTM pola sebelum :", pola_tgl_utm.value_counts().to_dict())
print("Mutasi GD2 pola sebelum :", pola_tgl_gd2.value_counts().to_dict())
print("Mutasi pola sesudah     :", hitung_pola_tanggal_sesudah(df_mutasi["tanggal"]))
print("Mutasi rentang tanggal  :", df_mutasi["tanggal"].min(), "s/d", df_mutasi["tanggal"].max(),
      "| diperbaiki:", int(df_mutasi["is_tanggal_diperbaiki"].sum()),
      "| ambigu:", int(df_mutasi["is_tanggal_ambigu"].sum()))

print("Penjualan pola sebelum  :", pola_tgl_trx.value_counts().to_dict())
print("Penjualan pola sesudah  :", hitung_pola_tanggal_sesudah(df_trx["tanggal"]))
print("Penjualan rentang tgl   :", df_trx["tanggal"].min(), "s/d", df_trx["tanggal"].max(),
      "| diperbaiki:", int(df_trx["is_tanggal_diperbaiki"].sum()),
      "| ambigu:", int(df_trx["is_tanggal_ambigu"].sum()))

print("\n--- STOK MINUS & SALDO TIDAK COCOK ---")
print("Produk stok minus dipertahankan :", int(df_produk["is_stok_minus"].sum()))
print("Produk harga jual negatif       :", int(df_produk["is_harga_jual_negatif"].sum()))
print("Mutasi saldo minus dipertahankan:", int(df_mutasi["is_stok_minus"].sum()))
print("Mutasi saldo tidak cocok        :", int(df_mutasi["flag_saldo_tidak_cocok"].sum()))

print("\n--- STATUS VALIDASI QTY PENJUALAN ---")
print(df_trx["status_validasi_qty"].value_counts().to_string())
print("Label qty penjualan:")
print(df_trx["label_qty"].value_counts().to_string())

print("\n--- VALIDASI SILANG & PERIODE ---")
print(f"Mutasi kode tidak di produk: {len(mut_miss)} (ketemu via hapus nol depan: {len(mut_match_lstrip)}, via barcode1: {len(mut_match_bc)}, yatim murni: {len(mut_miss - mut_match_lstrip - mut_match_bc)})")
print(f"Penjualan kode tidak di produk: {len(trx_miss)} (ketemu via hapus nol depan: {len(trx_match_lstrip)}, via barcode1: {len(trx_match_bc)}, yatim murni: {len(trx_miss - trx_match_lstrip - trx_match_bc)})")
print(f"Penjualan nama_item != master: {nama_trx_beda} | satuan != satuan1/2 master: {sat_trx_beda}")
print(f"No transaksi penjualan unik: {len(set_nt_trx)} | hanya di penjualan: {len(nt_hanya_trx)} | hanya di mutasi UTM: {len(nt_hanya_utm)}")
print("Transaksi per bulan:\n", trx_per_bulan.to_string())
print("Transaksi per SUMBER_SHEET:\n", trx_per_sheet.to_string())
print("Hari bolong penjualan:", len(hari_bolong_trx), "| Hari bolong mutasi UTM:", len(hari_bolong_utm))

print("\n--- BARIS DIBUANG PER ALASAN ---")
for tbl, als, jml in log_ringkas["alasan_buang"]:
    print(f"  [{tbl}] {als}: {jml}")

t_tahap = cetak_progres("Bagian 6a - Validasi akhir", t_tahap)


def _siapkan_df_untuk_tulis(df: pd.DataFrame, untuk_excel: bool = False) -> tuple[pd.DataFrame, list[str]]:
    """Siapkan format tanggal, kode teks, qty bulat, dan deteksi teks terlarang sebelum tulis."""
    d = df.copy()
    teks_terlarang = []

    # Format kolom tanggal dan waktu secara eksplisit tanpa mengubah NaT jadi "NaT"
    for col_tgl in ("tanggal", "jatuh_tempo"):
        if col_tgl in d.columns and pd.api.types.is_datetime64_any_dtype(d[col_tgl]):
            d[col_tgl] = d[col_tgl].dt.strftime("%Y-%m-%d").astype("string")
    if "waktu_transaksi" in d.columns and pd.api.types.is_datetime64_any_dtype(d["waktu_transaksi"]):
        d["waktu_transaksi"] = d["waktu_transaksi"].dt.strftime("%Y-%m-%d %H:%M:%S").astype("string")

    # Pastikan qty bulat tidak ditulis dengan ".0"
    for col_q in ("qty", "qty_asli", "qty_masuk", "qty_keluar", "saldo_qty", "saldo_hitung", "qty_mutasi", "qty_usulan", "saldo_sebelum_mutasi"):
        if col_q in d.columns:
            d[col_q] = jadikan_int_jika_bulat(d[col_q])

    # Pastikan kolom kode bertipe teks bersih dan periksa kemunculan teks terlarang
    for col in d.columns:
        if col in KOLOM_KODE_TEKS or pd.api.types.is_string_dtype(d[col]) or d[col].dtype == object or isinstance(d[col].dtype, pd.CategoricalDtype):
            s_cek = d[col].astype("string")
            bad = s_cek.isin(["nan", "NaT", "None", "inf", "-inf"])
            if bad.any():
                teks_terlarang.append(f"{col} ({int(bad.sum())} sel)")
            if col in KOLOM_KODE_TEKS:
                d[col] = s_cek
            if untuk_excel:
                d[col] = d[col].astype(object).where(d[col].notna(), None)
        elif pd.api.types.is_bool_dtype(d[col]):
            if untuk_excel:
                d[col] = d[col].astype(object).where(d[col].notna(), None)
        elif pd.api.types.is_numeric_dtype(d[col]):
            if np.isinf(d[col].dropna().astype(float)).any():
                teks_terlarang.append(f"{col} (inf)")
            if untuk_excel:
                d[col] = d[col].astype(object).where(d[col].notna(), None)

    return d, teks_terlarang


def _tulis_csv_baku(df: pd.DataFrame, path_csv: Path, ringkasan_file: list, tgl_col: str = None) -> list[str]:
    """Tulis DataFrame ke CSV utf-8-sig tanpa index dan catat statistiknya."""
    tgl_min = str(df[tgl_col].min().date()) if tgl_col and tgl_col in df.columns and df[tgl_col].notna().any() else "-"
    tgl_max = str(df[tgl_col].max().date()) if tgl_col and tgl_col in df.columns and df[tgl_col].notna().any() else "-"
    df_out, temuan_buruk = _siapkan_df_untuk_tulis(df, untuk_excel=False)
    df_out.to_csv(path_csv, index=False, encoding="utf-8-sig", na_rep="")
    ukuran_mb = path_csv.stat().st_size / (1024 * 1024)
    ringkasan_file.append({
        "nama_file": str(path_csv.relative_to(BASE_DIR)),
        "jumlah_baris": len(df),
        "jumlah_kolom": len(df.columns),
        "ukuran_mb": round(ukuran_mb, 3),
        "tanggal_terawal": tgl_min,
        "tanggal_terakhir": tgl_max,
    })
    return temuan_buruk


def export_semua_data():
    """Export seluruh hasil cleaning di memori ke clean/ dan export/ lalu lakukan pemeriksaan ringan."""
    t_exp = time.perf_counter()
    print("\n=== BAGIAN 6b: EXPORT SEMUA DATA (clean/ & export/) ===")
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    EXPORT_DIR.mkdir(parents=True, exist_ok=True)

    ringkasan_export = []
    semua_temuan_buruk = {}

    # a. Tulis folder clean/
    df_pemetaan_kolom = pd.DataFrame(daftar_pemetaan_kolom).drop_duplicates().reset_index(drop=True)
    for df_obj, nama_csv, col_tgl in [
        (df_produk, "produk_clean.csv", None),
        (df_mutasi, "mutasi_clean.csv", "tanggal"),
        (df_trx, "penjualan_clean.csv", "tanggal"),
        (df_anomali_review, "anomali_qty_review.csv", "tanggal"),
        (df_supplier_map, "supplier_mapping.csv", None),
        (df_pemetaan_kolom, "pemetaan_kolom.csv", None),
    ]:
        bad = _tulis_csv_baku(df_obj, OUTPUT_DIR / nama_csv, ringkasan_export, tgl_col=col_tgl)
        if bad:
            semua_temuan_buruk[f"clean/{nama_csv}"] = bad

    log_lines = [
        "# Log Cleaning Data IPOS 5 - Sun Mart",
        "",
        "## 1. Ringkasan Baris & Kolom Sebelum vs Sesudah",
        f"- `produk`: {df_produk_raw.shape} -> {df_produk.shape}",
        f"- `mutasi_utm` + `mutasi_gudang` -> `mutasi`: ({df_mutasi_utm_raw.shape[0]} + {df_mutasi_gudang_raw.shape[0]} baris) -> {df_mutasi.shape}",
        f"- `penjualan`: {df_penjualan_raw.shape} -> {df_trx.shape}",
        "",
        "## 2. Baris Dibuang per Alasan",
    ]
    for tbl, als, jml in log_ringkas["alasan_buang"]:
        log_lines.append(f"- **{tbl}** — {als}: {jml} baris")

    log_lines.extend([
        "",
        "## 3. Kolom Kosong / Konstan yang Dikeluarkan dari Output Bersih",
        f"- **produk**: {log_ringkas['kolom_konstan_kosong'].get('produk', [])}",
        f"- **penjualan**: {log_ringkas['kolom_konstan_kosong'].get('penjualan', [])}",
        "- **mutasi**: Kolom `dept` yang tidak ada di ekspor `Gudang 2` diisi `'GD2'` agar skema mutasi gabungan seragam; kolom `referensi` seluruhnya kosong di `Gudang 2` tetapi dipertahankan karena terisi di `Mutasi UTM`.",
        "",
        "## 4. Keputusan Penting & Catatan Konservatif",
        "- **Prioritas Master Produk**: `Data_Produk.xlsx` diprioritaskan saat deduplikasi `kode_item` karena harga pokok dan harga jualnya cocok dengan mutasi (~88%) dan penjualan (~83%), sedangkan `Data Produk.xlsx` melengkapi ~13.400 kode item lainnya.",
        f"- **STOKMIN**: {log_ringkas['catatan'][0]}",
        "- **Stok Minus & Saldo Tidak Cocok**: Tidak di-clip ke 0 dan `saldo_qty` asli tidak ditimpa; ditandai di `is_stok_minus` dan `flag_saldo_tidak_cocok`.",
        "- **Anomali Qty**: Tidak dihapus dan `qty` asli tidak ditimpa untuk outlier >= 500/IQR; bukti perbandingan mutasi & `qty_usulan` disimpan di `anomali_qty_review.csv`.",
        "- **Nomor Transaksi Korup (Nov 2026)**: 234 sel yang berisi repr string pandas diekstrak kembali nomor transaksinya dengan regex.",
        "- **Pemisahan Pemasukan vs Non-Penjualan**: `jenis_mutasi` memisahkan `SALDO_AWAL`, `PENJUALAN`, `PEMBELIAN`, `RETUR`, `MUTASI_ANTAR_LOKASI`, `PENYESUAIAN_OPNAME`, dan `LAINNYA`.",
        f"- **Validasi Silang**: Kode produk di penjualan tidak ada di master = {len(trx_miss)} (yatim murni {len(trx_miss - trx_match_lstrip - trx_match_bc)}); no_transaksi hanya di penjualan = {len(nt_hanya_trx)}, hanya di mutasi UTM = {len(nt_hanya_utm)}.",
    ])
    log_path = OUTPUT_DIR / "log_cleaning.md"
    log_path.write_text("\n".join(log_lines), encoding="utf-8")

    # b. Tulis export/penjualan_2026-06.csv s/d penjualan_2026-11.csv
    bulan_target = ["2026-06", "2026-07", "2026-08", "2026-09", "2026-10", "2026-11"]
    df_trx_kerja = df_trx.copy()
    df_trx_kerja["_urutan_asli"] = trx_urutan_asli.to_numpy()
    periode_trx = df_trx_kerja["tanggal"].dt.strftime("%Y-%m")

    total_baris_penjualan_bulanan = 0
    error_tanggal_bulanan = []
    if df_trx_kerja["tanggal"].isna().any():
        error_tanggal_bulanan.append(f"Terdapat {int(df_trx_kerja['tanggal'].isna().sum())} baris penjualan bertanggal NaT.")
    diluar_bulan = df_trx_kerja.loc[periode_trx.notna() & ~periode_trx.isin(bulan_target)]
    if len(diluar_bulan) > 0:
        error_tanggal_bulanan.append(f"Terdapat {len(diluar_bulan)} baris penjualan di luar rentang 2026-06..2026-11.")

    for bln in bulan_target:
        sub = df_trx_kerja[periode_trx == bln].sort_values(
            ["waktu_transaksi", "no_transaksi", "_urutan_asli"],
            kind="mergesort",
            na_position="last",
        ).drop(columns=["_urutan_asli"]).reset_index(drop=True)

        if len(sub) > 0 and (sub["tanggal"].dt.strftime("%Y-%m") != bln).any():
            error_tanggal_bulanan.append(f"Terdapat tanggal di luar bulan {bln} pada penjualan_{bln}.csv.")

        nama_file_bln = f"penjualan_{bln}.csv"
        bad = _tulis_csv_baku(sub, EXPORT_DIR / nama_file_bln, ringkasan_export, tgl_col="tanggal")
        if bad:
            semua_temuan_buruk[f"export/{nama_file_bln}"] = bad
        total_baris_penjualan_bulanan += len(sub)

    # c. Tulis export/produk_clean.csv (pecah menjadi part1 & part2 jika > 50 MB)
    path_prod_exp = EXPORT_DIR / "produk_clean.csv"
    bad_prod_exp = _tulis_csv_baku(df_produk, path_prod_exp, ringkasan_export, tgl_col=None)
    if bad_prod_exp:
        semua_temuan_buruk["export/produk_clean.csv"] = bad_prod_exp

    total_baris_produk_export = len(df_produk)
    if path_prod_exp.stat().st_size > 50 * 1024 * 1024:
        path_prod_exp.unlink()
        ringkasan_export.pop()
        tengah = len(df_produk) // 2
        part1 = df_produk.iloc[:tengah].reset_index(drop=True)
        part2 = df_produk.iloc[tengah:].reset_index(drop=True)
        bad1 = _tulis_csv_baku(part1, EXPORT_DIR / "produk_clean_part1.csv", ringkasan_export, tgl_col=None)
        bad2 = _tulis_csv_baku(part2, EXPORT_DIR / "produk_clean_part2.csv", ringkasan_export, tgl_col=None)
        if bad1:
            semua_temuan_buruk["export/produk_clean_part1.csv"] = bad1
        if bad2:
            semua_temuan_buruk["export/produk_clean_part2.csv"] = bad2
        total_baris_produk_export = len(part1) + len(part2)

    # d. Tulis export/mutasi_stok.xlsx dengan 2 sheet: "Gudang" dan "Minimarket"
    df_mut_kerja = df_mutasi.copy()
    df_mut_kerja["_urutan_asli"] = mutasi_urutan_asli.to_numpy()
    kolom_mut_export = list(df_mutasi.columns)

    mask_gudang = df_mut_kerja["lokasi"].eq("GD2") | df_mut_kerja["dept"].eq("GD2")
    mask_minimarket = (~mask_gudang) & (df_mut_kerja["lokasi"].eq("UTM") | df_mut_kerja["dept"].eq("UTM"))

    df_gudang_exp = df_mut_kerja.loc[mask_gudang].sort_values(
        ["tanggal", "_urutan_asli"], kind="mergesort", na_position="last"
    )[kolom_mut_export].reset_index(drop=True)
    df_minimarket_exp = df_mut_kerja.loc[mask_minimarket].sort_values(
        ["tanggal", "_urutan_asli"], kind="mergesort", na_position="last"
    )[kolom_mut_export].reset_index(drop=True)

    total_baris_mutasi_excel = len(df_gudang_exp) + len(df_minimarket_exp)
    xlsx_path = EXPORT_DIR / "mutasi_stok.xlsx"
    batas_excel = 1_048_575
    if len(df_gudang_exp) > batas_excel or len(df_minimarket_exp) > batas_excel:
        print(
            f"[PERINGATAN] Jumlah baris mutasi melebihi batas Excel ({batas_excel}): "
            f"Gudang={len(df_gudang_exp)}, Minimarket={len(df_minimarket_exp)}. Export mutasi_stok.xlsx dilewati."
        )
    else:
        with pd.ExcelWriter(
            xlsx_path,
            engine="xlsxwriter",
            engine_kwargs={"options": {"nan_inf_to_errors": True}},
        ) as writer:
            wb = writer.book
            fmt_teks = wb.add_format({"num_format": "@"})
            fmt_int = wb.add_format({"num_format": "0"})
            fmt_float = wb.add_format({"num_format": "0.##"})

            for sheet_nm, df_sh in [("Gudang", df_gudang_exp), ("Minimarket", df_minimarket_exp)]:
                df_sh_tulis, bad_sh = _siapkan_df_untuk_tulis(df_sh, untuk_excel=True)
                if bad_sh:
                    semua_temuan_buruk[f"export/mutasi_stok.xlsx[{sheet_nm}]"] = bad_sh
                df_sh_tulis.to_excel(writer, sheet_name=sheet_nm, index=False)
                ws = writer.sheets[sheet_nm]
                ws.freeze_panes(1, 0)
                ws.autofilter(0, 0, len(df_sh_tulis), len(df_sh_tulis.columns) - 1)

                for idx_col, nm_col in enumerate(df_sh.columns):
                    if nm_col in KOLOM_KODE_TEKS:
                        ws.set_column(idx_col, idx_col, 20, fmt_teks)
                    elif nm_col in ("qty_masuk", "qty_keluar", "saldo_qty", "saldo_hitung", "konversi"):
                        ws.set_column(idx_col, idx_col, 14, fmt_int)
                    elif pd.api.types.is_bool_dtype(df_sh[nm_col]):
                        ws.set_column(idx_col, idx_col, 16)
                    elif pd.api.types.is_numeric_dtype(df_sh[nm_col]):
                        ws.set_column(idx_col, idx_col, 16, fmt_float)
                    else:
                        ws.set_column(idx_col, idx_col, 18)

                tgl_min = str(df_sh["tanggal"].min().date()) if df_sh["tanggal"].notna().any() else "-"
                tgl_max = str(df_sh["tanggal"].max().date()) if df_sh["tanggal"].notna().any() else "-"
                ringkasan_export.append({
                    "nama_file": f"export/mutasi_stok.xlsx [{sheet_nm}]",
                    "jumlah_baris": len(df_sh),
                    "jumlah_kolom": len(df_sh.columns),
                    "ukuran_mb": round(xlsx_path.stat().st_size / (1024 * 1024), 3) if xlsx_path.exists() else 0.0,
                    "tanggal_terawal": tgl_min,
                    "tanggal_terakhir": tgl_max,
                })
        # Perbarui ukuran file mutasi_stok.xlsx setelah workbook selesai ditutup
        if xlsx_path.exists():
            ukuran_xlsx = round(xlsx_path.stat().st_size / (1024 * 1024), 3)
            for item in ringkasan_export:
                if item["nama_file"].startswith("export/mutasi_stok.xlsx"):
                    item["ukuran_mb"] = ukuran_xlsx

    # Pemeriksaan ringan akhir fungsi export_semua_data()
    print("\n--- PEMERIKSAAN RINGAN HASIL EXPORT ---")
    if total_baris_penjualan_bulanan == len(df_trx):
        print(f"[OK] Total penjualan bulanan ({total_baris_penjualan_bulanan}) == penjualan_clean ({len(df_trx)})")
    else:
        print(f"[PERINGATAN] Total penjualan bulanan ({total_baris_penjualan_bulanan}) != penjualan_clean ({len(df_trx)})")

    if total_baris_produk_export == len(df_produk):
        print(f"[OK] Total produk export ({total_baris_produk_export}) == produk_clean ({len(df_produk)})")
    else:
        print(f"[PERINGATAN] Total produk export ({total_baris_produk_export}) != produk_clean ({len(df_produk)})")

    if total_baris_mutasi_excel == len(df_mutasi):
        print(f"[OK] Gudang ({len(df_gudang_exp)}) + Minimarket ({len(df_minimarket_exp)}) == mutasi_clean ({len(df_mutasi)})")
    else:
        print(f"[PERINGATAN] Gudang + Minimarket ({total_baris_mutasi_excel}) != mutasi_clean ({len(df_mutasi)})")

    if not error_tanggal_bulanan:
        print("[OK] Tidak ada tanggal di luar bulan file-nya dan tidak ada NaT.")
    else:
        for err in error_tanggal_bulanan:
            print(f"[PERINGATAN] {err}")

    if not semua_temuan_buruk:
        print("[OK] Tidak ada teks 'nan'/'NaT'/'None'/'inf' pada data hasil export.")
    else:
        print(f"[PERINGATAN] Ditemukan teks 'nan'/'NaT'/'None'/'inf': {semua_temuan_buruk}")

    print("\n--- RINGKASAN FILE HASIL EXPORT ---")
    df_ringkas_export = pd.DataFrame(ringkasan_export)
    print(df_ringkas_export.to_string(index=False))

    cetak_progres("Bagian 6b - Export semua data", t_exp)
    print(f"\nTotal waktu eksekusi skrip: {time.perf_counter() - t_awal_skrip:.2f} dtk")


export_semua_data()
