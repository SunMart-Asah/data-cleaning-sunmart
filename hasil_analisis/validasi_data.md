# Laporan Validasi & Audit Data — Minimarket Sun Mart

> **Tanggal Audit:** 2026-12-19 01:32:52  
> **Sumber Data Bersih Utama (Eksklusif):** `export_v2/Data_Produk_Clean.xlsx`, `export_v2/Mutasi_Stok_Clean.xlsx`, `export_v2/Transaksi_Penjualan_Clean.xlsx`  
> **Data Mentah Pembanding:** `Data Produk.xlsx`, `Data_Produk.xlsx`, `Mutasi_Stok.xlsx`, `Transaksi_Penjualan.xlsx` (root folder)  
> **Skrip Pipeline yang Ditinjau:** `cleaning_data_project_dicoding.py` dan `ronde2_patch.py`

---

## 1. Ringkasan Teknis Masalah Data Kotor & Tahapan Data Cleaning

Berdasarkan peninjauan kode sumber `cleaning_data_project_dicoding.py` (Ronde 1) dan `ronde2_patch.py` (Ronde 2), berikut adalah masalah kualitas data mentah IPOS 5 yang ditemukan beserta penanganan teknisnya:

| Area Pembersihan | Masalah pada Data Mentah | Penanganan Teknis di Pipeline |
|---|---|---|
| **Baris Noise & Duplikat** | Baris kosong total, baris header berulang (`KODEITEM`), baris subtotal harian (`Total ... / lihat sistem`), serta duplikat exact & duplikat `kode_item` antar-file master (`Data Produk.xlsx` vs `Data_Produk.xlsx`). | Menghapus baris kosong, header berulang, dan subtotal harian sebelum deduplikasi. Pada master produk, `Data_Produk.xlsx` diprioritaskan karena kecocokan harga pokok & jualnya tinggi terhadap transaksi (~83%) dan mutasi (~88%). Duplikat sejati pada mutasi & penjualan dibuang setelah normalisasi kolom. |
| **Missing Value & Placeholder** | Nilai kosong direpresentasikan tidak seragam (`-`, `?`, `N/A`, `NA`, `NULL`, `(lihat sistem)`), nama pelanggan member kosong, `jenis`/`merek` kosong di penjualan, `qty_masuk`/`qty_keluar` kosong sepihak, serta nilai rupiah/harga pokok dapat diturunkan. | Semua placeholder diseragamkan ke `NaN`. `qty_masuk`/`qty_keluar` diisi `0` hanya jika arah transaksi jelas. `harga_pokok`, `nilai_masuk`, dan `nilai_keluar` diturunkan secara matematis bila komponen lainnya tersedia. Nama pelanggan member dilengkapi dari modus `kode_pelanggan`, sedangkan `jenis`/`merek` dilengkapi dari master produk. Kolom kosong/konstan dikeluarkan (`pajak`, kolom level 3–4 yang kosong). |
| **Standarisasi Format Tanggal** | Tanggal bercampur 6 pola: `YYYY-MM-DD HH:MM:SS`, `YYYY-MM-DD`, `DD/MM/YYYY` vs `MM/DD/YYYY`, `DD-MM-YY`, `D Mon YYYY` (ID/EN), dan serial Excel 5 digit; terdapat konflik tahun/hari dengan nomor transaksi. | Parsing eksplisit per pola tanpa `dayfirst=True` global (`parse_tanggal_konteks`). Ambiguitas slash diselesaikan berurutan melalui (a) tanggal tertanam pada `no_transaksi`, (b) bulan pada `sumber_sheet`, dan (c) jangkar baris tetangga. Hasil diseragamkan ke `YYYY-MM-DD` dengan flag `is_tanggal_diperbaiki` & `is_tanggal_ambigu`. |
| **Standarisasi Kode Produk & Transaksi** | Nol di depan (`leading zero`) berisiko hilang, spasi/newline berlebih, separator nomor transaksi `/` vs `-`, 234 sel `no_transaksi` Nov 2026 korup berisi `repr` string pandas, serta beda nol depan antara transaksi dan master. | Semua kode dibaca sebagai `dtype=str`. Regex mengekstrak kembali 234 `no_transaksi` korup dan menyeragamkan `/` → `-`. Di `ronde2_patch.py`, kode numerik yang beda 1–2 nol di depan diselaraskan ke master (`is_kode_diselaraskan`), kode yatim ditandai (`is_kode_tidak_di_master`), dan kode dummy/uji (`BRG-BARU`, `99999`, `TEST*`, kode panjang ≥16 non-master) ditandai (`is_kode_test`). |
| **Standarisasi Teks & Pemetaan Jenis Mutasi** | Penulisan satuan (`BUNGKUS`/`BKS.`, `BOTOL`/`BTL`, `PC`/`PCS`), `dept` (`UTAMA`/`TOKO` → `UTM`), `cara_bayar`, `nama_kartu`, `user_kasir`, dan `tipe_transaksi` tidak seragam. | Seluruh nilai diseragamkan ke kamus baku. `tipe_transaksi` dipetakan ke `jenis_mutasi`: `SALDO_AWAL`, `PENJUALAN` (`PENJUALAN`/`KASIR`/`POS`), `PEMBELIAN`, `RETUR`, `MUTASI_ANTAR_LOKASI`, `PENYESUAIAN_OPNAME`, dan `LAINNYA`. Pada `ronde2_patch.py`, tipe `RUSAK` dipisahkan khusus menjadi `BARANG_RUSAK` (39 baris pada `clean_v2/`). |
| **Pemisahan Anomali Kuantitas & Saldo** | Terdapat `qty` negatif, `qty = 0`, serta outlier `qty` tinggi (≥ 500 atau > Q3 + 3×IQR) dan catatan `saldo_qty` negatif / tidak konsisten. | Bersifat konservatif: nilai asli disimpan di `qty_asli` dan `saldo_qty` tidak di-clip ke 0. `qty` negatif diklasifikasikan (`RETUR`, `ERROR_TANDA_DIPERBAIKI`, `ERROR_NEGATIF`). Outlier dibandingkan dengan mutasi UTM & rasio harga normal (`KEMUNGKINAN_TYPO`, `KEMUNGKINAN_GROSIR`, `VALID_COCOK_MUTASI`). Di `ronde2_patch.py`, dibentuk `qty_bersih` (koreksi ke `qty_usulan` hanya bila terbukti subtotal) dan validasi saldo transisi `flag_saldo_transisi_tidak_cocok` (lebih adil dibanding kumulatif). |

---

## 2. Perbandingan Metrik Sebelum vs Sesudah Cleaning

Tabel berikut membandingkan file Excel mentah di root folder dengan **3 file Excel `_Clean` di `export_v2/`**:

| Tabel | Sumber Sebelum Cleaning | Baris Sebelum | Baris Sesudah (`_Clean.xlsx`) | Selisih Baris | Kolom Sebelum → Sesudah | Duplikat Exact Sebelum | Duplikat Exact Sesudah | Duplikat Key / `KODEITEM` (Sebelum → Sesudah) | Total Sel Missing / NaN (Sebelum → Sesudah) | Kolom Bermissing (Sebelum → Sesudah) |
|---|---|---|---|---|---|---|---|---|---|---|
| **Produk (ref tunggal)** | `Data_Produk.xlsx` | 10.311 | 10.000 | -311 | 43 → 43 | 159 | 0 | 309 → 0 | 81.934 (18,48%) → 74.910 (17,42%) | 43 → 8 |
| **Produk (gabungan mentah)** | `Data_Produk.xlsx` + `Data Produk.xlsx` | 33.675 | 10.000 | -23.675 | 43 → 43 | - | 0 | 10.273 → 0 | 279.229 (19,28%) → 74.910 (17,42%) | 43 → 8 |
| **Mutasi Stok (UTM + GD2)** | `Mutasi_Stok.xlsx` (147.356 + 12.868) | 160.224 | 159.568 | -656 | 18 → 18 | 1.275 | 0 | - | 212.267 (7,36%) → 181.708 (6,33%) | 18 → 2 |
| **Transaksi Penjualan** | `Transaksi_Penjualan.xlsx` (6 sheet) | 129.545 | 127.985 | -1.560 | 41 → 31 | 1.500 | 0 | - | 1.838.589 (34,62%) → 442.978 (11,17%) | 41 → 4 |

### Rincian Kualitas & Anomali Data Mentah vs `_Clean.xlsx`

| Indikator Kualitas | Data Mentah (Root Folder) | Data Bersih (`export_v2/*_Clean.xlsx`) |
|---|---|---|
| Baris kosong total (Produk / Mutasi UTM / Penjualan) | 8 / 6 / 30 | 0 / 0 / 0 |
| Baris header berulang (`KODEITEM`) di Produk | 3 | 0 |
| Baris subtotal harian (`TOTAL...`) di Penjualan | 59 | 0 |
| Sel `NOTRANSAKSI` korup (`dtype: object` / `Name:`) | 234 | 0 |
| Tanggal gagal parse otomatis / `NaT` (tanpa parser kontekstual) | 1.457 / 45.693 | 0 / 0 |
| Penjualan `QTY < 0` / `QTY = 0` / `QTY ≥ 500` | 331 / 65 / 189 | 0 / 0 / 0 (rentang `QTY`: 1–19) |
| Penjualan `QTY` non-numerik (teks) | 784 | 0 |
| Mutasi UTM `SALDOQTY < 0` (stok minus) | 61 kejadian | 0 kejadian |
| Mutasi UTM saldo transisi tidak cocok | 14.210 / 147.350 (10,36%) | 0 / 146.806 (0,00%) |
| Rentang tanggal aktif | 2026-06-01 s/d 2026-11-30 (bercampur format) | 2026-06-01 s/d 2026-11-30 (seragam ISO) |

> **Catatan Penting Mengenai Perbedaan Sumber `export_v2/*_Clean.xlsx` vs `clean_v2/*.csv`:**  
> 1. Pada `export_v2/Data_Produk_Clean.xlsx`, terdapat **10.000 produk unik** (sesuai `Data_Produk.xlsx` setelah deduplikasi, `DEPT = UTM`), berbeda dengan `clean_v2/produk_clean.csv` (23.400 baris gabungan `Data_Produk.xlsx` + `Data Produk.xlsx`). Seluruh 9.623 `KODEITEM` yang terjual di `Transaksi_Penjualan_Clean.xlsx` tercatat **100% ada** di `Data_Produk_Clean.xlsx`.  
> 2. Pada `export_v2/Mutasi_Stok_Clean.xlsx` (diurutkan per `DEPT`, `KODEITEM`, `TANGGAL`, urutan asli file), seluruh transisi saldo sudah **100% cocok** (0,00% selisih, 0 kejadian stok minus), dan `STOK` pada `Data_Produk_Clean.xlsx` cocok persis dengan `SALDOQTY` terakhir UTM untuk **9.975 / 9.975 produk (100%)**.  
> 3. Angka ketidakcocokan saldo **~17% (17,28%)** dan **60 kejadian stok minus pada 42 produk** yang tercantum pada ringkasan `README.md` lama dan `hasil_analisis/q3_produk_sering_selisih_minus.csv` berasal dari output pipeline konservatif `clean_v2/mutasi_clean.csv` (yang **mempertahankan** `saldo_qty` asli dari file mentah `Mutasi_Stok.xlsx` tanpa rekonsiliasi ulang).  
> 4. Untuk konsistensi dan transparansi penuh, seluruh perhitungan pada laporan ini dan `dashboard_sunmart.py` menggunakan **hanya 3 file Excel `_Clean` di `export_v2/`** dan menampilkan angka faktual dari ketiga file tersebut.

### Rincian Kolom yang Memiliki Missing Value di `export_v2/*_Clean.xlsx`

| File Excel Clean | Kolom dengan Missing | Jumlah Missing | Keterangan Wajar |
|---|---|---|---|
| `Data_Produk_Clean.xlsx` | `SATUAN2` | 7.455 | Produk hanya memiliki 1 satuan jual |
| `Data_Produk_Clean.xlsx` | `SATUAN3` | 10.000 | Level satuan ke-3 tidak digunakan |
| `Data_Produk_Clean.xlsx` | `SATUAN4` | 10.000 | Level satuan ke-4 tidak digunakan |
| `Data_Produk_Clean.xlsx` | `BARCODE2` | 10.000 | Barcode alternatif ke-2 tidak ada |
| `Data_Produk_Clean.xlsx` | `BARCODE3` | 10.000 | Barcode alternatif ke-3 tidak ada |
| `Data_Produk_Clean.xlsx` | `BARCODE4` | 10.000 | Barcode alternatif ke-4 tidak ada |
| `Data_Produk_Clean.xlsx` | `RAK` | 10.000 | Informasi rak belum diisi pada master IPOS 5 |
| `Data_Produk_Clean.xlsx` | `KETERANGAN` | 7.455 | Opsional / hanya terisi untuk catatan tertentu |
| `Mutasi_Stok_Clean.xlsx` | `DEPTTUJUAN` | 153.716 | Hanya terisi untuk `TRANSFER MASUK`/`TRANSFER KELUAR` |
| `Mutasi_Stok_Clean.xlsx` | `REFERENSI` | 27.992 | Kosong pada sebagian besar mutasi non-transfer/non-retur |
| `Transaksi_Penjualan_Clean.xlsx` | `KODESALES` | 115.825 | Hanya terisi untuk transaksi sales/grosir tertentu |
| `Transaksi_Penjualan_Clean.xlsx` | `JATUHTEMPO` | 122.962 | Hanya terisi untuk transaksi non-tunai/kredit |
| `Transaksi_Penjualan_Clean.xlsx` | `NAMAKARTU` | 76.788 | Kosong untuk transaksi pembayaran tunai |
| `Transaksi_Penjualan_Clean.xlsx` | `KETERANGAN` | 127.403 | Opsional / hanya terisi untuk catatan tertentu |

---

## 3. Sanity Check Global Antar-Tabel (`export_v2/*_Clean.xlsx`)

| Uji Konsistensi | Nilai Sumber A | Nilai Sumber B | Status |
|---|---|---|---|
| Jumlah baris Penjualan vs Mutasi UTM (`PENJUALAN` + `RETUR JUAL`) | 127.985 baris | 127.403 + 582 = 127.985 baris | ✅ OK |
| Total unit terjual (`QTY × KONVERSI`) vs Mutasi (`PENJUALAN KELUAR` + `RETUR MASUK`) | 398.000 unit | 397.032 + 968 = 398.000 unit | ✅ OK |
| `Data_Produk_Clean.STOK` vs `SALDOQTY` terakhir Mutasi UTM | 9.975 cocok | 9.975 produk di UTM | ✅ OK (100%) |
| Cakupan `KODEITEM` Penjualan di Master Produk | 9.623 kode terjual | 9.623 ada di master | ✅ OK (100%) |
| Duplikat exact di 3 file `_Clean.xlsx` | 0 / 0 / 0 | Target: 0 / 0 / 0 | ✅ OK |
| Uji sensitivitas urutan sort Mutasi UTM (sort abjad `NOTRANSAKSI` vs urutan asli) | 0,00% (urutan asli) | 9,67% (jika diurutkan abjad `NOTRANSAKSI`) | ℹ️ Jangan sort abjad `NOTRANSAKSI` sebelum hitung transisi |

---

## 4. Cross-Check / Sanity Check Pertanyaan Bisnis 1 & 2

### 4.1 Ringkasan Hasil Pertanyaan Bisnis 1 (Prediksi Restock 7 Hari: 1–7 Desember 2026)

**Rumus yang digunakan:**
- `rata_harian` = `SUM(QTY pada 5 Okt – 30 Nov 2026) / 56`
- `perkiraan_permintaan_7h` = `rata_harian × 7`
- `sisa_hari_stok` = `stok_terakhir_UTM / rata_harian` (bernilai `0` jika `stok_terakhir <= 0`)
- Kategori: **Kritis** (`stok_terakhir <= 0` atau `sisa_hari_stok <= 7`), **Segera Restock** (`7 < sisa_hari_stok <= 14`), **Aman** (`sisa_hari_stok > 14`).

> *Catatan metodologis:* Rentang tanggal inklusif `5 Okt – 30 Nov 2026` memuat 57 hari kalender; sesuai rumusan pertanyaan bisnis, pembagi tetap `56`. Sebagai kontrol sensitivitas, hasil pada rentang tepat 56 hari inklusif (`6 Okt – 30 Nov 2026`) juga disajikan di bawah:

| Kategori | 5 Okt – 30 Nov 2026 (÷ 56) | % | Pembanding: 6 Okt – 30 Nov 2026 (÷ 56) | % |
|---|---|---|---|---|
| **Kritis — Stok Nol/Minus** | 26 | 0,4% | 26 | 0,4% |
| **Kritis — Sisa Stok ≤ 7 Hari** | 79 | 1,1% | 79 | 1,1% |
| **Total Kritis** | **105** | **1,4%** | **105** | **1,5%** |
| **Segera Restock (8–14 Hari)** | 65 | 0,9% | 62 | 0,9% |
| **Aman (> 14 Hari)** | 7.103 | 97,7% | 7.065 | 97,7% |
| **Tidak Ada Data Stok** | 0 | 0,0% | 0 | 0,0% |
| **Total Produk Terjual** | **7.273** | **100,0%** | **7.232** | **100,0%** |

### 4.2 Ringkasan Hasil Pertanyaan Bisnis 2 (Audit Ketidaksesuaian Stok: Juni–November 2026)

**Rumus yang digunakan (per produk di lokasi toko `DEPT = UTM`):**
- `selisih_transisi` = `SALDOQTY - (saldo_sebelumnya + QTYMASUK - QTYKELUAR)`
- `flag_tidak_cocok` = `|selisih_transisi| > 0,5`
- `persen_tidak_cocok` = `(jumlah_tidak_cocok / jumlah_mutasi) × 100%`

| Metrik Audit Stok (`DEPT = UTM`) | Nilai pada `Mutasi_Stok_Clean.xlsx` |
|---|---|
| Total produk memiliki mutasi di UTM | 9.975 produk |
| Total baris mutasi UTM | 146.806 baris |
| Rata-rata ketidakcocokan saldo (tertimbang per baris mutasi) | **0,00%** (0 baris) |
| Rata-rata ketidakcocokan saldo (per produk) | **0,00%** |
| Produk dengan ketidakcocokan > 30% | **0 produk (0,00%)** |
| Total kejadian stok minus (`SALDOQTY < 0`) | **0 kejadian (0 produk)** |
| Baris penyesuaian `STOK OPNAME` | 2.373 baris |
| Baris pengeluaran non-jual `ITEM KELUAR` | 726 baris |

### 4.3 Breakdown Perhitungan 3 Sampel Produk Acak (`random_state=42`)

Berikut 3 sampel produk acak (1 dari kelompok Kritis, 2 dari non-Kritis) beserta verifikasi manual rumus Pertanyaan Bisnis 1 dan 2:

| No | Kode Item | Nama Item | Total Qty (5 Okt–30 Nov) | Rata-rata Harian (`÷ 56`) | Prediksi 7 Hari (`× 7`) | Stok Akhir UTM (30 Nov) | Stok Master (`Data_Produk_Clean`) | Sisa Hari Stok | Kategori Q1 | Mutasi UTM | Transisi Tidak Cocok | % Tidak Cocok | Kejadian Minus | `STOK OPNAME` / `ITEM KELUAR` |
|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|
| 1 | `8992745999904` | Stella_DailyFreshness Indoor Green Harmony 72x7ml | 104 | 1,8571 | 13,00 | 6 | 6 | 3,23 hari | **KRITIS (<= 7 Hari)** | 124 | 0 | 0,00% | 0 | 0 / 0 |
| 2 | `Mekar-Kupas` | Mekar_Roti Tawar Putih | 1 | 0,0179 | 0,12 | 61 | 61 | 3.416,00 hari | **AMAN (> 14 Hari)** | 3 | 0 | 0,00% | 0 | 0 / 0 |
| 3 | `6901009003013` | FYF_Whole Young Corn 425g | 6 | 0,1071 | 0,75 | 151 | 151 | 1.409,33 hari | **AMAN (> 14 Hari)** | 14 | 0 | 0,00% | 0 | 0 / 0 |

**Verifikasi Manual Langkah demi Langkah per Sampel:**

1. **`8992745999904` — Stella_DailyFreshness Indoor Green Harmony 72x7ml**
   - **Q1 (Prediksi Restock):** 41 baris transaksi pada 5 Okt–30 Nov 2026 dengan jumlah `QTY` = **104** → `rata_harian` = `104 / 56` = **1,8571 unit/hari** → `prediksi_7h` = **13,00 unit** → dibandingkan `stok_terakhir` = **6** (cocok dengan master: **6**) → `sisa_hari_stok` = **3,23 hari** → kategori **KRITIS (<= 7 Hari)** (`✅ VERIFIED`).
   - **Q2 (Audit Stok):** 124 baris mutasi UTM → `jumlah_tidak_cocok` = **0** (`0,00%`), `jumlah_stok_minus` = **0**, `STOK OPNAME` = **0**, `ITEM KELUAR` = **0** (`✅ VERIFIED`).
2. **`Mekar-Kupas` — Mekar_Roti Tawar Putih**
   - **Q1 (Prediksi Restock):** 1 baris transaksi pada 5 Okt–30 Nov 2026 dengan jumlah `QTY` = **1** → `rata_harian` = `1 / 56` = **0,0179 unit/hari** → `prediksi_7h` = **0,12 unit** → dibandingkan `stok_terakhir` = **61** (cocok dengan master: **61**) → `sisa_hari_stok` = **3.416,00 hari** → kategori **AMAN (> 14 Hari)** (`✅ VERIFIED`).
   - **Q2 (Audit Stok):** 3 baris mutasi UTM → `jumlah_tidak_cocok` = **0** (`0,00%`), `jumlah_stok_minus` = **0**, `STOK OPNAME` = **0**, `ITEM KELUAR` = **0** (`✅ VERIFIED`).
3. **`6901009003013` — FYF_Whole Young Corn 425g**
   - **Q1 (Prediksi Restock):** 4 baris transaksi pada 5 Okt–30 Nov 2026 dengan jumlah `QTY` = **6** → `rata_harian` = `6 / 56` = **0,1071 unit/hari** → `prediksi_7h` = **0,75 unit** → dibandingkan `stok_terakhir` = **151** (cocok dengan master: **151**) → `sisa_hari_stok` = **1.409,33 hari** → kategori **AMAN (> 14 Hari)** (`✅ VERIFIED`).
   - **Q2 (Audit Stok):** 14 baris mutasi UTM → `jumlah_tidak_cocok` = **0** (`0,00%`), `jumlah_stok_minus` = **0**, `STOK OPNAME` = **0**, `ITEM KELUAR` = **0** (`✅ VERIFIED`).

---

## 5. Kesimpulan Validasi

- **Integritas 3 file Excel `_Clean` di `export_v2/` terverifikasi 100%:** nol duplikat exact, nol `NaT`, nol `QTY` negatif/anomali, 100% `KODEITEM` penjualan terdaftar di master produk, dan kesesuaian total unit terjual (`QTY × KONVERSI` = 398.000) sama persis dengan mutasi keluar + retur masuk.
- **Rumus Pertanyaan Bisnis 1 & 2 akurat:** seluruh 3 sampel produk acak lulus verifikasi manual tanpa selisih numerik.
- **Temuan Audit Penting:** file `export_v2/Mutasi_Stok_Clean.xlsx` telah terekonsiliasi penuh (0,00% ketidakcocokan saldo & 0 kejadian stok minus). Perlu diperhatikan oleh tim agar tidak tertukar dengan angka ~17% (17,28%) dan 60 kejadian stok minus dari output konservatif `clean_v2/mutasi_clean.csv` yang mempertahankan `saldo_qty` asli file mentah.
