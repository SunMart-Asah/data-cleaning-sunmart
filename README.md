# Project Akhir Data Science — Minimarket Sun Mart

Proyek analisis dan pembersihan data operasional **Minimarket Sun Mart** (periode **1 Juni – 30 November 2026**) berbasis ekspor sistem POS **IPOS 5** untuk membantu pengambilan keputusan pengadaan (*restock*) dan pengawasan kualitas pencatatan stok toko (`UTM`).

---

## 1. Ringkasan Masalah UMKM & Pertanyaan Bisnis

### Ringkasan Masalah
Minimarket Sun Mart mengelola ribuan SKU produk harian dari berbagai kategori (makanan, minuman, perawatan tubuh, kebutuhan rumah tangga, dll.). Dalam operasional sehari-hari, toko menghadapi dua tantangan utama:
1. **Risiko Kehabisan Stok (*Stockout*):** Tanpa perkiraan permintaan berbasis riwayat penjualan terbaru, pengadaan barang sering bersifat reaktif sehingga produk cepat laku berisiko kosong di rak dan menyebabkan hilangnya potensi penjualan.
2. **Keandalan Pencatatan Stok:** Data ekspor mentah IPOS 5 mengandung beragam ketidakrapian (duplikasi, variasi format tanggal, kesalahan tanda/kuantitas, kode tidak konsisten, serta catatan penyesuaian *opname* dan *item keluar*), yang dapat mengaburkan akurasi keputusan stok apabila tidak dibersihkan dan diaudit terlebih dahulu.

### 2 Pertanyaan Bisnis Utama
1. **Pertanyaan Bisnis 1 — Prediksi Restock 7 Hari (1–7 Desember 2026):**  
   Produk apa saja di Minimarket Sun Mart yang diperkirakan habis dalam 7 hari ke depan (1–7 Desember 2026), dengan membandingkan stok terakhir per 30 November 2026 terhadap perkiraan permintaan (rata-rata `qty_bersih` harian selama 56 hari terakhir: 5 Oktober – 30 November 2026, dikali 7), dan berapa jumlah serta persen produk yang masuk kategori **Kritis** (sisa stok ≤ 7 hari atau stok nol/minus), **Segera Restock** (8–14 hari), dan **Aman** (> 14 hari) dari seluruh produk yang terjual pada periode tersebut?
2. **Pertanyaan Bisnis 2 — Audit Ketidaksesuaian Stok (Juni–November 2026):**  
   Produk apa saja di Minimarket Sun Mart yang pencatatan stoknya paling sering tidak sesuai selama Juni–November 2026, berdasarkan persentase transaksi mutasi dengan saldo tidak cocok dan jumlah kejadian stok minus per produk, serta berapa jumlah dan persen produk yang persentase ketidakcocokannya melebihi 30% (dibandingkan rata-rata minimarket sekitar 17% pada data belum direkonsiliasi) sehingga perlu dicek fisik terlebih dahulu?

---

## 2. Panduan Penggunaan Data untuk Tim

> [!IMPORTANT]
> **Gunakan HANYA 3 file Excel `_Clean` di folder `export_v2/`** sebagai sumber data utama seluruh analisis, visualisasi, dan laporan proyek:
> 1. [`export_v2/Data_Produk_Clean.xlsx`](export_v2/Data_Produk_Clean.xlsx) — Master produk bersih (**10.000 produk unik**, 43 kolom, `DEPT = UTM`, sheet `Data_Produk`).
> 2. [`export_v2/Mutasi_Stok_Clean.xlsx`](export_v2/Mutasi_Stok_Clean.xlsx) — Riwayat mutasi stok gabungan `UTM` & `GD2` (**159.568 baris**, 18 kolom, sheet `Mutasi_Stok`).
> 3. [`export_v2/Transaksi_Penjualan_Clean.xlsx`](export_v2/Transaksi_Penjualan_Clean.xlsx) — Riwayat transaksi penjualan Juni–November 2026 (**127.985 baris**, 31 kolom, sheet `Transaksi_Penjualan`).

**Aturan Penting Tim:**
- **Jangan gunakan `produk_clean.csv`** maupun file CSV/XLSX lain di folder `export_v2/` (seperti `penjualan_2026-*.csv` atau `mutasi_stok.xlsx`) serta folder `clean/` atau `clean_v2/` sebagai sumber analisis utama agar seluruh anggota tim merujuk pada satu sumber kebenaran (*single source of truth*).
- **Pertahankan tipe data teks (`str`)** saat membaca kolom `KODEITEM`, `BARCODE1`, dan `NOTRANSAKSI` agar angka nol di depan (*leading zero*) tidak hilang.
- **Jangan mengurutkan ulang `Mutasi_Stok_Clean.xlsx` berdasarkan abjad `NOTRANSAKSI`** sebelum menghitung transisi saldo; gunakan urutan `(DEPT, KODEITEM, TANGGAL, urutan asli baris)` agar kronologi transaksi masuk dan keluar dalam hari yang sama tetap terjaga.
- **Perhatikan kolom `KONVERSI`:** Pada `Transaksi_Penjualan_Clean.xlsx`, terdapat **2.148 baris** dengan `KONVERSI > 1` (penjualan satuan besar). Total `QTY × KONVERSI` (398.000 unit) cocok persis dengan `Mutasi_Stok_Clean.xlsx` (`PENJUALAN` keluar 397.032 + `RETUR JUAL` masuk 968 = 398.000 unit).

---

## 3. Penjelasan Teknis Data Kotor vs Data Bersih

Detail teknis lengkap terdokumentasi di [`cleaning_data_project_dicoding.py`](cleaning_data_project_dicoding.py), [`ronde2_patch.py`](ronde2_patch.py), dan laporan audit [`hasil_analisis/validasi_data.md`](hasil_analisis/validasi_data.md).

### Rangkuman Tahapan Data Cleaning
1. **Penghapusan Baris Noise & Duplikat:** Membuang baris kosong total, header berulang (`KODEITEM`), baris subtotal harian (`Total ... / lihat sistem`), serta duplikat exact dan duplikat `kode_item` (pada gabungan master mentah, `Data_Produk.xlsx` diprioritaskan karena tingkat kecocokan harga pokok & harga jualnya tinggi terhadap transaksi ~83% dan mutasi ~88%).
2. **Penanganan Missing Value & Placeholder:** Menyeragamkan placeholder (`-`, `?`, `N/A`, `NA`, `NULL`, `(lihat sistem)`) ke `NaN`, mengisi `qty_masuk`/`qty_keluar = 0` hanya bila arah transaksi jelas, menurunkan nilai rupiah/harga pokok bila komponen pendukung tersedia, melengkapi nama pelanggan member dari modus `kode_pelanggan`, serta melengkapi `jenis`/`merek` dari master produk. Kolom konstan/kosong yang tidak terpakai dievaluasi dan dikeluarkan.
3. **Standarisasi Format Tanggal & Kode Produk:**
   - Parsing tanggal kontekstual (`parse_tanggal_konteks`) terhadap 6 pola campuran (`YYYY-MM-DD HH:MM:SS`, `YYYY-MM-DD`, `DD/MM/YYYY` vs `MM/DD/YYYY`, `DD-MM-YY`, `D Mon YYYY` ID/EN, serial Excel 5 digit) menjadi `YYYY-MM-DD`, dibantu tanggal pada `no_transaksi`, `sumber_sheet`, dan baris tetangga.
   - Ekstraksi 234 sel `no_transaksi` korup (berisi `repr` string pandas pada sheet Nov 2026) menggunakan regex, penyeragaman separator `/` → `-`, penyelarasan beda nol di depan (`is_kode_diselaraskan`), serta penandaan kode yatim (`is_kode_tidak_di_master`) dan kode uji (`is_kode_test`).
4. **Standarisasi Teks & Pemetaan Jenis Mutasi:** Menyeragamkan satuan (`BUNGKUS`/`BKS.` → `BKS`, `BOTOL` → `BTL`, `PC` → `PCS`), departemen (`UTAMA`/`TOKO` → `UTM`), cara bayar, kartu, dan kasir; serta memetakan `TIPETRANSAKSI` ke kelompok `jenis_mutasi` (`SALDO_AWAL`, `PENJUALAN`, `PEMBELIAN`, `RETUR`, `MUTASI_ANTAR_LOKASI`, `PENYESUAIAN_OPNAME`, `BARANG_RUSAK`, dan `LAINNYA`).
5. **Pemisahan Anomali Kuantitas & Validasi Saldo Transisi:** Bersifat konservatif pada skrip pipeline (`qty_asli` dan `saldo_qty` asli dipertahankan tanpa *clipping* ke 0). Kuantitas negatif dan outlier (≥ 500 atau > Q3 + 3×IQR) diverifikasi terhadap mutasi UTM dan rasio harga normal (`KEMUNGKINAN_TYPO`, `KEMUNGKINAN_GROSIR`, `VALID_COCOK_MUTASI`), lalu `ronde2_patch.py` menambahkan kolom `qty_bersih` (dikoreksi hanya bila terbukti subtotal) dan `flag_saldo_transisi_tidak_cocok`.

### Ringkasan Perbandingan Sebelum vs Sesudah Cleaning

| Tabel | Baris Mentah (Root) | Baris Bersih (`export_v2/*_Clean.xlsx`) | Selisih Baris | Duplikat Exact (Sebelum → Sesudah) | Total Sel Missing (Sebelum → Sesudah) |
|---|---|---|---|---|---|
| **Produk** (`Data_Produk.xlsx`) | 10.311 *(33.675 gabungan dgn `Data Produk.xlsx`)* | **10.000** | -311 *(-23.675)* | 159 → **0** *(key `KODEITEM`: 309 → 0)* | 81.934 (18,48%) → **74.910 (17,42%)** |
| **Mutasi Stok** (`UTM` + `GD2`) | 160.224 *(147.356 + 12.868)* | **159.568** *(146.806 + 12.762)* | -656 | 1.275 → **0** | 212.267 (7,36%) → **181.708 (6,33%)** |
| **Transaksi Penjualan** (6 sheet) | 129.545 | **127.985** | -1.560 | 1.500 → **0** | 1.838.589 (34,62%) → **442.978 (11,17%)** |

**Hasil Verifikasi Kualitas Kunci pada 3 File `_Clean.xlsx`:**
- **0** baris kosong total, **0** header berulang, **0** subtotal harian, **0** `NOTRANSAKSI` korup, **0** tanggal `NaT`.
- **0** duplikat exact di seluruh tabel dan **0** `KODEITEM` duplikat pada master produk.
- **0** anomali kuantitas pada penjualan (rentang `QTY`: **1–19**, tanpa nilai negatif/nol/≥ 500) dan **100%** dari **9.623** `KODEITEM` terjual terdaftar di master produk.
- **100% rekonsiliasi antar-tabel:** jumlah baris (`127.985 == 127.403 PENJUALAN + 582 RETUR JUAL`), total unit (`398.000 == 397.032 keluar + 968 retur masuk`), serta `Data_Produk_Clean.STOK` cocok persis dengan `SALDOQTY` terakhir UTM untuk **9.975 / 9.975 produk**.
- **Cross-check manual 3 sampel produk acak** (`8992745999904`, `Mekar-Kupas`, `6901009003013`) pada [`hasil_analisis/validasi_data.md`](hasil_analisis/validasi_data.md) seluruhnya terverifikasi akurat tanpa selisih numerik.

*(Missing value yang tersisa pada 3 file `_Clean.xlsx` merupakan kolom opsional/tidak terpakai secara wajar, seperti `SATUAN2–4`, `BARCODE2–4`, `RAK`, `DEPTTUJUAN`, `KODESALES`, `JATUHTEMPO`, `NAMAKARTU`, dan `KETERANGAN`.)*

---

## 4. Temuan Utama & Rekomendasi Bisnis

Seluruh angka di bawah dihitung langsung dari 3 file Excel `_Clean` di `export_v2/` dan tersedia secara interaktif di [`dashboard_sunmart.py`](dashboard_sunmart.py).

### 4.1 Temuan Pertanyaan Bisnis 1 — Prediksi Restock 7 Hari (1–7 Desember 2026)

Berdasarkan **7.273 produk** yang terjual pada periode 5 Oktober – 30 November 2026 (pembagi `56` hari, prediksi `rata_harian × 7` dibandingkan stok terakhir UTM per 30 November 2026):

| Kategori Status Stok | Jumlah Produk | Persentase | Keterangan |
|---|---|---|---|
| **Kritis — Stok Nol/Minus** | **26** | **0,4%** | Stok sudah kosong per 30 Nov 2026 |
| **Kritis — Sisa Stok ≤ 7 Hari** | **79** | **1,1%** | Diperkirakan habis pada 1–7 Des 2026 |
| **Total Kritis** | **105** | **1,4%** | Prioritas utama pengadaan minggu ini |
| **Segera Restock (8–14 Hari)** | **65** | **0,9%** | Jadwalkan pemesanan berikutnya |
| **Aman (> 14 Hari)** | **7.103** | **97,7%** | Stok mencukupi lebih dari 2 minggu |
| **Total Produk Terjual** | **7.273** | **100,0%** | Seluruh produk memiliki data stok UTM |

*(Catatan sensitivitas: apabila penjualan dihitung dalam satuan dasar `QTY × KONVERSI`, jumlah produk Kritis meningkat dari 105 menjadi **128 produk** — 26 stok nol/minus dan 102 sisa ≤ 7 hari. Bila memakai rentang tepat 56 hari inklusif `6 Okt – 30 Nov 2026`, jumlah Kritis tetap **105 produk** dari 7.232 produk terjual.)*

**Top 5 Produk Kritis (Kekurangan Restock 7 Hari Terbesar):**
1. **SoNice_Sosis Ayam 6(24x20g)** (`8993110071119`): stok **24** vs perkiraan **345,3** (kurang **321,3** unit, sisa **0,5 hari**).
2. **Makarizo_Creambath Olive Extract 12x60ml** (`800142384613`): stok **309** vs perkiraan **540,8** (kurang **231,8** unit, sisa **4,0 hari**).
3. **Indra_Jelly Love 12x4s** (`IndraLove`): stok **13** vs perkiraan **239,9** (kurang **226,9** unit, sisa **0,4 hari**).
4. **Pigeon_Teens TwoWayCake Fair Yellow** (`8992771008878`): stok **10** vs perkiraan **181,5** (kurang **171,5** unit, sisa **0,4 hari**).
5. **Totole_Moku Cing 20x400g** (`6922130108040`): stok **37** vs perkiraan **155,5** (kurang **118,5** unit, sisa **1,7 hari**).

### 4.2 Temuan Pertanyaan Bisnis 2 — Audit Ketidaksesuaian Stok (Juni–November 2026)

Berdasarkan **146.806 baris mutasi** dari **9.975 produk** di lokasi toko (`DEPT = UTM`) pada `export_v2/Mutasi_Stok_Clean.xlsx`:

| Metrik Audit (`DEPT = UTM`) | Hasil pada `Mutasi_Stok_Clean.xlsx` |
|---|---|
| Rata-rata ketidakcocokan transisi saldo | **0,00%** (0 dari 146.806 baris) |
| Produk dengan ketidakcocokan > 30% | **0 produk (0,00%)** |
| Kejadian stok minus (`SALDOQTY < 0`) | **0 kejadian (0 produk)** |
| Penyesuaian `STOK OPNAME` | **2.373 baris** |
| Pengeluaran non-jual `ITEM KELUAR` | **726 baris** (total nilai **Rp 27.752.176**) |

> [!NOTE]
> **Transparansi Rekonsiliasi Data:** Pada file `export_v2/Mutasi_Stok_Clean.xlsx`, saldo stok sudah terekonsiliasi penuh sehingga tidak ditemukan lagi selisih transisi saldo maupun stok minus (berbeda dengan angka referensi awal **~17,28%** selisih saldo, **922 produk > 30%**, dan **60 kejadian stok minus pada 42 produk** yang dihitung dari output konservatif `clean_v2/mutasi_clean.csv` yang mempertahankan `saldo_qty` asli file mentah sebelum rekonsiliasi).

Pada sisi operasional nyata, catatan **`STOK OPNAME`** dan **`ITEM KELUAR`** tetap menunjukkan produk yang paling sering mengalami penyesuaian atau penyusutan/kerusakan fisik, antara lain `Ovisure_Ovisure Gold 12x30g` (3 kali opname, 1 kali item keluar senilai **Rp 468.587**), `Selsun_Yellow Double Impact 72x100ml` (item keluar senilai **Rp 150.944**), dan `HORI_Led 6.5w` (3 kali item keluar senilai **Rp 130.574**).

### 4.3 Rekomendasi Bisnis Konkret untuk Minimarket Sun Mart
1. **Prioritaskan Pengadaan Darurat 105 Produk Kritis:** Segera terbitkan *Purchase Order* (PO) untuk **26 produk bersaldo nol** dan **79 produk sisa ≤ 7 hari**, dimulai dari produk *fast-moving* berdefisit terbesar (`SoNice_Sosis Ayam`, `Makarizo_Creambath`, `Indra_Jelly Love`, `Pigeon_Teens`, dan `Totole_Moku Cing`).
2. **Jadwalkan Restock Gelombang Kedua (65 Produk Segera Restock):** Siapkan pemesanan rutin untuk 65 produk dengan sisa stok 8–14 hari sekaligus evaluasi `STOKMIN` di IPOS 5 agar otomatis memicu peringatan sebelum stok turun di bawah kebutuhan 7 hari (ditambah *buffer* waktu kirim pemasok).
3. **Standarisasi Input Satuan (`KONVERSI`):** Gunakan satuan dasar yang konsisten saat mengevaluasi stok dan permintaan produk grosir/karton (`KONVERSI > 1`) agar kebutuhan pengadaan tidak *under-estimate* (terutama pada 23 produk tambahan yang berpindah ke kategori Kritis saat memperhitungkan `KONVERSI`).
4. **Fokuskan Stock Opname Berkala pada Produk Bernilai Tinggi & Sering Disesuaikan:** Meskipun saldo pada dataset bersih `export_v2/Mutasi_Stok_Clean.xlsx` sudah konsisten, lakukan audit fisik rutin (mis. *cycle count* mingguan) pada produk dengan frekuensi `STOK OPNAME` dan nilai `ITEM KELUAR` tertinggi (total Rp 27,75 juta dalam 6 bulan) untuk menekan kehilangan dan kerusakan barang.
5. **Terapkan SOP Pencatatan Kasir & Transfer Gudang:** Pastikan setiap barang rusak/kedaluwarsa dicatat terpisah dari `ITEM KELUAR` umum, hindari input transaksi mundur tanggal tanpa rekonsiliasi saldo, dan gunakan dashboard interaktif Sun Mart secara berkala setiap awal minggu untuk memantau perubahan status stok.
