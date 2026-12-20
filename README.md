# Project Akhir Data Science — Minimarket Sun Mart

Proyek analisis dan pembersihan data operasional **Minimarket Sun Mart** (periode **1 Juni – 30 November 2026**) berbasis ekspor sistem POS **IPOS 5**, untuk membantu keputusan pengadaan (*restock*) dan pengawasan pencatatan stok toko (`UTM`).

---

## 1. Ringkasan Masalah UMKM & Pertanyaan Bisnis

### Ringkasan Masalah
Sun Mart mengelola ribuan SKU dari banyak kategori. Dua tantangan utamanya:
1. **Risiko kehabisan stok (*stockout*):** tanpa perkiraan permintaan berbasis riwayat penjualan, pengadaan bersifat reaktif sehingga produk cepat laku berisiko kosong di rak.
2. **Keandalan pencatatan stok:** data ekspor mentah IPOS 5 tidak rapi (duplikasi, format tanggal campur, kesalahan tanda/kuantitas, kode tidak konsisten, serta catatan penyesuaian *opname* dan *item keluar*). Data seperti ini harus dibersihkan dan diaudit sebelum dipakai untuk keputusan stok.

### 2 Pertanyaan Bisnis Utama
1. **Pertanyaan Bisnis 1 — Prediksi Restock 7 Hari (1–7 Desember 2026):**
   Produk apa saja di Minimarket Sun Mart yang diperkirakan habis dalam 7 hari ke depan (1–7 Desember 2026), dengan membandingkan stok terakhir per 30 November 2026 terhadap perkiraan permintaan (rata-rata penjualan harian dalam satuan dasar `QTY × KONVERSI` selama 56 hari terakhir, **6 Oktober – 30 November 2026**, dikali 7), dan berapa jumlah serta persen produk yang masuk kategori **Kritis** (stok nol/minus atau sisa ≤ 7 hari), **Segera Restock** (8–14 hari), dan **Aman** (> 14 hari) dari seluruh produk yang terjual pada periode tersebut?
2. **Pertanyaan Bisnis 2 — Penyesuaian Stok (Juni–November 2026):**
   Produk apa saja di Minimarket Sun Mart yang paling sering mengalami penyesuaian stok (`STOK OPNAME` dan `ITEM KELUAR` non-penjualan) selama Juni–November 2026, berapa total kejadian dan nilai rupiah `ITEM KELUAR`-nya, serta berapa jumlah dan persen produk dengan lebih dari 2 kejadian (ambang asumsi tim) yang perlu dicek fisik terlebih dahulu?

> **Asumsi tim (bukan konfirmasi Sun Mart):** batas Kritis ≤ 7 hari, Segera Restock 8–14 hari, dan ambang penyesuaian > 2 kejadian. Bisa diganti setelah PIC memberi masukan.

---

## 2. Panduan Penggunaan Data untuk Tim

> [!IMPORTANT]
> **Gunakan HANYA 3 file Excel `_Clean` di folder `export_v2/`** sebagai sumber data utama:
> 1. `export_v2/Data_Produk_Clean.xlsx` — master produk bersih (**10.000 produk unik**, 43 kolom, sheet `Data_Produk`).
> 2. `export_v2/Mutasi_Stok_Clean.xlsx` — mutasi stok `UTM` & `GD2` (**159.568 baris**, 18 kolom, sheet `Mutasi_Stok`).
> 3. `export_v2/Transaksi_Penjualan_Clean.xlsx` — transaksi penjualan Juni–November 2026 (**127.985 baris**, 31 kolom, sheet `Transaksi_Penjualan`).

**Aturan penting tim:**
- Jangan memakai `produk_clean.csv`, `penjualan_2026-*.csv`, `mutasi_stok.xlsx`, folder `clean/`, atau `clean_v2/` sebagai sumber analisis utama. File itu hanya hasil antara pipeline cleaning.
- Baca `KODEITEM`, `BARCODE1`, dan `NOTRANSAKSI` sebagai teks (`dtype=str`) agar nol di depan tidak hilang.
- Jangan mengurutkan ulang `Mutasi_Stok_Clean.xlsx` berdasarkan abjad `NOTRANSAKSI`. Pakai urutan `(DEPT, KODEITEM, TANGGAL, urutan asli baris)`.
- **Satuan dasar:** permintaan dan stok dihitung dalam `QTY × KONVERSI`. Ada 2.148 baris penjualan dengan `KONVERSI > 1`. Total `QTY × KONVERSI` = 398.000 unit, cocok persis dengan mutasi (`PENJUALAN` keluar 397.032 + `RETUR JUAL` masuk 968).

### Data siap pakai untuk tim lain (`data_dashboard/`)
Dibuat dari dashboard (panel *Ekspor data untuk tim FullStack*), berisi: `kpi.csv`, `tren_bulanan.csv`, `restock_status.csv`, `penyesuaian_stok.csv`, `kamus_kolom.csv` (arti tiap kolom), dan `rumus.txt` (rumus perhitungan). Semua angka adalah **snapshot per 30 November 2026** dalam satuan dasar.

---

## 3. Penjelasan Teknis Data Kotor vs Data Bersih

Detail teknis ada di `cleaning_data_project_dicoding.py`, `ronde2_patch.py`, dan `hasil_analisis/validasi_data.md`.

### Tahapan Data Cleaning
1. **Penghapusan baris noise & duplikat:** baris kosong total, header berulang (`KODEITEM`), subtotal harian (`Total ... / lihat sistem`), duplikat exact, dan duplikat `kode_item` (pada gabungan master mentah, `Data_Produk.xlsx` diprioritaskan karena kecocokan harga pokok dan harga jualnya terhadap transaksi ~83% dan mutasi ~88%).
2. **Missing value & placeholder:** placeholder (`-`, `?`, `N/A`, `NULL`, `(lihat sistem)`) diseragamkan ke `NaN`; `qty_masuk`/`qty_keluar` diisi 0 hanya bila arah transaksi jelas; nilai rupiah/harga pokok diturunkan bila komponennya tersedia; kolom konstan/kosong dikeluarkan.
3. **Standarisasi tanggal & kode produk:** parsing tanggal kontekstual terhadap 6 pola campuran (`YYYY-MM-DD HH:MM:SS`, `YYYY-MM-DD`, `DD/MM/YYYY` vs `MM/DD/YYYY`, `DD-MM-YY`, `D Mon YYYY`, serial Excel 5 digit), dibantu tanggal di `no_transaksi`, `sumber_sheet`, dan baris tetangga. Ekstraksi 234 `no_transaksi` korup pada sheet Nov 2026, penyelarasan beda nol di depan, serta penandaan kode yatim dan kode uji.
4. **Standarisasi teks & jenis mutasi:** satuan, departemen (`UTAMA`/`TOKO` → `UTM`), cara bayar, kartu, dan kasir diseragamkan; `TIPETRANSAKSI` dipetakan ke `jenis_mutasi`.
5. **Anomali kuantitas & saldo:** pipeline bersifat konservatif (`qty_asli` dan `saldo_qty` asli dipertahankan). Qty negatif dan outlier (≥ 500 atau > Q3 + 3×IQR) diverifikasi ke mutasi dan rasio harga; `ronde2_patch.py` menambah `qty_bersih` dan `flag_saldo_transisi_tidak_cocok`.

### Perbandingan Sebelum vs Sesudah Cleaning

| Tabel | Baris Mentah | Baris Bersih (`export_v2/*_Clean.xlsx`) | Duplikat Exact (Sebelum → Sesudah) | Sel Missing (Sebelum → Sesudah) |
|---|---|---|---|---|
| **Produk** | 10.311 *(33.675 gabungan 2 file)* | **10.000** | 159 → **0** | 81.934 (18,48%) → **74.910 (17,42%)** |
| **Mutasi Stok** (`UTM` + `GD2`) | 160.224 | **159.568** *(146.806 + 12.762)* | 1.275 → **0** | 212.267 (7,36%) → **181.708 (6,33%)** |
| **Transaksi Penjualan** (6 sheet) | 129.545 | **127.985** | 1.500 → **0** | 1.838.589 (34,62%) → **442.978 (11,17%)** |

**Verifikasi kualitas pada 3 file `_Clean.xlsx`:**
- 0 baris kosong total, 0 header berulang, 0 subtotal harian, 0 `NOTRANSAKSI` korup, 0 tanggal `NaT`, 0 duplikat exact, 0 `KODEITEM` ganda di master.
- Penjualan tanpa nilai negatif/nol/≥ 500 (rentang `QTY` 1–19), dan 100% dari 9.623 `KODEITEM` terjual terdaftar di master.
- Rekonsiliasi antar-tabel 100%: `127.985 baris = 127.403 PENJUALAN + 582 RETUR JUAL`; `398.000 unit = 397.032 keluar + 968 retur masuk`; `Data_Produk_Clean.STOK` = `SALDOQTY` terakhir UTM untuk **9.975 / 9.975 produk**.
- Cross-check manual 3 sampel produk acak terverifikasi tanpa selisih (lihat `hasil_analisis/validasi_data.md`).

*(Missing value tersisa berada di kolom opsional seperti `SATUAN2–4`, `BARCODE2–4`, `RAK`, `DEPTTUJUAN`, `KODESALES`, `JATUHTEMPO`, `NAMAKARTU`, `KETERANGAN`.)*

---

## 4. Temuan Utama & Rekomendasi Bisnis

Semua angka dihitung dari 3 file `_Clean` di `export_v2/` dan tersedia interaktif di `dashboard_sunmart.py`.
Jalankan dengan: `python -m streamlit run dashboard_sunmart.py`.

### 4.1 Pertanyaan Bisnis 1 — Prediksi Restock 7 Hari (1–7 Desember 2026)

Dari **7.232 produk** yang terjual pada 6 Oktober – 30 November 2026 (rata-rata harian = total `QTY × KONVERSI` ÷ 56; kebutuhan 7 hari = rata-rata × 7; dibandingkan dengan stok terakhir UTM per 30 November):

| Kategori | Jumlah Produk | Persentase | Keterangan |
|---|---|---|---|
| **Kritis — stok nol/minus** | **26** | 0,4% | Stok sudah kosong per 30 Nov |
| **Kritis — sisa ≤ 7 hari** | **100** | 1,4% | Diperkirakan habis 1–7 Des |
| **Total Kritis** | **126** | **1,7%** | Prioritas pengadaan minggu ini |
| **Segera Restock (8–14 hari)** | **77** | 1,1% | Jadwalkan pemesanan berikutnya |
| **Aman (> 14 hari)** | **7.029** | 97,2% | Stok cukup lebih dari 2 minggu |
| **Total** | **7.232** | 100% | Semua punya data stok UTM |

**Catatan perubahan angka:** hitungan awal (menjumlah `QTY` tanpa `KONVERSI`, jendela 5 Okt) menghasilkan 105 produk Kritis dari 7.273. Setelah satuan permintaan disamakan dengan satuan stok (`QTY × KONVERSI`) dan jendela dibetulkan menjadi tepat 56 hari (6 Okt – 30 Nov), hasil akhirnya **126 Kritis dari 7.232 produk**. Angka inilah yang dipakai di dashboard dan seluruh dokumen.

**Top 5 produk Kritis (kekurangan 7 hari terbesar, satuan dasar):**

| # | Produk (kode) | Stok 30 Nov | Kebutuhan 7 hari | Kurang | Sisa hari |
|---|---|---|---|---|---|
| 1 | Makarizo_Creambath Olive Extract 12x60ml (`800142384613`) | 309 | 2.292,4 | 1.983,4 | 0,9 |
| 2 | SoNice_Sosis Ayam 6(24x20g) (`8993110071119`) | 24 | 341,1 | 317,1 | 0,5 |
| 3 | Indra_Jelly Love 12x4s (`IndraLove`) | 13 | 236,0 | 223,0 | 0,4 |
| 4 | Pigeon_Teens TwoWayCake Fair Yellow (`8992771008878`) | 10 | 177,8 | 167,8 | 0,4 |
| 5 | Rinso_Perfume Essence 54(3+1X80g) (`8999999617097`) | 18 | 181,1 | 163,1 | 0,7 |

Total kekurangan 126 produk Kritis ≈ **4.417 unit** untuk 7 hari. Produk Kritis hanya 1,7% dari SKU aktif, tetapi menyumbang sekitar **39% volume penjualan** 56 hari terakhir (Makarizo saja ≈ 15%). Jadi restock yang tepat pada daftar pendek ini berdampak besar. Karena kebutuhan Makarizo jauh melampaui produk lain, sebaiknya pemilik memastikan apakah ada pembeli grosir langganan sebelum memesan dalam jumlah besar.

### 4.2 Pertanyaan Bisnis 2 — Penyesuaian Stok (Juni–November 2026)

Dari **146.806 baris mutasi UTM** pada **9.975 produk** (`Mutasi_Stok_Clean.xlsx`):

| Metrik (`DEPT = UTM`) | Hasil |
|---|---|
| Penyesuaian `STOK OPNAME` | **2.373 kejadian** |
| Pengeluaran non-jual `ITEM KELUAR` | **726 kejadian**, total nilai **Rp 27.752.176** |
| Total kejadian penyesuaian | **3.099** |
| Produk pernah disesuaikan | **2.715 dari 9.975 (27,2%)**; 7.260 produk (72,8%) tidak pernah |
| Sebaran kejadian per produk | 1 kali: 2.368 · 2 kali: 314 · 3 kali: 29 · 4 kali: 4 |
| Produk dengan > 2 kejadian | **33 produk (0,33%)** — prioritas cek fisik |

Produk dengan kejadian terbanyak (4 kejadian): Ovisure_Ovisure Gold 12x30g (3 opname, 1 item keluar, Rp 468.587), MR_Hand Gel Sanitizer Tea Oil 20x60ml, Wings_Sedaa Tasty Bakmi Ayam, dan NutriSari_Jeju Orange 4. Nilai `ITEM KELUAR` terbesar: Wyeth_S26 NutriSure Gold 6x900g (Rp 492.428), Ovisure Gold (Rp 468.587), dan Morinaga_Chil Mil 2 (Rp 399.761).

> [!NOTE]
> **Tentang selisih saldo 0%.** Pada `Mutasi_Stok_Clean.xlsx`, saldo sudah terekonsiliasi: setiap transisi `saldo sebelumnya + masuk − keluar` cocok dengan `SALDOQTY`, dan tidak ada stok minus. Artinya data ini **tidak dapat dipakai untuk mengukur selisih IPOS vs stok fisik**, dan 0% bukan bukti bahwa stok toko akurat. Selisih yang sebenarnya hanya tampak dari catatan `STOK OPNAME` dan `ITEM KELUAR` di atas. Angka antara seperti ~17% dari `clean_v2/mutasi_clean.csv` berasal dari proses cleaning versi awal terhadap data mentah yang berantakan, tidak dipakai sebagai temuan bisnis, dan disimpan hanya sebagai dokumentasi proses.

### 4.3 Rekomendasi Bisnis untuk Sun Mart
1. **Pesan 126 produk Kritis lebih dulu.** Mulai dari 26 produk stok nol, lalu produk dengan kekurangan terbesar (lihat Top 5). Kekurangan totalnya ≈ 4.417 unit untuk 7 hari. Konfirmasi dulu kebutuhan produk yang sangat besar (Makarizo) ke pemilik.
2. **Jadwalkan pemesanan 77 produk Segera Restock** (sisa 8–14 hari) pada pemesanan berikutnya, dan isi `STOKMIN` di IPOS agar ada patokan batas pesan ulang.
3. **Samakan satuan sebelum menghitung kebutuhan.** Produk yang dijual per dus/karton (`KONVERSI > 1`) akan tampak aman jika dihitung per kemasan. Gunakan satuan dasar yang sama untuk stok dan penjualan.
4. **Cek fisik lebih dulu 33 produk dengan > 2 penyesuaian**, lalu gilir produk yang pernah disesuaikan (2.715 produk). Untuk 7.260 produk lain, opname rutin bisa lebih jarang.
5. **Awasi barang keluar non-penjualan.** Total Rp 27,75 juta dalam 6 bulan. Catat barang rusak/kedaluwarsa terpisah dari `ITEM KELUAR` umum, dan beri alasan pada setiap pengeluaran.
6. **Pakai dashboard tiap awal minggu** untuk melihat daftar Kritis dan Segera Restock yang diperbarui.

---

## 5. Pemeriksaan Ketepatan & Keterbatasan

**Pemeriksaan yang sudah dilakukan:**
- Rekonsiliasi data bersih antar-tabel 100% (butir verifikasi di bagian 3).
- Konsistensi file ekspor dashboard: jumlah Kritis + Segera + Aman = total produk (7.232); total unit tren bulanan = KPI (398.000); rumus `rata_harian` dan `kebutuhan_7h` cocok di semua baris; tidak ada kode ganda atau stok kosong.
- Perbandingan daftar restock hasil DS dengan hasil layanan AI telah dijalankan menggunakan `bandingkan_ds_ai.py` (hasil lengkap tersimpan di `hasil_analisis/perbandingan_ds_vs_ai.csv`).
- [x] Cek manual 3 produk: `rata_harian × 56` di `restock_status.csv` sudah dicocokkan dengan total `QTY × KONVERSI` produk yang sama di Excel pada 6 Okt – 30 Nov.

**Catatan perbedaan hasil:** hasil di atas memakai **rata-rata sederhana (56 hari)** sebagai pembanding yang mudah dipahami pemilik, sedangkan layanan AI memakai metode dan cakupan data tersendiri sehingga hasil keduanya tidak harus sama.

### Hasil Perbandingan DS vs Layanan AI (`bandingkan_ds_ai.py`)

* **Cakupan Data:** 7.232 produk di DS vs 1.141 produk di file ekspor AI (`Restock Prioritas`).
* **Distribusi Status AI:** 1.052 Aman, 66 Segera restock, 23 Kritis.
* **Irisan Status Kritis:** 126 produk Kritis DS vs 23 produk Kritis AI → **23 beririsan (18,3% dari Kritis DS; 100% dari Kritis AI)**.

| Status DS \ Status AI | Aman | Kritis | Segera Restock | Tidak Ada di AI | Total DS |
| :--- | :---: | :---: | :---: | :---: | :---: |
| **Aman** | 975 | 0 | 0 | 6.054 | 7.029 |
| **Kritis** | 18 | 23 | 54 | 31 | 126 |
| **Segera Restock** | 59 | 0 | 12 | 6 | 77 |

**Ringkasan Temuan:**
- Seluruh produk yang berstatus **Kritis** di AI (23/23) juga berstatus **Kritis** di DS.
- Tidak ada produk berstatus **Aman** di DS yang masuk ke kategori **Kritis** maupun **Segera Restock** di AI.
- Terdapat perbedaan kategori pada sebagian produk Kritis DS: **54 produk** masuk *Segera Restock* di AI, **18 produk** masuk *Aman* di AI, dan **31 produk** tidak tercantum di file ekspor AI.