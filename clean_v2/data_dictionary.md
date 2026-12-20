# Kamus data (tambahan ronde 2)

Kolom lain: lihat log_cleaning.md di folder clean/.

| Kolom | Arti |
|---|---|
| kode_item_asli | Kode sebelum diselaraskan ke kode master (beda nol di depan). |
| is_kode_diselaraskan | True jika kode diubah agar cocok dengan master produk. |
| is_kode_tidak_di_master | True jika kode tidak ada di master produk (yatim). |
| is_kode_test | True jika kode uji/dummy (BRG-BARU, 99999, TEST..., kode sangat panjang). Sebaiknya dikeluarkan dari analisis. |
| qty_bersih | Qty yang disarankan dipakai. Memakai qty_usulan hanya jika subtotal membuktikan qty asli salah ketik. |
| status_qty_v2 | NORMAL / TYPO_TERBUKTI_DIKOREKSI / BESAR_DIDUKUNG_SUBTOTAL (qty besar tapi sah) / TYPO_TIDAK_TERBUKTI_REVIEW. |
| flag_negatif_bukti_lemah | True jika qty negatif yang di-abs() tidak didukung subtotal. |
| saldo_sebelumnya | saldo_qty baris sebelumnya untuk produk dan lokasi yang sama. |
| selisih_transisi | saldo_qty dikurangi (saldo_sebelumnya + masuk - keluar). |
| flag_saldo_transisi_tidak_cocok | True jika selisih_transisi tidak 0. Lebih adil daripada flag kumulatif lama. |

## Daftar kolom produk_clean

kode_item, nama_item, jenis, merek, satuan1, satuan2, barcode1, konversi1, konversi2, harga_pokok1, harga_pokok2, harga_jual1, harga_jual2, komisi_sales1, stok, stok_min, tipe, serial, dept, supplier, konsinyasi, sistem_hpp, keterangan, pajak_include, sumber_file, brand_dari_nama, is_stok_minus, is_harga_jual_negatif, is_kode_non_angka, is_kode_o_mencurigakan, is_kode_barcode_beda_nol

## Daftar kolom mutasi_clean

tanggal, tanggal_asli, no_transaksi, tipe_transaksi, jenis_mutasi, lokasi, dept, dept_tujuan, kode_item, nama_item, brand_dari_nama, satuan, konversi, qty_masuk, qty_keluar, saldo_qty, harga_pokok, nilai_masuk, nilai_keluar, referensi, user, keterangan, is_tanggal_diperbaiki, is_tanggal_ambigu, is_qty_mutasi_ambigu, saldo_hitung, selisih_saldo, flag_saldo_tidak_cocok, is_stok_minus, is_kode_ada_di_produk, kode_item_asli, is_kode_diselaraskan, is_kode_tidak_di_master, is_kode_test, saldo_sebelumnya, selisih_transisi, flag_saldo_transisi_tidak_cocok

## Daftar kolom penjualan_clean

no_transaksi, tanggal, jam, tipe_transaksi, dept, kode_pelanggan, nama_pelanggan, kode_sales, user_kasir, cara_bayar, jatuh_tempo, no_urut, kode_item, nama_item, jenis, merek, satuan, konversi, qty, harga_jual, potongan_persen, subtotal, harga_pokok, potongan_faktur, total_faktur, bayar_tunai, bayar_kartu, nama_kartu, kembali, keterangan, sumber_sheet, brand_dari_nama, jenis_mutasi, tipe_pelanggan, tanggal_asli, is_tanggal_diperbaiki, is_tanggal_ambigu, is_jam_kosong, waktu_transaksi, qty_asli, label_qty, is_outlier_qty, status_validasi_qty, qty_usulan, is_kode_ada_di_produk, kode_item_asli, is_kode_diselaraskan, is_kode_tidak_di_master, is_kode_test, status_qty_v2, qty_bersih, flag_negatif_bukti_lemah
