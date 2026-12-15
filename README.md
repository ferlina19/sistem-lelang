# Sistem Manajemen Lelang, Bazar & Kontak Nasabah
**PT Pegadaian (Persero) – Cabang Pasar Rumput**

Aplikasi web berbasis **R Shiny** yang terintegrasi secara *real-time* dengan **Google Sheets** sebagai basis data awan (*cloud database*) dan di-deploy melalui **Posit Connect Cloud** untuk mendukung operasional pra-lelang, eksekusi bazar/lelang hari-H, pemantauan kredit tombokan, serta otomatisasi pengingat nasabah jatuh tempo via WhatsApp.

---

## Fitur Utama (7 Modul Operasional)

1. **Input Pra-Lelang (`1_Pra_Lelang`)**
   - Input akad dan dukungan *multi-barang* dalam satu nomor akad.
   - Impor otomatis nomor kredit dan Uang Pinjaman (UP) dari laporan PDF serta migrasi rekap Excel lama.
   - Simulasi awal Harga UDA berdasarkan Harga Dasar Lelang Emas (HDLE) harian dan persentase pajak/biaya lelang.
2. **Eksekusi Lelang Hari-H / Bazar (`2_Lelang_Hari_H`)**
   - Penyesuaian taksiran ulang pembeli (karat, persentase kadar, dan berat bersih pembeli) dengan tetap mengunci data taksiran awal.
   - Penarikan barang `SISA` dari periode sebelumnya, penandaan status massal (`LAKU`, `SISA`, `PAJANG`), serta pembagian proporsional harga jual borongan/lot.
3. **Rekap Per Periode Cut-Off (`3_Rekap_Periode`)**
   - Ringkasan KPI keuangan per periode cut-off, perhitungan surplus, dan kalkulasi kewajiban tombokan per akad.
4. **Rekap Per Jenis Produk (`4_Rekap_Produk`)**
   - Evaluasi performa berdasarkan kategori produk (`KCA`, `FLEKSI`, `KRASIDA`, `TABUNGAN EMAS`, dan berbagai varian Logam Mulia).
5. **Bank Barang Sisa (`5_Bank_Barang_Sisa`)**
   - Pemantauan stok barang belum terjual lintas periode beserta sisa limit akad yang masih harus ditutup.
6. **Monitoring Kredit Tombokan (`6_Kredit_Tombokan`)**
   - Klasifikasi otomatis antara **Tombokan Aktual** (hasil penjualan < limit akad) dan **Potensi Tombokan** (estimasi harga UDA < limit akad).
7. **Kontak Nasabah & Pengingat WhatsApp (`7_Kontak_Nasabah`)**
   - Ekstraksi otomatis No. SBG, Nama Nasabah, dan hingga 2 nomor telepon (`WA 1` & `WA 2`) langsung dari PDF *Daftar Kredit Jatuh Tempo* / *Persiapan Lelang*.
   - Normalisasi nomor telepon ke format internasional (`628...`) dan tautan langsung *Click-to-Chat* WhatsApp dengan template pesan dinamis.

---

## Arsitektur & Teknologi

- **Frontend & Backend:** R (`shiny`, `bslib`, `DT`)
- **Database Cloud:** Google Sheets API (`googlesheets4`) dengan 9 lembar kerja tersinkronisasi otomatis
- **Ekstraksi & Laporan:** `pdftools`, `stringr`, `readxl`, `openxlsx`
- **Hosting:** Posit Connect Cloud

---

## Akses Aplikasi & Pengembang

- **Live App:** https://01a2755b-9b3d-01ac-63b8-96fbce66007a.share.connect.posit.cloud/
- **Pengembang:** Ferlina Anugrah Gea — Program Studi Statistika, FMIPA Universitas Negeri Jakarta (UNJ)

