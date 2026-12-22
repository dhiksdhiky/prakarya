# Formulir Permohonan Otomatis (Pelayanan TPT)

Project VBA ketiga yang saya buat waktu bertugas di KP2KP Pinrang. Sebenernya start pengerjaannya masih di awal-awal mulai belajar VBA (bareng sama project lainnya), jadi dibanding yang lain ini termasuk yang paling ribet bikinnya dan tampilannya masih apa adanya. Saking sering nemu error pas ngulik, saya sampai bikin daftar catatan "errors and updates" sendiri di pojok sheet Excel buat nandain bug mana aja yang udah beres.

Latar belakangnya sederhana: sebelum era Coretax, hampir semua permohonan di loket pelayanan masih pakai formulir fisik. Karena pengajuannya ada tiap hari sepanjang tahun, nulis manual data dasar berulang kali itu bikin antrean lambat dan rawan human error (baik dari petugas maupun Wajib Pajak). Tujuannya biar isian dasar formulir bisa otomatis keisi, dicetak, Wajib Pajak tinggal cek ulang dan tanda tangan.

### Tampilan Aplikasi & Kodingan

![Tampilan Awal Pop-up Cetak Formulir](./screenshots/form-01-popup-awal-dan-daftar-formulir.png)

![Contoh Hasil Formulir Siap Cetak](./screenshots/form-02-hasil-formulir-siap-cetak.png)

![Syarat Pengajuan, Riwayat Inputan, & Catatan Errors](./screenshots/form-03-syarat-dokumen-riwayat-dan-changelog.png)

![Kode VBA Auto-Sync Daftar Sheet](./screenshots/form-04-kode-vba-auto-sync-sheet.png)

### Daftar Fitur

1. **Kompilasi 15 Formulir Permohonan + 3 Lampiran Siap Cetak**
   Mengumpulkan 15 jenis formulir permohonan rutin (seperti Permintaan Kembali, Pengaktifan/Penetapan NE, Perubahan Data OP/Badan/IP, Pengukuhan/Pencabutan PKP, EFIN, Sertel, PBK, sampai UMKM 500 Juta) ditambah 3 surat pernyataan lampiran dalam satu file biar gak perlu cari-cari file template satu per satu di komputer.

2. **Auto-Isi Identitas Wajib Pajak ke Semua Formulir**
   Dirancang buat disandingkan dengan data master/inputan identitas Wajib Pajak, jadi pas dicetak data dasar (seperti Nama dan NPWP yang otomatis dipecah per kotak huruf) langsung terisi rapi di lembar formulirnya. *(Untuk versi arsip di repo ini, isian menggunakan input manual lewat pop-up form tanpa data Wajib Pajak asli).*

3. **Panduan Syarat Permohonan di Pop-up (`Formulir.bas`)**
   Di dalam pop-up pemilihan formulir, setiap kali petugas memilih jenis permohonan (dan jenis WP: Orang Pribadi / Badan / IP), daftar syarat kelengkapan dokumennya langsung muncul otomatis di kotak catatan di bawahnya.

4. **Log Riwayat Inputan / Recall 10 Data Terakhir (`inputmanual.bas`)**
   Menyimpan maksimal 10 riwayat inputan WP terakhir (lengkap dengan waktu input) di tabel `Riwayat Inputan`. Bisa dibuka lewat tombol `DB` (yang otomatis melebarkan jendela UserForm) dan dipanggil ulang kalau mau cetak formulir lain buat WP yang sama.

5. **Auto-Sync Daftar Sheet Formulir (`Sub lagi` di `Sheet1.bas`)**
   Kalau suatu saat mau nambah sheet formulir baru atau lampiran baru (berawalan `Lamp.`), tinggal klik tombol `Perbarui sheet (Formulir)` dan skripnya otomatis memindai semua sheet yang ada, memisahkan formulir utama dengan lampiran, lalu memunculkannya di dropdown pop-up.

---

### File Excel & Isi Folder `src/`

Kalau mau coba buka aplikasinya langsung, filenya ada di sini:
- **[`FORMULIR PERMOHONAN OTOMATIS.xlsm`](./FORMULIR%20PERMOHONAN%20OTOMATIS.xlsm)** (file Excel aplikasi, VBA tidak dipassword).

Seluruh modul dan form VBA juga sudah saya export ke folder [`src/`](./src) supaya bisa dibaca langsung di GitHub:
- [`ThisWorkbook.bas`](./src/ThisWorkbook.bas) - Event pas file dibuka (langsung buka sheet `Form` dan munculin pop-up `Formulir.Show`).
- [`Sheet1.bas`](./src/Sheet1.bas) - Kodingan di sheet utama `Form`, termasuk `Masukkansheets_Click` dan `Sub lagi()` buat fitur auto-sync daftar formulir & lampiran.
- [`Formulir.bas`](./src/Formulir.bas) - Kodingan utama UserForm `Cetak Formulir Permohonan` (pilih jenis form, toggle OP/Badan/IP, tampilan syarat di `MultiPage`, animasi buka/tutup panel `DB`, sampai tombol cetak).
- [`inputmanual.bas`](./src/inputmanual.bas) - Form input Nama & NPWP manual (validasi panjang 15 atau 20 digit + sistem antrean maksimal 10 riwayat inputan).
- [`Lamp.bas`](./src/Lamp.bas) - Pop-up pilihan cetak surat pernyataan lampiran tambahan.
- [`Module1.bas`](./src/Module1.bas) - Fungsi navigasi balik ke `Home`, konfirmasi print, dan daftar nama sheet utuh (`sheetasli`).
- [`Module2.bas`](./src/Module2.bas) - Custom function `filterNAMA` buat memisahkan NPWP & Nama serta helper `pindahlampiran`.
- [`Sheet4.bas`](./src/Sheet4.bas) - Event pembersih kotak input di sheet `Permintaan Kembali`.
