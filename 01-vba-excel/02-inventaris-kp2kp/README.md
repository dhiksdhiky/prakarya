# Aplikasi Inventaris & Stok Souvenir KP2KP Pinrang

Project kedua yang saya buat pakai VBA Excel waktu bertugas di KP2KP Pinrang (2022).

Latar belakangnya sederhana: selain musim SPT di awal tahun, kantor cabang juga rutin bikin kegiatan penyuluhan yang butuh banyak souvenir buat peserta. Karena jenis dan jumlahnya lumayan banyak, kadang suka salah hitung atau bingung waktu atasan tanya sisa stok dan lokasi penyimpanannya. Dari situ saya coba bikin aplikasi pencatatan keluar-masuk barang sederhana pakai Excel.

Karena bukan yang pertama kali ngulik VBA, pengerjaannya relatif lebih cepat daripada project helper SPT sebelumnya, jadi sempat juga merhatiin tampilannya biar agak rapi. Meskipun ujung-ujungnya aplikasi ini gak jadi dipakai di kantor (karena nyatet manual di kertas waktu itu masih dirasa cukup), project ini cukup berkesan karena jadi tempat pertama saya nyoba konsep database sederhana kayak ID barang, log transaksi, sampai fitur hapus data yang gak langsung hilang.

### Tampilan Aplikasi

![Halaman Utama Database Inventaris](./screenshots/inv-01-home-database.png)

![Form Input Data & Upload Gambar](./screenshots/inv-02-form-input-dan-gambar.png)

![Preview Database & Foto Barang](./screenshots/inv-03-view-database-preview-foto.png)

![Pop-up Login Petugas & Tab Rekam](./screenshots/inv-04-popup-login-petugas-dan-rekam.png)

### Daftar Fitur

1. **Tiga Menu Utama (`HOME`, `REKAM`, & `TUTORIAL & DB`)**
   - `HOME` buat tampilan awal dan daftar stok souvenir/BMN yang masih ada.
   - `REKAM` buat input transaksi keluar, masuk, atau pindah lokasi barang sekaligus nyimpan log riwayatnya.
   - `TUTORIAL & DB` buat kustomisasi daftar dropdown (misal ada tambahan ruangan baru, lemari baru, posisi rak, kondisi barang, sampai daftar admin).

2. **Tab Tambahan (`DELETED DATA` & `PRINT`)**
   - Kalau ada barang yang dihapus dari database, datanya gak langsung hilang tapi dipindahin ke tab `DELETED DATA` buat catatan riwayat penghapusan.
   - Tombol `PRINT` buat langsung bikin ringkasan laporan daftar BMN & souvenir terbaru buat atasan.

3. **Pilih User di Awal Login (`frmAdmin.bas`)**
   Begitu file dibuka, langsung muncul pop-up wajib pilih nama petugas. Nama yang dipilih diset ke `Application.UserName` supaya setiap kali ada input barang, mutasi, atau hapus data, otomatis ketahuan siapa petugas yang ngerjain.

4. **Auto-Generate Kode Barang (`mInputData.bas`)**
   Semacam bikin ID otomatis buat masing-masing barang sesuai kategorinya: `S` buat Souvenir, `B` buat BMN, dan `N` buat Non-BMN. Counter nomornya bisa diatur di tab `TUTORIAL & DB`.

5. **Upload & Preview Foto Barang (`Sub Load_Gambar` di `mInputData.bas`)**
   Pas input barang baru, bisa sekalian upload foto fisiknya. Skripnya otomatis bikin folder `Gambar Barang` di sebelah file Excel, meng-copy sekaligus me-rename file fotonya sesuai kode barang (misal `S-001.jpeg`), dan menampilkannya langsung pas buka menu preview database.

---

### File Excel, Video Demo, & Isi Folder `src/`

Kalau mau coba buka aplikasinya langsung atau nonton video demo singkatnya, filenya ada di sini:
- **[`INVENTARIS.xlsm`](./INVENTARIS.xlsm)** (file Excel aplikasi, VBA tidak dipassword. Untuk unprotect sheet kalau butuh edit manual, password sheet di kodingannya adalah `dhikarahim`).
- **[`inventaris.mp4`](./inventaris.mp4)** (video rekaman demo tampilan & fitur aplikasi).

Seluruh modul dan form VBA juga sudah saya export ke folder [`src/`](./src) supaya bisa dibaca langsung lewat GitHub:
- [`ThisWorkbook.bas`](./src/ThisWorkbook.bas) - Event pas file dibuka (munculin login petugas & nyembunyiin gridlines/headings).
- [`frmAdmin.bas`](./src/frmAdmin.bas) - Kodingan pop-up pemilihan nama petugas (tombol close `X` dimatiin biar gak bisa di-skip).
- [`frmData.bas`](./src/frmData.bas) - Kodingan UserForm input barang baru, validasi isian, preview database, sampai hapus data.
- [`mInputData.bas`](./src/mInputData.bas) - Modul proses simpan data, auto-generate kode barang, `Load_Gambar` (auto bikin folder & copy foto), dan fungsi print laporan.
- [`frmRekam.bas`](./src/frmRekam.bas) & [`mRekam.bas`](./src/mRekam.bas) - Kodingan form transaksi mutasi stok (Masuk, Keluar, dan Pindah Lokasi).
- [`mSheet.bas`](./src/mSheet.bas) - Pengaturan navigasi tombol sidebar, warna merah otomatis buat stok yang habis (`0`), serta protect/unprotect sheet.
