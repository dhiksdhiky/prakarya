# Billing Banyak & Pengantar Pos (Printilan Penutup Era VBA)

Dua project terakhir yang lebih simpel dibanding 3 project sebelumnya, sekaligus penutup arsip prakarya VBA Excel waktu masih bertugas di KP2KP Pinrang (2021 - 2022).

---

### 1. Billing Banyak (`BILLING BANYAK.xlsm`)

Kabupaten Pinrang termasuk salah satu daerah penghasil padi terbesar di Sulawesi Selatan. Sebelum aturan batas omzet 500 juta gak kena pajak, banyak petani dan pelaku usaha yang datang setahun sekali buat rapel bayar pajak 12 bulan sekaligus (bahkan sampai 4 tahun ke belakang).

Kalau dicetak biasa dari sistem, keluarnya 1 kertas untuk setiap kode billing, jadi boros kertas dan sering bikin Wajib Pajak bingung pas mau bayar. Lewat Excel sederhana ini, semua kode billing lintas tahun bisa dirangkum jadi satu lembar halaman rapi, lengkap sama hitungan jumlah bulan dan total nominal biar WP bisa validasi sendiri.

![Tampilan Billing Banyak](./screenshots/bill-01-billing-banyak.png)

Isinya simpel banget:
- Ada 2 sheet mode: **`nominal sama`** (buat pajak yang nominal tiap bulannya sama rata, otomatis hitung jumlah bulan & total) dan **`nominal beda2`** (kalau nominal tiap bulannya beda-beda).
- Tombol **PRINT!** (atau shortcut `Ctrl+Q`) dengan validasi singkat supaya gak lupa isi nama WP dan nominal sebelum cetak.

---

### 2. Pengantar Pos & Cetakan Tempelan Amplop (`Pengantar Pos pinrang.xls`)

Project receh yang sebenernya gak jadi dipakai sama sekali waktu itu. Berawal dari stok amplop kaca (yang bolong bagian nama dan alamat) di kantor lagi habis, akhirnya saya iseng bikin automasi buat mengubah daftar panjang alamat penerima surat dinas jadi 2 output sekaligus:
1. **Daftar Pengeposan Surat Dinas Pemerintah (`Surat (2)`)** buat kelengkapan administrasi dan tanda terima ke bagian umum / kantor pos.
2. **Cetakan Tempelan Amplop (`tempel surat`)** yang otomatis nyusun alamat ke dalam kotak-kotak rapi per 8 penerima lalu nge-wrap menyamping ke kolom kanan (format Landscape, 128 alamat cuma jadi 4 halaman siap gunting dan tempel).

![Kode VBA Sub bisa dan GoTo ambyar](./screenshots/pos-01-kode-vba-bisa-ambyar.png)

![Kode VBA Loop Penyusun Kolom Amplop](./screenshots/pos-02-kode-vba-loop-amplop.png)

---

### File Excel, Video Demo, & Isi Folder `src/`

File aplikasi dan video demo singkatnya ada di sini:
- **[`BILLING BANYAK.xlsm`](./BILLING%20BANYAK.xlsm)** (file Excel rekap kode billing).
- **[`Pengantar Pos pinrang.xls`](./Pengantar%20Pos%20pinrang.xls)** (file Excel daftar pengeposan & label amplop, VBA sudah terbuka tanpa password; seluruh nomor telepon sudah disamarkan jadi dummy dan sheet data non-publik sudah dibersihkan).
- **[`pengantar-pos-demo.mp4`](./pengantar-pos-demo.mp4)** (video demo singkat cara kerja generator pengantar pos & label amplop).

Seluruh skrip VBA dari kedua file juga sudah saya export ke folder [`src/`](./src) supaya bisa langsung dibaca di GitHub:
- **Billing Banyak ([`src/billing-banyak/`](./src/billing-banyak)):**
  - [`Module2.bas`](./src/billing-banyak/Module2.bas) - Validasi & fungsi print untuk mode nominal sama dan beda-beda.
  - [`Sheet1.bas`](./src/billing-banyak/Sheet1.bas) & [`Sheet4.bas`](./src/billing-banyak/Sheet4.bas) - Navigasi pindah sheet dan auto-reset isian biar gak salah cetak nama WP sebelumnya.
  - [`ThisWorkbook.bas`](./src/billing-banyak/ThisWorkbook.bas) - Event simpan otomatis saat file ditutup.
- **Pengantar Pos ([`src/pengantar-pos/`](./src/pengantar-pos)):**
  - [`ThisWorkbook.bas`](./src/pengantar-pos/ThisWorkbook.bas) - Fungsi `BUAT`, `HAPUS`, dan `PINDAH` buat gandain template surat pengantar dan mindahin ratusan baris data penerima.
  - [`Module2.bas`](./src/pengantar-pos/Module2.bas) - Fungsi `Sub bisa()` (lengkap dengan label `GoTo ambyar`) yang nyusun daftar alamat ke kotak-kotak label amplop menyamping per 8 baris.
