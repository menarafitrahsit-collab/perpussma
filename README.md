# Perpustakaan Sekolah

Aplikasi perpustakaan sekolah berbasis **Google Apps Script + Google Sheets**. Gratis, tanpa server.

![Dashboard admin](docs/admin-cerah.png)

## Fitur
- **Dashboard petugas**: ringkasan, peminjaman terbaru, kategori koleksi, statistik, buku terlambat, dan **buku trending**.
- **Dashboard siswa/guru** (`?mode=siswa`): login dengan nomor anggota, lanjut membaca, kategori, riwayat bacaan, perpustakaan digital, dan buku trending.
- Input buku lewat scan ISBN/QR/barcode, foto sampul (OCR), atau Excel; pinjam dan kembali dengan scan; kartu anggota dan label QR.
- Perpustakaan digital dari folder Google Drive (PDF/EPUB) dengan pembaca bawaan dan terjemahan.
- Tema **cerah dan gelap** (tombol di bilah atas).

| Mode gelap | Dashboard siswa |
|---|---|
| ![gelap](docs/admin-gelap.png) | ![siswa](docs/siswa.png) |

## Buku trending
Skor = pinjam 30 hari x3 + total pinjam + pembaca 30 hari x2 + total pembaca. Hasil di-cache 10 menit. Bila belum ada data, yang tampil buku terbaru.

## Pemasangan
1. Buat Google Spreadsheet baru, lalu **Extensions > Apps Script**.
2. Salin isi `src/Code.gs` dan `src/Index.html` (file HTML dengan nama `Index`). Aktifkan layanan **Drive API** (Services > +) untuk OCR.
3. Jalankan fungsi `setup()` sekali dan beri izin.
4. **Deploy > New deployment > Web app**. Isi Execute as: *Me*, lalu atur siapa yang boleh mengakses.
5. Dashboard siswa: tambahkan `?mode=siswa` di akhir URL. Daftar anggota ada di sheet `Anggota`.

Atau pakai [clasp](https://github.com/google/clasp): salin `.clasp.json.example` menjadi `.clasp.json`, isi `scriptId`, lalu `clasp push`.

## Catatan keamanan
- Tampilan siswa hanya menyembunyikan menu petugas; **bukan pengaman**. Batasi akses Web App (mis. hanya akun sekolah) bila data sensitif.
- Jangan commit `.clasp.json`, data Spreadsheet, atau tautan deployment pribadi.
- Data dan file Drive tidak termasuk dalam repositori ini.

## Lisensi
MIT, lihat `LICENSE` (isi nama Anda di baris copyright).
