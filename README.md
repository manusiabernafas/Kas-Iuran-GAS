# Kas & Iuran Warga (Google Apps Script + Google Sheets)

Aplikasi web gratis untuk bendahara RT/RW, perumahan, masjid, arisan, atau komunitas:

- **Halaman warga (publik):** saldo kas, grafik masuk/keluar 6 bulan, pengeluaran per pos, transaksi terbaru, dan **cek iuran sendiri** (pilih nama + 4 digit terakhir nomor WA).
- **Panel bendahara (`?page=admin`):** catat iuran beberapa bulan sekaligus (termasuk bayar di muka), catat pemasukan/pengeluaran kas, rekap iuran per warga per bulan, tombol **Ingatkan WA** untuk warga yang menunggak, dan unduh laporan CSV (Excel).

Tanpa hosting dan tanpa database server. Semua data di Google Sheets milikmu.
Dibuat oleh **Papicode** · https://www.papicode.id

## Cara pasang (±10 menit)

1. Buat Google Spreadsheet baru di https://sheets.new.
2. Buka **Ekstensi → Apps Script**.
3. Tempel isi `Code.gs`. Buat file HTML `Index`, `Admin`, dan `Css` (tanpa `.html`) lalu tempel isinya. Di **Project Settings**, centang *Show "appsscript.json"* lalu ganti isinya dengan file dari folder ini.
4. Pilih fungsi **setup** → **Run** → izinkan akses (**Advanced → Go to ... → Allow**).
5. Isi sheet **Pengaturan** (nama komunitas, iuran bulanan, bulan mulai, cara bayar, nomor WA bendahara) dan **wajib ganti `password_admin`**. Isi sheet **Warga**: Kode (misal W01), Nama, Blok/No, No WA (format 62...), Iuran Khusus (kosongkan jika sama), Aktif.
6. **Deploy → New deployment → Web app**: *Execute as* **Me**, *Who has access* **Anyone** → salin URL.
7. Bagikan URL ke grup warga. Panel bendahara: tambahkan `?page=admin` di akhir URL.

Jalankan **buatDataContoh** di spreadsheet percobaan untuk melihat contoh 24 warga dan 6 bulan transaksi.
Setiap mengubah kode: **Deploy → Manage deployments → Edit → New version → Deploy**.

## Privasi & keamanan

- Halaman publik tidak menampilkan nomor WA. Iuran di riwayat publik diringkas per hari (tanpa nama). Set `tampilkan_nama_publik` = `TIDAK` agar daftar nama juga disembunyikan (warga mengisi kode warga).
- Cek iuran butuh 4 digit terakhir nomor WA dan dibatasi 6 percobaan per 15 menit.
- Sesi bendahara memakai token HMAC; mengganti password di sheet membatalkan semua sesi lama.
- Pencatatan iuran memakai LockService, sehingga bulan yang sama tidak tercatat dua kali.
- Ekspor CSV aman dari formula injection di Excel.

## Lisensi

Gratis untuk dipakai dan dimodifikasi. Tidak boleh dijual ulang sebagai source code tanpa perubahan berarti.
