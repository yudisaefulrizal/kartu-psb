# Kartu peserta Al Yusro

Halaman statis dengan ekspor PDF A4 langsung di browser. Buka melalui web server; tidak memerlukan layanan API atau CDN.

Untuk menjalankan lokal:

```sh
python3 -m http.server 8080 --bind 127.0.0.1
```

Buka http://127.0.0.1:8080. Klik **Pilih file Excel**, pilih workbook `.xlsx` atau `.xls`, lalu klik **Ekspor PDF A4** untuk mengunduh seluruh kartu dari data aktif. Pencarian hanya memfilter tabel, bukan isi PDF. Jika workbook memiliki beberapa lembar, gunakan pilihan **Lembar Excel**. Sumber data aktif dan jumlah peserta tampil di halaman.

PDF: A4 landscape (297 × 210 mm), 2 kolom × 3 baris, jarak 6 mm. Ukuran kartu utuh 115,6 × 54 mm: kartu utama 85,6 × 54 mm ditambah kupon antrean 30 × 54 mm di kanan. Kupon memuat kotak tulis kosong 23 × 12 mm dan salinan nomor pendaftaran. Gunting pada garis putus-putus untuk memisahkan kupon. Garis pemisah selalu dicetak; tanda potong tepi luar bisa dinonaktifkan. Teks dan font tertanam di PDF; latar digunakan ulang agar file tetap kecil. Cetak menggunakan Actual size / 100%.

## Memperbarui data

Gunakan **Pilih file Excel** langsung di halaman, tanpa mengganti file proyek atau menjalankan skrip. Kolom yang diperlukan: **Nama Peserta** dan **Nomor Pendaftaran**; urutannya bebas. Tombol **Unduh template Excel** menyediakan contoh format. Nama dan nomor wajib terisi, nomor tidak boleh duplikat. Baris tanpa nama dan nomor dilewati. Format teks nomor (termasuk nol di depan yang disimpan atau diformat di Excel) dipertahankan. Impor gagal tidak mengganti data aktif.

File pilihan dibaca lokal di browser dan tidak diunggah ke server. Pilihan berlaku selama halaman terbuka; setelah memuat ulang, data bawaan digunakan kembali. Untuk memperbarui data bawaan permanen, ganti workbook `data_santri_20260926_085522.xlsx` lalu jalankan `python3 scripts/import-data.py`. Hanya nama dan nomor pendaftaran diekstrak ke `assets/participants.json`.

Pembaca Excel menggunakan SheetJS CE 0.20.3 yang disimpan lokal, sesuai [dokumentasi distribusi resmi](https://docs.sheetjs.com/docs/getting-started/installation/standalone/). Lisensi terdapat di `assets/LICENSE-SheetJS.txt`.

Apache membaca `.htaccess` untuk memblokir unduhan Excel sumber dan listing direktori. Untuk Nginx, tambahkan aturan penolakan akses file `.xlsx`, `scripts/`, dan `node_modules/` pada konfigurasi server. Server Python di atas hanya untuk pengujian lokal.

Font: Libre Baskerville Bold dan Source Sans 3 Regular/Semibold. Desain dominan putih dengan teks biru gelap, aksen emas tipis, dan motif geometris samar yang dibuat dengan canvas; logo memakai PNG asli. Pustaka PDF dan font disimpan lokal.
