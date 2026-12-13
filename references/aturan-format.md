# Aturan format laporan praktikum UAD

Diringkas dari `assets/Template_Laporan_Praktikum_UAD.docx`. Skrip `scripts/buat_laporan.py` sudah menerapkan semuanya.

## Struktur
Sampul, lalu tiga bagian: I. *Pre Test*, II. Hasil Praktikum (diakhiri Ulasan Praktikum), III. *Post Test*.
Sampul berisi: LAPORAN PRAKTIKUM, mata praktikum, Materi, judul pertemuan, hari tanggal dan sesi, logo, Disusun Oleh (nama, NIM), PROGRAM STUDI S1 INFORMATIKA, FAKULTAS TEKNOLOGI INDUSTRI, UNIVERSITAS AHMAD DAHLAN, tahun.

## Halaman dan huruf
- Margin atas, bawah, kiri, kanan masing-masing 3 cm.
- Calibri 11 untuk seluruh isi, termasuk keterangan gambar dan tabel. Catatan kaki Calibri 10.
- Kode program: Courier New 10, spasi 1, diberi nomor baris.
- Kata atau istilah asing dicetak miring, kecuali menjadi nama sub bab.

## Gambar
- Setiap gambar dijelaskan atau dirujuk di teks, punya nama, dan punya nomor.
- Nomor dan nama di bawah gambar, rata tengah, nama berformat Capital Each Word, dan harus satu halaman dengan gambarnya.
- Format nomor: Gambar [bab].[urut], misalnya Gambar 2.3. Di sini bab = I, II, III pada struktur di atas.

## Tabel
- Setiap tabel dirujuk di teks. Huruf satu tingkat lebih kecil (10), spasi 1.
- Nomor dan nama di atas tabel, rata tengah, Capital Each Word, satu halaman dengan tabelnya.
- Format: Tabel [bab].[urut]. Nama kolom wajib ada. Usahakan tidak terpotong dua halaman; kalau terpaksa, judul kolom diulang.

## Kode program
- Ditulis dalam bingkai dengan nomor baris. Courier New 10, spasi 1.
- Penomoran seperti gambar (di bawah): Kode Program [bab].[urut].

## Asumsi yang dipakai skrip (bisa diubah)
- Kertas A4 (file template aslinya berukuran Letter dan margin 2,54 cm, tidak cocok dengan aturannya sendiri, jadi aturan teks yang diikuti).
- Spasi isi 1,5 (template tidak menyebut). Ubah lewat `spasi_isi` di spesifikasi.
