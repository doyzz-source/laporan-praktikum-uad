---
name: laporan-praktikum-uad
description: Membuat laporan praktikum Informatika UAD (Universitas Ahmad Dahlan) berformat .docx sesuai template resmi, dari bahan yang dikirim pengguna (foto, tangkapan layar, file kode, ZIP, soal pre test dan post test). Gunakan saat pengguna menyebut laporan praktikum, pre test, post test, atau mengirim bahan praktikum dan ingin laporannya jadi.
---

# Laporan Praktikum UAD

Mengubah bahan praktikum menjadi laporan Word yang siap dikumpulkan. Format mengikuti `assets/Template_Laporan_Praktikum_UAD.docx` (ringkasan aturan: `references/aturan-format.md`).

Identitas bawaan pengguna: **Damar Ardiansyah Saputra, NIM 2500018253**, Program Studi S1 Informatika, Fakultas Teknologi Industri, Universitas Ahmad Dahlan. Pakai ini kecuali pengguna menyebut yang lain.

## Alur kerja

1. **Baca semua bahan.** ZIP: ekstrak dulu. Foto dan tangkapan layar: lihat satu per satu. File kode: baca isinya. Catat apa yang ada dan apa yang belum.
2. **Tanyakan yang kurang, maksimal 3 pertanyaan sekaligus.** Wajib ada: mata praktikum, judul pertemuan, hari tanggal dan sesi, tahun. Bagian Pre Test dan Post Test butuh soal dan jawaban dari pengguna. Jangan lanjut menebak.
3. **Tulis spesifikasi JSON** (format di bawah), lalu jalankan:
   `python3 scripts/buat_laporan.py spesifikasi.json Laporan.docx`
   Jalankan dari folder skill ini, atau pakai path lengkap ke skrip.
4. **Baca peringatan skrip.** Perbaiki gambar yang hilang atau gambar, tabel, kode yang belum dirujuk di teks.
5. **Periksa tampilan.** Ubah ke PDF dan lihat halamannya sebagai gambar. Pastikan nomor dan nama gambar satu halaman dengan gambarnya, tabel tidak terpotong, dan kode terbaca.
6. **Kirim file** `.docx` ke pengguna. Sertakan PDF kalau diminta. Sebutkan singkat bagian mana yang masih perlu diisi atau dicek pengguna.

## Aturan isi (jangan dilanggar)

- **Jangan mengarang.** Hasil, angka, keluaran program, dan jawaban soal harus berasal dari bahan pengguna. Kalau tidak ada, tulis "Belum ada data" di laporan dan tanyakan ke pengguna. Jangan membuat tangkapan layar atau keluaran palsu.
- Jawaban Pre Test dan Post Test yang hanya berupa foto atau scan: masukkan sebagai gambar (blok `gambar`) di bagian itu.
- Setiap gambar, tabel, dan kode **dijelaskan di teks** dengan rujukan `{gambar:id}`, `{tabel:id}`, `{kode:id}`. Skrip mengganti rujukan itu menjadi nomor yang benar (misal "Gambar 2.1"), jadi jangan menulis nomor manual.
- Istilah asing ditulis `*miring*` (contoh `*base case*`). Nama gambar, tabel, dan kode otomatis jadi Capital Each Word.
- **Ulasan Praktikum** di akhir bagian Hasil: 1 sampai 3 paragraf tentang apa yang dipelajari dan temuan penting, berdasarkan hasil nyata.
- Bahasa Indonesia baku, kalimat pasif dan objektif. Hindari kalimat klise pembuka seperti "di era globalisasi".

## Program Post Test yang belum selesai atau error

Kalau program *Post Test* dari pengguna belum selesai, belum bisa dijalankan, keluarannya salah, atau terlihat hampir jadi (dari kode, foto, maupun tangkapan layar), ikuti urutan ini:

1. **Tanyakan dulu kepada pengguna** apakah program itu mau diselesaikan atau diperbaiki oleh agen. Jangan langsung memperbaiki, mengganti, atau menulis ulang program pengguna tanpa persetujuannya.
2. **Kalau pengguna setuju**, bagian *Post Test* di laporan wajib menampilkan dua versi secara berurutan:
   - **Sebelum perbaikan:** kode, foto, dan tangkapan layar asli dari pengguna, dimasukkan apa adanya tanpa diubah.
   - **Setelah perbaikan:** kode hasil perbaikan agen, ditampilkan sesudah versi aslinya supaya perubahan yang dilakukan terlihat.
3. Di antara kedua versi itu, agen wajib memberi tahu dan menuliskan **analisis error**:
   - bagian program mana yang error atau belum selesai (sebutkan baris, fungsi, atau perintahnya),
   - apa penyebab errornya,
   - perbaikan apa yang dilakukan pada bagian tersebut.
4. Sesudah kode hasil perbaikan, tampilkan **output perbaikan**: keluaran nyata program setelah diperbaiki, dari hasil eksekusi yang benar-benar dijalankan atau tangkapan layar nyata dari pengguna. Jangan mengarang output dan jangan membuat tangkapan layar palsu. Kalau program hasil perbaikan belum bisa dijalankan atau outputnya belum ada, tulis "Belum ada data" dan sampaikan kepada pengguna bagian itu masih perlu dilengkapi.
5. **Kalau pengguna tidak setuju** programnya diperbaiki, masukkan program apa adanya, tuliskan bahwa program belum selesai, dan jangan mengarang kelanjutan kode maupun outputnya.

## Format spesifikasi JSON

Contoh lengkap yang bisa dijalankan: `references/contoh/spesifikasi.json`.

```json
{
  "mata_praktikum": "...", "judul_pertemuan": "...",
  "hari_tanggal_sesi": "...", "nama": "...", "nim": "...", "tahun": "2026",
  "pre_test":  {"pengantar": "teks opsional",
                "soal": [{"pertanyaan": "...", "jawaban": ["jawaban 1", "jawaban 2"]}],
                "blok": []},
  "hasil":     {"isi": [ ...blok... ], "ulasan": ["paragraf 1", "paragraf 2"]},
  "post_test": {"soal": [...], "blok": []}
}
```

Jenis blok di `isi` dan `blok`:
- teks biasa (string) atau `{"type":"p","text":"..."}`
- `{"type":"h","text":"Judul Sub Bagian"}` (otomatis berhuruf A., B., ...)
- `{"type":"daftar","items":["...","..."]}`
- `{"type":"gambar","id":"ss1","path":"foto.png","caption":"nama gambar","lebar_cm":11}`
- `{"type":"tabel","id":"uji","caption":"nama tabel","header":["..."],"rows":[["..."]],"lebar":[1,3,3]}`
- `{"type":"kode","id":"fakt","caption":"nama kode","code":"isi kode, baris dipisah \n"}`

Path gambar relatif terhadap lokasi file JSON. Opsi lain: `spasi_isi` (bawaan 1.5), `prodi`, `fakultas`, `universitas`, `logo`.

## Batasan
- Skrip hanya butuh `python-docx` dan `Pillow`. Kalau belum ada: `pip install python-docx pillow --break-system-packages`.
- Kertas A4 dan spasi 1,5 adalah asumsi (lihat `references/aturan-format.md`). Tanyakan pengguna kalau dosen mensyaratkan lain.
