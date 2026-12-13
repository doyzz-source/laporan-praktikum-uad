# Laporan Praktikum UAD

Skill AI untuk membuat laporan praktikum Informatika Universitas Ahmad Dahlan (UAD) dalam format `.docx`, mengikuti template dan aturan format laporan praktikum UAD.

Bahan yang bisa diolah: foto, tangkapan layar, file kode, ZIP, serta soal dan jawaban *Pre Test* dan *Post Test*. Hasilnya laporan Word yang siap diperiksa dan dikumpulkan, lengkap dengan sampul, penomoran gambar/tabel/kode program, dan Ulasan Praktikum.

## Hasil Generate

Contoh di bawah adalah laporan nyata hasil generate dengan skill ini: Laporan Praktikum Struktur Data, materi Array Statis, 12 halaman. Isinya meliputi *Pre Test*, hasil praktikum program array statis dengan operasi geser, pembahasan Quiz pengisian array pada posisi pilihan, serta *Post Test* yang menampilkan kode sebelum perbaikan, analisis error dan penyebabnya, kode sesudah perbaikan, dan output perbaikannya. File hasilnya ada di [`contoh/hasil/Laporan_Praktikum_Struktur_Data_Pertemuan_1.docx`](contoh/hasil/Laporan_Praktikum_Struktur_Data_Pertemuan_1.docx) dan versi PDF-nya di [`contoh/hasil/Laporan_Praktikum_Struktur_Data_Pertemuan_1.pdf`](contoh/hasil/Laporan_Praktikum_Struktur_Data_Pertemuan_1.pdf).

### Sampul

![Contoh sampul Laporan Praktikum Struktur Data materi Array Statis](docs/images/contoh-struktur-data-sampul.png)

### Hasil Praktikum dan Hasil Eksekusi

![Contoh isi laporan: penjelasan program, hasil eksekusi program array statis, dan awal pembahasan Quiz](docs/images/contoh-struktur-data-hasil.png)

### Post Test Sebelum Perbaikan dan Analisis Error

![Contoh Post Test: ulasan praktikum, kode sebelum perbaikan, dan analisis error beserta penyebabnya](docs/images/contoh-struktur-data-post-test.png)

### Output Sesudah Perbaikan

![Contoh output program Post Test sesudah perbaikan dan ulasan Post Test](docs/images/contoh-struktur-data-output.png)

## Fitur

- Sampul otomatis: mata praktikum, judul pertemuan, hari/tanggal/sesi, logo UAD, nama dan NIM, program studi, fakultas, universitas, dan tahun.
- Struktur laporan: I. *Pre Test*, II. Hasil Praktikum (diakhiri Ulasan Praktikum), III. *Post Test*.
- Penomoran otomatis gambar, tabel, dan kode program (misalnya Gambar 2.1, Tabel 2.1, Kode Program 2.1) lewat rujukan `{gambar:id}`, `{tabel:id}`, dan `{kode:id}` di teks.
- Kode program dalam bingkai dengan nomor baris, huruf Courier New 10.
- Istilah asing dicetak miring dengan tanda `*...*`.
- Aturan isi yang ketat: tidak mengarang hasil, angka, keluaran program, atau jawaban soal. Data yang belum ada ditulis "Belum ada data".
- Quiz dibahas setelah penjelasan laporan selesai bila bahannya ada; Ulasan Praktikum dibuat di bagian hasil dan di *Post Test*.
- Program *Post Test* yang belum selesai atau error tidak langsung diperbaiki: agen bertanya dulu kepada pengguna apakah program itu mau diselesaikan. Bila pengguna setuju, laporan menampilkan versi sebelum perbaikan (bahan asli apa adanya) dan setelah perbaikan, lengkap dengan analisis error (bagian program yang error, penyebabnya, dan perbaikan yang dilakukan) serta output nyata program setelah diperbaiki.

## Cara Pakai sebagai Skill AI

1. Pasang folder repo ini sebagai skill pada agen AI yang mendukung format `SKILL.md` (misalnya Muse, Claude Code, atau Codex), atau unggah ZIP repo ini ke menu Skill Add.
2. Kirim bahan praktikum: foto, tangkapan layar, file kode, ZIP, soal dan jawaban *Pre Test*/*Post Test*.
3. Sebutkan mata praktikum, judul pertemuan, serta hari, tanggal, dan sesi.
4. Agen menyusun spesifikasi JSON, menjalankan skrip pembuat laporan, memeriksa tampilannya, lalu mengirim file `.docx` (PDF bila diminta).

Instruksi peran untuk agen ada di [`instructions.txt`](instructions.txt), dan aturan lengkap skill ada di [`SKILL.md`](SKILL.md).

## Cara Pakai Manual (Skrip Python)

Butuh Python 3 dengan `python-docx` dan `Pillow`:

```bash
pip install python-docx pillow
```

Buat file spesifikasi JSON (contoh lengkap: [`references/contoh/spesifikasi.json`](references/contoh/spesifikasi.json)), lalu jalankan:

```bash
python3 scripts/buat_laporan.py references/contoh/spesifikasi.json Contoh_Laporan.docx
```

Path gambar di JSON relatif terhadap lokasi file JSON. Opsi tambahan: `spasi_isi` (bawaan 1,5), `prodi`, `fakultas`, `universitas`, dan `logo`.

## Struktur Repo

```text
laporan-praktikum-uad/
├── SKILL.md                  # aturan dan alur kerja skill
├── instructions.txt          # instruksi peran untuk agen AI
├── assets/
│   ├── logo.jpg              # logo Universitas Ahmad Dahlan
│   └── Template_Laporan_Praktikum_UAD.docx
├── references/
│   ├── aturan-format.md      # ringkasan aturan format
│   └── contoh/
│       ├── spesifikasi.json  # contoh spesifikasi yang bisa dijalankan
│       └── ss1.png           # contoh tangkapan layar hasil eksekusi
├── scripts/
│   └── buat_laporan.py       # skrip pembuat laporan .docx
├── contoh/hasil/             # contoh hasil generate (.docx dan .pdf)
└── docs/images/              # foto pratinjau hasil generate untuk README
```

## Catatan Format

- Kertas A4, margin 3 cm, Calibri 11, spasi isi 1,5 (bisa diubah lewat `spasi_isi`).
- Ringkasan aturan format ada di [`references/aturan-format.md`](references/aturan-format.md).
- Identitas bawaan pada `SKILL.md` dan contoh adalah milik pemilik repo; ganti nama dan NIM pada spesifikasi JSON bila dipakai orang lain.

## Lisensi

Repo ini open source dengan lisensi [MIT](LICENSE). Bebas dipakai, diubah, dan disebarkan ulang, asalkan pemberitahuan hak cipta dan lisensinya tetap dicantumkan.
