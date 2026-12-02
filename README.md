# Format Laporan Magang

Template laporan akhir mata kuliah **Magang** (2 SKS, semester 7, Kurikulum OBE 2025 Rev), Program Studi S1 Rekayasa Sistem Komputer, Fakultas Teknik, Universitas Muhammadiyah Buton. Berlaku untuk jalur reguler dan jalur MBKM.

Status: **draf**. Butir bertanda *(usulan)* belum ditetapkan dengan SK Prodi.

## Unduh

| Versi | Untuk | Berkas |
|---|---|---|
| **Word** | Diisi langsung oleh mahasiswa | [docx/format-laporan-magang.docx](https://github.com/randoago/format-laporan-magang/raw/main/docx/format-laporan-magang.docx) |
| **PDF** | Contoh tampilan (11 halaman) | [pdf/format-laporan-magang.pdf](pdf/format-laporan-magang.pdf) |
| LaTeX | Bagi yang menulis dengan LaTeX | [latex/](latex/) |

Bisa juga mengunduh semuanya sekaligus: tombol **Code → Download ZIP** di halaman repositori.

## Struktur folder

```text
format-laporan-magang/
├── docx/        template Word (.docx)
├── pdf/         contoh tampilan (.pdf)
├── latex/       template LaTeX (.tex) dan logo
└── generator/   pembuat berkas Word (build_docx.js)
```

## Sistematika laporan

Struktur dibuat ringkas, mengacu pada laporan magang FILKOM Universitas Brawijaya (laporan kegiatan individu: profil mitra, kegiatan, hasil, dan dokumentasi).

| Bagian | Isi |
|---|---|
| Awal | Sampul, Lembar Pengesahan (dosen pembimbing, mentor industri, Kaprodi), Kata Pengantar, Daftar Isi |
| Bab I Pendahuluan | Latar belakang, tujuan, manfaat |
| Bab II Profil Mitra | Gambaran umum, unit penempatan |
| Bab III Pelaksanaan Magang | Waktu dan tempat, ringkasan kegiatan per minggu, alat dan metode kerja |
| Bab IV Hasil dan Pembahasan | Hasil kerja atau luaran nyata, kendala dan solusi, pengalaman yang diperoleh |
| Bab V Penutup | Kesimpulan dan saran |
| Akhir | Daftar pustaka; lampiran: logbook harian, penilaian mentor, surat keterangan selesai magang, dokumentasi |

Panjang isi yang disarankan *(usulan)*: 15 sampai 30 halaman, di luar lampiran. Format: A4, margin kiri 4 cm dan lainnya 3 cm, Times New Roman 12 pt, spasi 1,5.

## Cara pakai

**Word:** buka `docx/format-laporan-magang.docx`, ganti semua teks dalam kurung siku `[...]` (Find and Replace memudahkan untuk nama, NIM, dan mitra), lalu perbarui Daftar Isi (klik kanan, Update Field). Bila Word menanyakan pembaruan *field* saat dibuka, pilih Yes.

**LaTeX:** ubah blok `ISIAN DATA` di awal `latex/format-laporan-magang.tex`; semua halaman terisi otomatis. Kompilasi dengan XeLaTeX (butuh font Times New Roman):

```
cd latex
latexmk -xelatex format-laporan-magang.tex
```

**Membuat ulang berkas Word** setelah mengubah `generator/build_docx.js`: pasang paket `docx` (npm) di folder mana saja, lalu

```
cd generator
NODE_PATH=<folder>/node_modules node build_docx.js   # hasil: ../docx/format-laporan-magang.docx
```

Isi `.tex` dan `build_docx.js` harus dijaga sama; bila salah satu diubah, ubah juga yang lain, lalu perbarui PDF di `pdf/`.
