# Format Laporan Magang

Template laporan akhir Magang Prodi S1 Rekayasa Sistem Komputer, Fakultas Teknik, Universitas Muhammadiyah Buton.

## Isi

| Folder | Berkas | Keterangan |
|---|---|---|
| `docx/` | [format-laporan-magang.docx](https://github.com/randoago/format-laporan-magang/raw/main/docx/format-laporan-magang.docx) | Template Word, langsung diisi |
| `pdf/` | [format-laporan-magang.pdf](pdf/format-laporan-magang.pdf) | Contoh tampilan template |
| `latex/` | [format-laporan-magang.tex](latex/format-laporan-magang.tex), `logo/` | Template LaTeX |
| `generator/` | [build_docx.js](generator/build_docx.js) | Pembuat ulang berkas Word |

Semua berkas dapat diunduh sekaligus lewat **Code → Download ZIP**.

## Cara menggunakan

### Word

1. Unduh `docx/format-laporan-magang.docx`.
2. Ganti semua teks dalam kurung siku `[...]` dengan data Anda. Gunakan Find and Replace (Ctrl+H) untuk isian yang berulang, seperti nama, NIM, dan nama mitra.
3. Tulis isi tiap bab menggantikan teks petunjuk.
4. Perbarui Daftar Isi: klik kanan pada daftar isi, pilih **Update Field**, lalu **Update entire table**. Bila Word menanyakan pembaruan *field* saat dibuka, pilih **Yes**.
5. Simpan, lalu ekspor ke PDF bila diminta (File → Save As → PDF).

### LaTeX

1. Buka `latex/format-laporan-magang.tex`.
2. Ubah blok `ISIAN DATA` di awal berkas (judul, nama, NIM, mitra, pembimbing, dan lainnya); sampul dan lembar pengesahan terisi otomatis.
3. Tulis isi tiap bab.
4. Kompilasi dengan XeLaTeX (butuh font Times New Roman):

   ```
   cd latex
   latexmk -xelatex format-laporan-magang.tex
   ```

   Di Overleaf: Menu → Compiler → **XeLaTeX**.

### Membuat ulang berkas Word (untuk penyusun template)

Setelah mengubah `generator/build_docx.js`, pasang paket `docx` (npm) di folder mana saja, lalu:

```
cd generator
NODE_PATH=<folder>/node_modules node build_docx.js
```

Hasilnya menimpa `docx/format-laporan-magang.docx`. Jaga isi `.tex` dan `build_docx.js` tetap sama, lalu perbarui PDF di `pdf/`.
