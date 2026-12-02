// Membuat format-laporan-magang.docx (versi Word dari format-laporan-magang.tex).
// Pakai: npm install docx@9 (di mana saja), lalu  NODE_PATH=<folder>/node_modules node build_docx.js
// Isi mengikuti berkas .tex; bila salah satu diubah, ubah juga yang lain.
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, ImageRun, Table, TableRow, TableCell, WidthType,
  AlignmentType, BorderStyle, ShadingType, HeadingLevel, PageNumber, NumberFormat, Footer,
  TableOfContents, StyleLevel, LevelFormat, HeightRule, VerticalAlign, PageBreak,
  PositionalTab, PositionalTabAlignment, PositionalTabRelativeTo, PositionalTabLeader,
} = require("docx");

// ---------------------------------------------------------------- isian
const ph = {
  judul: "[Judul laporan]", nama: "[Nama mahasiswa]", nim: "[NIM]",
  mitra: "[Nama mitra industri]", unit: "[Unit/divisi penempatan]", periode: "[Tanggal mulai – tanggal selesai]",
  dospem: "[Nama dosen pembimbing, gelar]", nuptk: "[NUPTK]", mentor: "[Nama mentor industri]",
  jabMentor: "[Jabatan mentor]",
  kaprodi: "[Nama Ketua Program Studi, gelar]", nuptkKaprodi: "[NUPTK]", tahun: "[Tahun]",
  tanggal: "[tanggal bulan tahun]",
};

// ---------------------------------------------------------------- ukuran
const CM = 567;                    // 1 cm dalam DXA
const TEXT_W = 14 * CM;            // A4 21 cm - kiri 4 - kanan 3
const FONT = "Times New Roman";
const HEAD_FILL = "DDEBF7";

// ---------------------------------------------------------------- teks
// Markup sederhana: **tebal**, *miring*.
function runs(text, base = {}) {
  const out = [];
  const re = /(\*\*[^*]+\*\*|\*[^*]+\*)/g;
  let last = 0, m;
  while ((m = re.exec(text))) {
    if (m.index > last) out.push(new TextRun({ text: text.slice(last, m.index), ...base }));
    const t = m[0];
    if (t.startsWith("**")) out.push(new TextRun({ text: t.slice(2, -2), ...base, bold: true }));
    else out.push(new TextRun({ text: t.slice(1, -1), ...base, italics: true }));
    last = m.index + t.length;
  }
  if (last < text.length) out.push(new TextRun({ text: text.slice(last), ...base }));
  return out;
}

const P = (text, o = {}) => new Paragraph({
  children: typeof text === "string" ? runs(text, o.run) : text,
  alignment: o.align ?? AlignmentType.JUSTIFIED,
  indent: o.noIndent ? undefined : { firstLine: CM },
  spacing: { line: o.line ?? 360, before: o.before ?? 0, after: o.after ?? 120 },
  keepNext: o.keepNext,
  pageBreakBefore: o.pageBreak,
});
const C = (text, o = {}) => P(text, { ...o, align: AlignmentType.CENTER, noIndent: true });
const R = (text, o = {}) => P(text, { ...o, align: AlignmentType.RIGHT, noIndent: true });
const BLANK = (n = 1) => Array.from({ length: n }, () => new Paragraph({ children: [], spacing: { after: 0 } }));

const ROMAN = ["", "I", "II", "III", "IV", "V", "VI", "VII"];
let chapterNo = 0, sectionNo = 0, subNo = 0, tableNo = 0, tablePrefix = null;

function chapter(title) {
  chapterNo++; sectionNo = 0; tableNo = 0; tablePrefix = null;
  return new Paragraph({
    heading: HeadingLevel.HEADING_1, alignment: AlignmentType.CENTER, pageBreakBefore: true,
    children: [new TextRun(`BAB ${ROMAN[chapterNo]}`), new TextRun({ text: title.toUpperCase(), break: 1 })],
  });
}
function chapterU(title, { pageBreak = true } = {}) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1, alignment: AlignmentType.CENTER, pageBreakBefore: pageBreak,
    children: [new TextRun(title.toUpperCase())],
  });
}
function section(title) {
  sectionNo++; subNo = 0;
  return new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(`${chapterNo}.${sectionNo}\t${title}`)],
    tabStops: [{ type: "left", position: Math.round(1.2 * CM) }] });
}
function subsection(title) {
  subNo++;
  return new Paragraph({ heading: HeadingLevel.HEADING_3, children: [new TextRun(`${chapterNo}.${sectionNo}.${subNo}\t${title}`)],
    tabStops: [{ type: "left", position: Math.round(1.4 * CM) }] });
}

// Daftar bernomor; tiap daftar memakai instance baru agar nomor mulai dari 1.
let listInstance = 0;
function numbered(items) {
  listInstance++;
  return items.map((t) => new Paragraph({
    children: runs(t), numbering: { reference: "angka", level: 0, instance: listInstance },
    alignment: AlignmentType.JUSTIFIED, spacing: { line: 360, after: 60 },
  }));
}

// ---------------------------------------------------------------- tabel
const LINE = { style: BorderStyle.SINGLE, size: 4, color: "000000" };
const NONE = { style: BorderStyle.NIL, size: 0, color: "auto" };
const TNONE = { top: NONE, bottom: NONE, left: NONE, right: NONE, insideHorizontal: NONE, insideVertical: NONE };
const ALL = { top: LINE, bottom: LINE, left: LINE, right: LINE };
const NOB = { top: NONE, bottom: NONE, left: NONE, right: NONE };

function cellPara(text, align, bold) {
  return new Paragraph({ children: runs(String(text ?? ""), { bold, size: 22 }), alignment: align,
    spacing: { line: 240, before: 0, after: 0 } });
}
function cell(text, width, o = {}) {
  const lines = Array.isArray(text) ? text : [text];
  return new TableCell({
    width: { size: width, type: WidthType.DXA }, borders: o.borders ?? ALL,
    shading: o.fill ? { type: ShadingType.CLEAR, color: "auto", fill: o.fill } : undefined,
    margins: { top: 50, bottom: 50, left: 90, right: 90 }, columnSpan: o.span,
    verticalAlign: o.valign ?? VerticalAlign.TOP,
    children: lines.map((l) => cellPara(l, o.align ?? AlignmentType.LEFT, o.bold)),
  });
}
function caption(text) {
  tableNo++;
  const num = tablePrefix ? `${tablePrefix}.${tableNo}` : `${chapterNo}.${tableNo}`;
  return new Paragraph({ style: "KeteranganTabel", children: [new TextRun(`Tabel ${num} ${text}`)] });
}
// cols: [{w (cm), align: "c"|"l"}]; rows: array of arrays; spec row: {span:[...]}
function grid(capText, cols, header, rows, o = {}) {
  const widths = scale(cols.map((c) => c.w));
  const al = (i) => (cols[i].align === "c" ? AlignmentType.CENTER : AlignmentType.LEFT);
  const trs = [new TableRow({ tableHeader: true, children: header.map((h, i) =>
    cell(h, widths[i], { fill: HEAD_FILL, bold: true, align: al(i) })) })];
  for (const r of rows) {
    if (r.full !== undefined) {   // satu sel selebar tabel
      trs.push(new TableRow({ children: [cell(r.full, TEXT_W, { span: cols.length, bold: r.bold, fill: r.fill })] }));
      continue;
    }
    if (r.sumLabel !== undefined) { // label rata kanan + sel terakhir
      const spanW = widths.slice(0, cols.length - 1).reduce((a, b) => a + b, 0);
      trs.push(new TableRow({ children: [
        cell(r.sumLabel, spanW, { span: cols.length - 1, bold: true, align: AlignmentType.RIGHT }),
        cell(r.value ?? "", widths[cols.length - 1], { align: al(cols.length - 1), bold: true })] }));
      continue;
    }
    trs.push(new TableRow({
      height: o.rowHeight ? { value: o.rowHeight, rule: HeightRule.ATLEAST } : undefined,
      children: r.map((t, i) => cell(t, widths[i], { align: al(i) })),
    }));
  }
  return [caption(capText), new Table({ width: { size: TEXT_W, type: WidthType.DXA }, columnWidths: widths, rows: trs }),
    new Paragraph({ children: [], spacing: { after: 120 } })];
}
function scale(cmList) {
  const tot = cmList.reduce((a, b) => a + b, 0);
  const w = cmList.map((c) => Math.floor((c / tot) * TEXT_W));
  w[w.length - 1] += TEXT_W - w.reduce((a, b) => a + b, 0);
  return w;
}
// Tabel isian "Label : nilai" tanpa garis.
function kv(pairs, labelCm = 4.2) {
  const widths = scale([labelCm, 0.5, 14 - labelCm - 0.5]);
  return [new Table({ width: { size: TEXT_W, type: WidthType.DXA }, columnWidths: widths, borders: TNONE,
    rows: pairs.map(([k, v]) => new TableRow({ children: [
      cellKV(k, widths[0]), cellKV(":", widths[1]), cellKV(v, widths[2])] })) }),
  new Paragraph({ children: [], spacing: { after: 120 } })];
}
function cellKV(text, width) {
  const kids = text === "…"
    ? [new Paragraph({ children: [new TextRun({ children: [new PositionalTab({ alignment: PositionalTabAlignment.RIGHT,
        relativeTo: PositionalTabRelativeTo.MARGIN, leader: PositionalTabLeader.DOT })] })], spacing: { line: 300, after: 60 } })]
    : [new Paragraph({ children: runs(text), spacing: { line: 300, after: 60 } })];
  return new TableCell({ width: { size: width, type: WidthType.DXA }, borders: NOB,
    margins: { top: 0, bottom: 0, left: 0, right: 60 }, children: kids });
}
// Blok tanda tangan: kolom = [{top:[baris atas], name, sub}]
function signature(colsSpec) {
  const widths = scale(colsSpec.map(() => 1));
  const mk = (s, w) => new TableCell({ width: { size: w, type: WidthType.DXA }, borders: NOB, children: [
    ...s.top.map((t) => C(t, { after: 0, line: 276 })),
    ...BLANK(4),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 0 },
      children: [new TextRun({ text: s.name, bold: true, underline: {} })] }),
    C(s.sub, { after: 0, line: 276 }),
  ] });
  return [new Table({ width: { size: TEXT_W, type: WidthType.DXA }, columnWidths: widths, borders: TNONE,
    rows: [new TableRow({ cantSplit: true, children: colsSpec.map((s, i) => mk(s, widths[i])) })] }),
  new Paragraph({ children: [], spacing: { after: 200 } })];
}
const dots = () => new TextRun({ children: [new PositionalTab({ alignment: PositionalTabAlignment.RIGHT,
  relativeTo: PositionalTabRelativeTo.MARGIN, leader: PositionalTabLeader.DOT })] });

// ---------------------------------------------------------------- sampul
const logo = fs.readFileSync(path.join(__dirname, "..", "latex", "logo", "logo-umbuton.png"));
const big = (t, size, bold = true) => new TextRun({ text: t, size: size * 2, bold });
const cover = [
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 360 },
    children: [new ImageRun({ type: "png", data: logo, transformation: { width: 122, height: 121 } })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 200 }, children: [big("LAPORAN MAGANG", 18)] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 600 }, children: [big(ph.judul, 16)] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 120 }, children: [big("Disusun oleh:", 12, false)] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 40 }, children: [big(ph.nama, 14)] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 300 }, children: [big(`NIM. ${ph.nim}`, 12)] }),
  ...[ph.mitra, ph.periode].map((t) =>
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 0, line: 300 }, children: [big(t, 12, false)] })),
  ...["PROGRAM STUDI S1 REKAYASA SISTEM KOMPUTER", "FAKULTAS TEKNIK", "UNIVERSITAS MUHAMMADIYAH BUTON", "BAUBAU", ph.tahun]
    .map((t, i) => new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: i === 0 ? 3700 : 0, after: 0, line: 320 },
      children: [big(t, 14)] })),
];

// ---------------------------------------------------------------- bagian awal
const front = [
  chapterU("Lembar Pengesahan", { pageBreak: false }),
  P(`Laporan Magang dengan judul **${ph.judul}** yang disusun oleh:`, { noIndent: true }),
  ...kv([["Nama", ph.nama], ["NIM", ph.nim], ["Tempat magang", ph.mitra], ["Periode", ph.periode]]),
  P("telah diperiksa dan disetujui sebagai laporan mata kuliah Magang (2 SKS) Program Studi S1 Rekayasa Sistem Komputer.", { noIndent: true }),
  R(`Baubau, ${ph.tanggal}`, { before: 120 }),
  ...signature([{ top: ["Dosen Pembimbing"], name: ph.dospem, sub: `NUPTK. ${ph.nuptk}` },
    { top: ["Mentor Industri"], name: ph.mentor, sub: ph.jabMentor }]),
  ...signature([{ top: ["Mengetahui,", "Ketua Program Studi Rekayasa Sistem Komputer"], name: ph.kaprodi, sub: `NUPTK. ${ph.nuptkKaprodi}` }]),

  chapterU("Kata Pengantar"),
  P("Puji syukur penulis panjatkan ke hadirat Allah SWT atas rahmat dan karunia-Nya sehingga laporan Magang ini dapat diselesaikan. [Lanjutkan dengan gambaran singkat kegiatan magang.]"),
  P(`Penulis mengucapkan terima kasih kepada ${ph.dospem} selaku dosen pembimbing, ${ph.mentor} selaku mentor industri, ${ph.mitra} yang telah menerima penulis, serta Program Studi Rekayasa Sistem Komputer UM Buton.`),
  R(`Baubau, ${ph.tanggal}`, { before: 240, after: 0 }),
  ...BLANK(2),
  R("Penulis"),

  C("**DAFTAR ISI**", { pageBreak: true, after: 240, run: { size: 28 } }),
  new TableOfContents("Daftar Isi", { hyperlink: true, headingStyleRange: "1-2" }),
];

// ---------------------------------------------------------------- isi
const blankRows = (n, cols) => Array.from({ length: n }, (_, i) => [String(i + 1), ...Array(cols - 1).fill("")]);
const body = [];
const add = (...x) => body.push(...x.flat());

add(chapter("Pendahuluan"));
add(section("Latar Belakang"), P("[Alasan memilih tempat magang dan kaitan bidang kerja mitra dengan sistem komputer.]"));
add(section("Tujuan"), P("[Tujuan magang, misalnya tugas atau keterampilan yang ingin dicapai.]"));
add(section("Manfaat"), P("[Manfaat bagi mahasiswa, mitra, dan program studi.]"));

add(chapter("Profil Mitra"));
add(section("Gambaran Umum"), P("[Nama, alamat, bidang usaha, sejarah singkat, serta visi dan misi mitra.]"));
add(section("Unit Penempatan"), P(`[Struktur organisasi singkat, posisi unit ${ph.unit}, tugas unit, dan nama mentor industri.]`));

add(chapter("Pelaksanaan Magang"));
add(section("Waktu dan Tempat"), P("[Tanggal mulai dan selesai, hari dan jam kerja, serta lokasi.]"));
add(section("Kegiatan Magang"), P("[Ringkas kegiatan per minggu. Rincian harian ada pada logbook di Lampiran.]"));
add(grid("Ringkasan kegiatan magang", [{ w: 1.8, align: "c" }, { w: 8.0 }, { w: 4.2 }],
  ["Minggu", "Kegiatan", "Hasil"], blankRows(4, 3), { rowHeight: 520 }));
add(section("Alat dan Metode Kerja"), P("[Perangkat keras, perangkat lunak, dan cara kerja yang dipakai.]"));

add(chapter("Hasil dan Pembahasan"));
add(section("Hasil Kerja"), P("[Uraikan hasil kerja atau luaran nyata (rancangan, prototipe, program, SOP, atau dokumentasi sistem) beserta gambar atau tabel pendukung.]"));
add(section("Kendala dan Solusi"), P("[Kendala selama magang dan cara mengatasinya.]"));
add(section("Pengalaman yang Diperoleh"), P("[Ilmu, keterampilan, dan sikap kerja yang didapat, termasuk kerja tim dan etika kerja.]"));

add(chapter("Penutup"));
add(section("Kesimpulan"), P("[Jawab tujuan pada Bab I.]"));
add(section("Saran"), P("[Saran untuk mitra, program studi, dan mahasiswa berikutnya.]"));

add(chapterU("Daftar Pustaka"));
add(P("[1]\t[Penulis, “Judul,” *Nama sumber*, tahun.]", { noIndent: true }));

add(chapterU("Lampiran"));
tablePrefix = "L"; tableNo = 0;
add(numbered([
  "Logbook harian yang diparaf mentor (format di bawah).",
  "Lembar penilaian mentor industri.",
  "Surat keterangan atau sertifikat selesai magang.",
  "Dokumentasi kegiatan (foto, dengan izin mitra).",
]));
add(grid("Logbook harian", [{ w: 1.0, align: "c" }, { w: 2.2, align: "c" }, { w: 2.0, align: "c" }, { w: 7.0 }, { w: 1.8, align: "c" }],
  ["No", "Tanggal", "Jam", "Kegiatan", "Paraf"], blankRows(3, 5), { rowHeight: 520 }));
add(grid("Penilaian mentor industri (skor 0–100)", [{ w: 8.4 }, { w: 2.0, align: "c" }, { w: 3.6, align: "c" }],
  ["Kriteria", "Bobot", "Skor"], [
    ["Kerja sama dengan rekan kerja", "10%", ""], ["Tanggung jawab", "10%", ""],
    ["Pemahaman terhadap tugas", "5%", ""], ["Kemampuan menyelesaikan tugas", "10%", ""],
    ["Kedisiplinan", "5%", ""], ["Sikap dan karakter", "5%", ""],
    ["Perhatian terhadap keselamatan kerja", "5%", ""], ["**Total (50% nilai akhir)**", "**50%**", ""],
  ]));
add(signature([{ top: [""], name: "", sub: "" }, { top: ["Mentor industri,"], name: ph.mentor, sub: ph.jabMentor }]));

// ---------------------------------------------------------------- dokumen
const page = { size: { width: 11906, height: 16838 },
  margin: { top: 3 * CM, bottom: 3 * CM, left: 4 * CM, right: 3 * CM, footer: Math.round(1.5 * CM) } };
const footer = new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ children: [PageNumber.CURRENT] })] })] });
const heading = (size, before, after, align) => ({
  run: { font: FONT, size, bold: true, color: "000000" },
  paragraph: { spacing: { before, after, line: 360 }, keepNext: true, keepLines: true, alignment: align },
});

const doc = new Document({
  creator: "Prodi S1 Rekayasa Sistem Komputer UM Buton",
  title: "Format Laporan Magang",
  features: { updateFields: true },
  styles: {
    default: { document: { run: { font: FONT, size: 24 }, paragraph: { spacing: { line: 360 } } },
      heading1: heading(28, 0, 360, AlignmentType.CENTER),
      heading2: heading(24, 240, 120), heading3: heading(24, 160, 80) },
    paragraphStyles: [
      { id: "KeteranganTabel", name: "Keterangan Tabel", basedOn: "Normal", quickFormat: true,
        run: { font: FONT, size: 24 }, paragraph: { alignment: AlignmentType.CENTER, spacing: { before: 120, after: 80, line: 276 }, keepNext: true } },
      { id: "KeteranganGambar", name: "Keterangan Gambar", basedOn: "Normal", quickFormat: true,
        run: { font: FONT, size: 24 }, paragraph: { alignment: AlignmentType.CENTER, spacing: { before: 80, after: 160, line: 276 } } },
    ],
  },
  numbering: { config: [{ reference: "angka", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.",
    alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: Math.round(1.2 * CM), hanging: Math.round(0.6 * CM) } } } }] }] },
  sections: [
    { properties: { page }, children: cover },
    { properties: { page: { ...page, pageNumbers: { start: 1, formatType: NumberFormat.LOWER_ROMAN } } },
      footers: { default: footer }, children: front },
    { properties: { page: { ...page, pageNumbers: { start: 1, formatType: NumberFormat.DECIMAL } } },
      footers: { default: footer }, children: body },
  ],
});

const out = path.join(__dirname, "..", "docx", "format-laporan-magang.docx");
Packer.toBuffer(doc).then((buf) => { fs.writeFileSync(out, buf); console.log("->", out); });
