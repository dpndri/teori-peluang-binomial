// Membuat makalah .docx dari output/hasil.json dan grafik di output/.
// Jalankan dari folder proyek:  node scripts/buat_makalah.js
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, ImageRun, Table, TableRow, TableCell,
  AlignmentType, HeadingLevel, WidthType, ShadingType, BorderStyle, PageNumber,
  Footer, TableOfContents, LevelFormat, PageBreak, NumberFormat, SectionType,
} = require("docx");

const ROOT = path.resolve(__dirname, "..");
const H = JSON.parse(fs.readFileSync(path.join(ROOT, "output", "hasil.json"), "utf8"));
const OUT_DIR = path.join(ROOT, "makalah");
fs.mkdirSync(OUT_DIR, { recursive: true });

// ---------- format angka Indonesia
const f = (v, d = 4) => v.toFixed(d).replace(".", ",").replace(/^-/, "−");
const ribu = (v) => v.toLocaleString("en-US").replace(/,/g, ".");
const comb = (n, k) => { let r = 1; for (let i = 1; i <= k; i++) r = (r * (n - k + i)) / i; return Math.round(r); };

const n = H.n, p = H.p, q = H.q, T = H.tabel, PT = H.peristiwa_teori, PE = H.peristiwa_empiris;
const C = H.chi2, TR = H.trip, RU = H.runs;

// ---------- helper paragraf
const FONT = "Times New Roman";
// spasi tak-terputus di sekitar =, −, ~ dan ≈ agar rumus pendek di paragraf (mis. "n = 2") tidak terpotong baris/halaman
const nb = (t) => (typeof t === "string" ? t.replace(/ ([=−~≈]) /g, "\u00A0$1\u00A0") : t);
const run = (text, o = {}) => new TextRun({ text: nb(text), font: FONT, size: 24, ...o });
const P = (children, o = {}) => new Paragraph({
  children: typeof children === "string" ? [run(children)] : children,
  alignment: AlignmentType.JUSTIFIED, spacing: { line: 360, after: 120 },
  indent: o.noIndent ? undefined : { firstLine: 567 }, ...o,
});
const Pn = (children, o = {}) => P(children, { noIndent: true, ...o });
const H1 = (text) => new Paragraph({ heading: HeadingLevel.HEADING_1, children: text.split("\n").map((t, i) => run(t, { bold: true, size: 28, break: i ? 1 : 0 })), alignment: AlignmentType.CENTER, pageBreakBefore: true });
const H2 = (text) => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [run(text, { bold: true })] });
const H3 = (text) => new Paragraph({ heading: HeadingLevel.HEADING_3, children: [run(text, { bold: true, italics: true })] });
// ---------- rumus Word asli (OMML)
// MEQ memasang paragraf penanda; setelah dokumen dibuat, penanda diganti XML rumus (lihat akhir berkas).
const M = require("./omml");
const { v, o, tx, frac, sup, sub, subsup, paren, binom, sum, sqrt, hat, bar, sp, cat } = M;
const EQS = [];
// peristiwa dengan selisih teori-data terbesar (untuk kalimat interpretasi 4.5)
const NAMA_PERISTIWA = { "P(X=6)": "P(X = 6)", "P(X>=8)": "P(X ≥ 8)", "P(X<=4)": "P(X ≤ 4)", "P(5<=X<=7)": "P(5 ≤ X ≤ 7)" };
const MEQ = (math, num = null, keep = false) => {
  EQS.push({ math, num, keep });
  return new Paragraph({ children: [new TextRun({ text: `@@EQ${EQS.length - 1}@@` })] });
};
let eqNo = 0;
const NEQ = (bab, math) => MEQ(math, `(${bab}.${++eqNo})`); // rumus bernomor
const dec = (x, d = 4) => tx(f(x, d).replace(/^-/, "−")); // bilangan desimal berkoma
const selisihMaks = Object.keys(NAMA_PERISTIWA).map((k) => ({ nama: NAMA_PERISTIWA[k], d: Math.abs(H.peristiwa_teori[k] - H.peristiwa_empiris[k]) }))
  .reduce((a, b) => (b.d > a.d ? b : a));
const pFr = () => frac(o(String(H.made_total)), o(String(H.N_total)));
const qFr = () => frac(o(String(H.missed_total)), o(String(H.N_total)));
const Pof = (inner) => cat(v("P"), paren(inner));
const bullet = (children, ref = "bullet", level = 0) => new Paragraph({
  numbering: { reference: ref, level },
  children: typeof children === "string" ? [run(children)] : children,
  alignment: AlignmentType.JUSTIFIED, spacing: { line: 360, after: 60 },
});
let numCounter = 0;
const numList = (items) => { const ref = `num${numCounter++}`; NUM_REFS.push(ref); return items.map((t) => bullet(t, ref)); };
const NUM_REFS = [];

const caption = (text) => new Paragraph({
  alignment: AlignmentType.CENTER, spacing: { before: 60, after: 240 },
  children: [run(text, { size: 22, italics: true })],
});

// ---------- tabel
const CONTENT_W = 7937;
const border = { style: BorderStyle.SINGLE, size: 4, color: "808080" };
const borders = { top: border, bottom: border, left: border, right: border };
function table(headers, rows, widths) {
  const total = widths.reduce((a, b) => a + b, 0);
  const cell = (text, w, head, align) => new TableCell({
    borders, width: { size: w, type: WidthType.DXA },
    shading: head ? { fill: "8B1E2D", type: ShadingType.CLEAR, color: "auto" } : undefined,
    margins: { top: 40, bottom: 40, left: 100, right: 100 },
    children: [new Paragraph({
      alignment: align || AlignmentType.CENTER, spacing: { line: 260 }, keepNext: true, keepLines: true,
      children: [run(String(text), { size: 21, bold: head, color: head ? "FFFFFF" : undefined })],
    })],
  });
  return new Table({
    width: { size: total, type: WidthType.DXA }, columnWidths: widths, alignment: AlignmentType.CENTER,
    rows: [
      new TableRow({ tableHeader: true, children: headers.map((h, i) => cell(h, widths[i], true)) }),
      ...rows.map((r) => new TableRow({ cantSplit: true, children: r.map((v, i) => cell(v, widths[i], false)) })),
    ],
  });
}
const tcap = (text) => new Paragraph({
  alignment: AlignmentType.CENTER, keepNext: true, spacing: { before: 200, after: 80 },
  children: [run(text, { size: 22, bold: true })],
});
const space = () => new Paragraph({ spacing: { after: 120 }, children: [] });

// ---------- gambar
function img(file, widthPx = 520) {
  const buf = fs.readFileSync(path.join(ROOT, "output", file));
  const w = buf.readUInt32BE(16), h = buf.readUInt32BE(20);
  return new Paragraph({
    alignment: AlignmentType.CENTER, keepNext: true, spacing: { before: 120 },
    children: [new ImageRun({ type: "png", data: buf, transformation: { width: widthPx, height: Math.round((widthPx * h) / w) },
      altText: { title: file, description: file, name: file } })],
  });
}

// ---------- nilai turunan
const p6 = Math.pow(p, 6), q4 = Math.pow(q, 4);
const pmfOf = (x) => T[x].pmf;

// ---------- logo sampul (file disediakan pengguna di folder makalah/)
function logoParagraph() {
  const buf = fs.readFileSync(path.join(OUT_DIR, "logo-telkom-university.png"));
  const w = buf.readUInt32BE(16), h = buf.readUInt32BE(20);
  const lw = 150;
  return new Paragraph({
    alignment: AlignmentType.CENTER, spacing: { before: 600 },
    children: [new ImageRun({ type: "png", data: buf, transformation: { width: lw, height: Math.round((lw * h) / w) },
      altText: { title: "Logo Telkom University", description: "Logo Telkom University", name: "logo" } })],
  });
}

// ================================================================== ISI
const sampul = [
  new Paragraph({ spacing: { before: 600 }, alignment: AlignmentType.CENTER, children: [run("MAKALAH TUGAS BESAR", { bold: true, size: 28 })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, children: [run("TEORI PELUANG (CAK2GAB3)", { bold: true, size: 28 })] }),
  new Paragraph({ spacing: { before: 600 }, alignment: AlignmentType.CENTER, children: [run("PENERAPAN DISTRIBUSI BINOMIAL", { bold: true, size: 32 })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, children: [run("PADA LEMPARAN BEBAS (FREE THROW)", { bold: true, size: 32 })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, children: [run("DWIGHT HOWARD", { bold: true, size: 32 })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, children: [run("NBA MUSIM REGULER 2010–2011", { bold: true, size: 32 })] }),
  logoParagraph(),
  new Paragraph({ spacing: { before: 500 }, alignment: AlignmentType.CENTER, children: [run("Disusun oleh:", { size: 24 })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, children: [run("Kelompok M", { bold: true })] }),
  ...["Hairul Hakim Kusaeri", "Fadhlan Akbar Shobari", "Muhammad Irgie Dapiandri"].map((nama) => new Paragraph({ alignment: AlignmentType.CENTER, children: [run(nama)] })),
  new Paragraph({ spacing: { before: 400 }, alignment: AlignmentType.CENTER, children: [run("Kelas: IF-49-08")] }),
  new Paragraph({ alignment: AlignmentType.CENTER, children: [run("Dosen Pengampu: Dr. Arnida Lailatul Latifah, S.Si., M.Sc.")] }),
  new Paragraph({ spacing: { before: 700 }, alignment: AlignmentType.CENTER, children: [run("PROGRAM STUDI S1 INFORMATIKA", { bold: true })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, children: [run("FAKULTAS INFORMATIKA", { bold: true })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, children: [run("TELKOM UNIVERSITY", { bold: true })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, children: [run("2026", { bold: true })] }),
];

const depan = [
  new Paragraph({ heading: HeadingLevel.HEADING_1, alignment: AlignmentType.CENTER, children: [run("KATA PENGANTAR", { bold: true, size: 28 })] }),
  P("Puji syukur kami panjatkan ke hadirat Tuhan Yang Maha Esa karena atas rahmat-Nya kami dapat menyelesaikan makalah tugas besar mata kuliah Teori Peluang (CAK2GAB3) yang berjudul “Penerapan Distribusi Binomial pada Lemparan Bebas (Free Throw) Dwight Howard, NBA Musim Reguler 2010–2011”."),
  P("Makalah ini bertujuan menerapkan distribusi khusus peubah acak diskret, yaitu distribusi Binomial, pada permasalahan nyata. Data yang digunakan adalah data publik pencatatan lemparan bebas pertandingan NBA. Pengolahan data dilakukan dengan bantuan Python pada Google Colab/Jupyter Notebook."),
  P("Kami mengucapkan terima kasih kepada dosen pengampu, Dr. Arnida Lailatul Latifah, S.Si., M.Sc., atas bimbingannya, serta kepada semua pihak yang telah membantu. Kami menyadari makalah ini masih memiliki kekurangan, sehingga kritik dan saran yang membangun sangat kami harapkan."),
  new Paragraph({ alignment: AlignmentType.RIGHT, spacing: { before: 400 }, children: [run("Bandung, 27 Desember 2026")] }),
  new Paragraph({ alignment: AlignmentType.RIGHT, children: [run("Kelompok M")] }),
  new Paragraph({ heading: HeadingLevel.HEADING_1, alignment: AlignmentType.CENTER, pageBreakBefore: true, children: [run("DAFTAR ISI", { bold: true, size: 28 })] }),
  new TableOfContents("Daftar Isi", { hyperlink: true, headingStyleRange: "1-2" }),
];

// ---------------- BAB I
const bab1 = [
  H1("BAB I\nPENDAHULUAN"),
  H2("1.1 Latar Belakang"),
  P("Teori peluang menyediakan model matematis untuk kejadian yang hasilnya tidak pasti. Salah satu model paling dasar untuk peubah acak diskret adalah distribusi Binomial. Distribusi ini menghitung banyaknya “sukses” dari sejumlah percobaan yang saling bebas, dengan peluang sukses yang sama pada tiap percobaan. Contohnya banyak produk cacat dalam satu sampel, banyak pasien yang sembuh, atau banyak tembakan yang masuk."),
  P("Lemparan bebas (free throw) dalam bola basket adalah contoh nyata percobaan Bernoulli. Penembak berdiri pada jarak yang sama, tanpa dihalangi lawan, dan hasilnya hanya dua: bola masuk atau gagal. Karena kondisinya relatif seragam, rangkaian lemparan bebas seorang pemain menjadi kandidat yang baik untuk dimodelkan dengan distribusi Binomial."),
  P(`Dwight Howard adalah pemain NBA yang dominan di bawah ring tetapi dikenal lemah dalam lemparan bebas. Pada musim reguler 2010–2011 ia melakukan ${H.N_total} lemparan bebas, terbanyak di antara semua pemain pada musim itu dalam dataset yang kami gunakan, dengan tingkat keberhasilan hanya sekitar ${f(p * 100, 1)}%, jauh di bawah rata-rata liga ${f(H.liga_p * 100, 1)}%. Kelemahan ini membuat tim lawan kerap sengaja melanggarnya agar ia harus menembak lemparan bebas. Situasi ini menimbulkan pertanyaan peluang yang menarik: jika Howard melakukan 10 lemparan bebas, berapa peluang ia memasukkan sejumlah tertentu, dan berapa yang dapat diharapkan rata-rata?`),
  P("Makalah ini menerapkan distribusi Binomial pada data nyata lemparan bebas Dwight Howard, menghitung peluang beberapa peristiwa, menghitung mean dan variansi, serta memeriksa apakah model Binomial benar-benar cocok dengan data."),
  H2("1.2 Rumusan Masalah"),
  ...numList([
    "Apakah banyak lemparan bebas yang masuk dari 10 lemparan Dwight Howard dapat dimodelkan dengan distribusi Binomial?",
    "Bagaimana definisi peubah acak dan parameter distribusinya?",
    "Berapa peluang peristiwa: tepat 6 masuk, minimal 8 masuk, paling banyak 4 masuk, dan 5 sampai 7 masuk?",
    "Berapa nilai mean dan variansi peubah acak tersebut, dan apakah sesuai dengan data?",
  ]),
  H2("1.3 Tujuan"),
  ...numList([
    "Mengidentifikasi permasalahan nyata yang mengikuti distribusi Binomial.",
    "Mendefinisikan peubah acak dan parameter distribusi Binomial berdasarkan data.",
    "Menghitung peluang peristiwa yang ditetapkan, baik secara manual maupun dengan bantuan Python.",
    "Menghitung mean dan variansi, lalu membandingkannya dengan hasil pengamatan data.",
  ]),
  H2("1.4 Batasan Masalah"),
  ...[
    "Data yang dianalisis hanya lemparan bebas Dwight Howard pada musim reguler NBA 2010–2011 (babak playoff tidak disertakan).",
    "Peluang sukses p diestimasi dari persentase lemparan bebas Howard pada musim tersebut.",
    "Satu percobaan Binomial didefinisikan sebagai 10 lemparan bebas berurutan secara kronologis.",
    "Laga eksibisi All-Star 2011 yang di dataset berlabel “regular” tidak disertakan.",
  ].map((t) => bullet(t)),
  H2("1.5 Pemetaan Poin Tugas"),
  P("Makalah ini menjawab kelima poin Uraian Tugas nomor 1. Tabel 1.1 menunjukkan letak jawaban setiap poin."),
  tcap("Tabel 1.1 Pemetaan poin Uraian Tugas ke subbab makalah"),
  table(["Poin", "Uraian tugas", "Subbab"], [
    ["a", "Menjelaskan permasalahan dan eksperimen (data yang digunakan)", "3.1, 3.2, 4.1"],
    ["b", "Mendefinisikan peubah acak", "4.2"],
    ["c", "Mendefinisikan parameter", "4.3"],
    ["d", "Menghitung nilai peluang dari peristiwa yang ditetapkan", "4.4, 4.5, 4.8"],
    ["e", "Menghitung mean dan variansi peubah acak", "4.6, 4.8"],
    ["+", "Validasi model: uji kecocokan dan uji asumsi", "4.7, 4.9"],
  ], [900, 5237, 1800]),
];

// ---------------- BAB II
const bab2 = [
  H1("BAB II\nLANDASAN TEORI"),
  H2("2.1 Peubah Acak Diskret"),
  P("Peubah acak adalah fungsi yang memetakan setiap hasil dalam ruang sampel ke sebuah bilangan real. Peubah acak disebut diskret jika himpunan nilai yang mungkin terhingga atau tercacah (Walpole dkk., 2012). Sebaran peluangnya dinyatakan oleh fungsi massa peluang f(x) = P(X = x) yang memenuhi:"),
  NEQ(2, cat(v("f"), paren(v("x")), o(" ≥ 0"), sp(4), tx("dan"), sp(4), sum(v("x"), null, cat(v("f"), paren(v("x")))), o(" = 1"))),
  P("Fungsi distribusi kumulatif (CDF) didefinisikan sebagai:"),
  NEQ(2, cat(v("F"), paren(v("x")), o(" = "), Pof(cat(v("X"), o(" ≤ "), v("x"))), o(" = "), sum(cat(v("t"), o("≤"), v("x")), null, cat(v("f"), paren(v("t")))))),
  H2("2.2 Percobaan Bernoulli"),
  P("Percobaan Bernoulli adalah percobaan acak yang hanya memiliki dua kemungkinan hasil, yaitu sukses dengan peluang p dan gagal dengan peluang q = 1 − p. Jika I bernilai 1 saat sukses dan 0 saat gagal, maka E(I) = p dan Var(I) = p(1 − p)."),
  H2("2.3 Distribusi Binomial"),
  P("Menurut Walpole dkk. (2012), suatu proses disebut proses Bernoulli jika memenuhi empat syarat:"),
  ...numList([
    "Percobaan terdiri atas n ulangan yang banyaknya tetap.",
    "Setiap ulangan menghasilkan salah satu dari dua hasil: sukses atau gagal.",
    "Peluang sukses p sama untuk setiap ulangan.",
    "Ulangan-ulangan saling bebas.",
  ]),
  P("Jika X menyatakan banyaknya sukses dalam n ulangan Bernoulli, maka X berdistribusi Binomial, ditulis X ~ Binomial(n, p), dengan fungsi massa peluang:"),
  NEQ(2, cat(v("b"), paren(cat(v("x"), o("; "), v("n"), o(", "), v("p"))), o(" = "), Pof(cat(v("X"), o(" = "), v("x"))), o(" = "),
    binom(v("n"), v("x")), sup(v("p"), v("x")), sup(paren(cat(o("1 − "), v("p"))), cat(v("n"), o("−"), v("x"))),
    )),
  Pn("untuk x = 0, 1, 2, …, n, dengan koefisien binomial yang menyatakan banyak cara memilih x ulangan sukses dari n ulangan:"),
  NEQ(2, cat(binom(v("n"), v("x")), o(" = "), frac(cat(v("n"), o("!")), cat(v("x"), o("!"), paren(cat(v("n"), o(" − "), v("x"))), o("!"))))),
  H2("2.4 Mean dan Variansi Distribusi Binomial"),
  P("Peubah acak Binomial dapat ditulis sebagai jumlah n peubah Bernoulli yang saling bebas, X = I₁ + I₂ + … + Iₙ. Karena nilai harapan bersifat linear, dan variansi jumlah peubah yang saling bebas sama dengan jumlah variansinya (Ross, 2019), diperoleh:"),
  NEQ(2, cat(v("μ"), o(" = "), v("E"), paren(v("X")), o(" = "), sum(cat(v("i"), o("=1")), v("n"), cat(v("E"), paren(sub(v("I"), v("i"))))), o(" = "), v("np"))),
  NEQ(2, cat(sup(v("σ"), o("2")), o(" = "), o("Var"), paren(v("X")), o(" = "), sum(cat(v("i"), o("=1")), v("n"), cat(o("Var"), paren(sub(v("I"), v("i"))))),
    o(" = "), v("np"), paren(cat(o("1 − "), v("p"))), o(" = "), v("npq"))),
  P("Simpangan baku adalah σ = √(npq). Mean dan variansi juga dapat dihitung langsung dari definisinya:"),
  NEQ(2, cat(v("E"), paren(v("X")), o(" = "), sum(cat(v("x"), o("=0")), v("n"), cat(v("x"), v("f"), paren(v("x")))), o(","), sp(4),
    o("Var"), paren(v("X")), o(" = "), v("E"), paren(sup(v("X"), o("2"))), o(" − "), sup(paren(cat(v("E"), paren(v("X"))), "[", "]"), o("2")))),
  H2("2.5 Estimasi Parameter p"),
  P("Dalam praktik, nilai p biasanya tidak diketahui dan harus diestimasi dari data. Penduga yang lazim (dan merupakan penduga kemungkinan maksimum) adalah proporsi sukses sampel:"),
  NEQ(2, cat(hat(v("p")), o(" = "), frac(tx("banyak sukses"), tx("banyak percobaan")))),
  H2("2.6 Uji Kecocokan Chi-Square"),
  P("Untuk memeriksa apakah data pengamatan mengikuti suatu distribusi teoretis, digunakan uji kecocokan chi-square (Montgomery & Runger, 2014). Frekuensi pengamatan Oᵢ dibandingkan dengan frekuensi harapan Eᵢ pada k kelas:"),
  NEQ(2, cat(sup(v("χ"), o("2")), o(" = "), sum(cat(v("i"), o("=1")), v("k"), frac(sup(paren(cat(sub(v("O"), v("i")), o(" − "), sub(v("E"), v("i")))), o("2")), sub(v("E"), v("i")))))),
  P("Statistik ini dibandingkan dengan distribusi chi-square berderajat bebas k − 1 − m, dengan m adalah banyak parameter yang diestimasi dari data. Kelas yang frekuensi harapannya kurang dari 5 digabung dengan kelas di sebelahnya. Hipotesis nol (data mengikuti distribusi teoretis) ditolak jika χ² lebih besar dari nilai kritis, atau jika p-value < α."),
  H2("2.7 Uji Asumsi Independensi dan Kesamaan Peluang"),
  P("Asumsi saling bebas diperiksa dengan dua cara. Pertama, uji independensi chi-square pada tabel kontingensi 2 × 2 (derajat bebas 1) untuk pasangan lemparan pertama dan kedua. Kedua, uji runs Wald–Wolfowitz pada seluruh barisan hasil lemparan. Banyaknya runs (deret hasil sama yang berurutan) R dibandingkan dengan nilai harapannya bila barisan acak:"),
  NEQ(2, cat(sub(v("μ"), v("R")), o(" = "), frac(cat(o("2"), sub(v("n"), o("1")), sub(v("n"), o("0"))), cat(sub(v("n"), o("1")), o(" + "), sub(v("n"), o("0")))), o(" + 1"))),
  NEQ(2, cat(subsup(v("σ"), v("R"), o("2")), o(" = "),
    frac(cat(o("2"), sub(v("n"), o("1")), sub(v("n"), o("0")), paren(cat(o("2"), sub(v("n"), o("1")), sub(v("n"), o("0")), o(" − "), sub(v("n"), o("1")), o(" − "), sub(v("n"), o("0"))))),
      cat(sup(paren(cat(sub(v("n"), o("1")), o(" + "), sub(v("n"), o("0")))), o("2")), paren(cat(sub(v("n"), o("1")), o(" + "), sub(v("n"), o("0")), o(" − 1"))))))),
  NEQ(2, cat(v("z"), o(" = "), frac(cat(v("R"), o(" − "), sub(v("μ"), v("R"))), sub(v("σ"), v("R"))))),
  Pn("dengan n₁ banyak sukses dan n₀ banyak gagal. Untuk sampel besar, z mendekati distribusi normal baku. Kesamaan peluang sukses pada dua lemparan berpasangan diuji dengan uji McNemar (derajat bebas 1):"),
  NEQ(2, cat(sup(v("χ"), o("2")), o(" = "), frac(sup(paren(cat(v("b"), o(" − "), v("c"))), o("2")), cat(v("b"), o(" + "), v("c"))))),
  Pn("dengan b dan c adalah banyak pasangan yang hasilnya berbeda (masuk–gagal dan gagal–masuk)."),
];

// ---------------- BAB III
const bab3 = [
  H1("BAB III\nMETODOLOGI DAN DATA"),
  H2("3.1 Sumber Data"),
  P(`Penelitian ini merupakan studi literatur dan pengamatan data sekunder. Data diambil dari dataset publik “NBA Free Throws” di Kaggle (Mantey, t.t.). Dataset ini berisi ${ribu(H.sumber.total_baris)} catatan lemparan bebas dari pertandingan NBA musim 2006–2007 sampai 2015–2016. Setiap baris mewakili satu lemparan bebas dengan kolom berikut:`),
  tcap("Tabel 3.1 Kolom pada dataset NBA Free Throws"),
  table(["Kolom", "Keterangan"], [
    ["game_id, game", "kode dan nama pertandingan (tim tamu – tim tuan rumah)"],
    ["season", "musim kompetisi, misalnya 2010 - 2011"],
    ["playoffs", "jenis pertandingan: regular atau playoffs"],
    ["period, time", "kuarter dan sisa waktu saat lemparan"],
    ["player", "nama pemain yang melempar"],
    ["play", "deskripsi kejadian, misalnya “makes free throw 1 of 2”"],
    ["shot_made", "hasil lemparan: 1 = masuk, 0 = gagal"],
    ["score, end_result", "skor saat itu dan skor akhir pertandingan"],
  ], [2400, 5537]),
  space(),
  H2("3.2 Eksperimen Acak dan Praproses Data"),
  P("Eksperimen acak dalam makalah ini adalah satu lemparan bebas Dwight Howard dengan hasil masuk atau gagal. Langkah pengolahan data:"),
  ...numList([
    `Memilih baris dengan player = “Dwight Howard”, season = “2010 - 2011”, dan playoffs = “regular”. Laga All-Star 2011 (game = “EAST - WEST”, ${H.allstar_dibuang_musim} lemparan seluruh pemain, ${H.allstar_howard} di antaranya milik Howard) ikut berlabel “regular” di dataset padahal merupakan laga eksibisi, sehingga dikeluarkan.`,
    "Mengurutkan lemparan secara kronologis berdasarkan kode pertandingan dan urutan kejadian di dalam pertandingan.",
    `Menghitung banyak lemparan, banyak yang masuk, dan proporsi masuk. Diperoleh ${H.N_total} lemparan dari ${H.n_game} pertandingan, dengan ${H.made_total} masuk dan ${H.missed_total} gagal.`,
    `Membagi rangkaian lemparan menjadi blok berisi ${n} lemparan berurutan. Setiap blok adalah satu kali pengulangan eksperimen “${n} lemparan bebas”. Dari ${H.N_total} lemparan diperoleh ${H.k_blok} blok penuh, dan ${H.sisa} lemparan terakhir tidak masuk blok.`,
    "Menghitung banyak lemparan masuk pada setiap blok sebagai nilai pengamatan peubah acak X.",
    "Sebagai kasus tambahan, mengelompokkan lemparan yang terjadi berpasangan (“free throw 1 of 2” diikuti “free throw 2 of 2”) menjadi kunjungan dua lemparan.",
  ]),
  H2("3.3 Alat Bantu"),
  P("Pengolahan data dilakukan dengan bahasa Python pada Google Colab/Jupyter Notebook menggunakan pustaka pandas (pengolahan data), SciPy (fungsi distribusi Binomial dan uji chi-square; Virtanen dkk., 2020), dan Matplotlib (grafik). Setiap peluang dihitung dua kali: secara manual dengan rumus Binomial dan dengan fungsi scipy.stats.binom, lalu hasilnya dicocokkan."),
  H2("3.4 Langkah Analisis"),
  ...numList([
    "Menjelaskan permasalahan dan eksperimen (data yang digunakan).",
    "Mendefinisikan peubah acak X.",
    "Mendefinisikan parameter n dan p.",
    "Menghitung peluang peristiwa yang ditetapkan.",
    "Menghitung mean dan variansi X.",
    "Memeriksa kecocokan model dengan data menggunakan uji chi-square dan memeriksa asumsi independensi.",
  ]),
];

// ---------------- BAB IV
const tabelDist = T.map((r) => [r.x, comb(n, r.x), f(r.pmf), f(r.cdf), f(r.harapan, 2), r.observasi]);
const bab4 = [
  H1("BAB IV\nHASIL DAN PEMBAHASAN"),
  H2("4.1 Permasalahan dan Eksperimen (Poin a)"),
  P(`Permasalahan: Dwight Howard adalah penembak lemparan bebas yang lemah. Ingin diketahui sebaran banyaknya lemparan bebas yang masuk bila ia melakukan ${n} lemparan, beserta peluang beberapa peristiwa penting. Eksperimennya adalah lemparan bebas Howard selama musim reguler 2010–2011. Ringkasan datanya:`),
  tcap("Tabel 4.1 Ringkasan data lemparan bebas Dwight Howard, musim reguler 2010–2011"),
  table(["Keterangan", "Nilai"], [
    ["Banyak pertandingan", H.n_game],
    ["Total lemparan bebas", H.N_total],
    ["Lemparan masuk", H.made_total],
    ["Lemparan gagal", H.missed_total],
    ["Persentase masuk", `${f(p * 100, 2)}%`],
    [`Banyak blok ${n} lemparan`, H.k_blok],
    ["Kunjungan 2 lemparan bebas", TR.n_trip],
  ], [4600, 3337]),
  space(),
  H2("4.2 Definisi Peubah Acak (Poin b)"),
  P(`Peubah acak didefinisikan sebagai X = banyaknya lemparan bebas yang masuk dari ${n} lemparan bebas Dwight Howard. Nilai yang mungkin adalah X ∈ {0, 1, 2, …, 10}, sehingga X adalah peubah acak diskret. Keempat syarat proses Bernoulli dipenuhi sebagai berikut:`),
  ...numList([
    `Banyak ulangan tetap, yaitu n = ${n} lemparan per percobaan.`,
    "Setiap lemparan hanya memiliki dua hasil: masuk (sukses) atau gagal.",
    "Setiap lemparan dilakukan dari jarak yang sama tanpa gangguan pemain lawan, sehingga peluang masuk diasumsikan sama, yaitu p. Ini asumsi penyederhanaan yang diperiksa pada Subbab 4.9.",
    "Hasil satu lemparan dianggap tidak memengaruhi lemparan lain (diuji pada Subbab 4.9).",
  ]),
  P(`Dengan demikian X ~ Binomial(n = ${n}, p).`),
  H2("4.3 Definisi Parameter (Poin c)"),
  P("Distribusi Binomial memiliki dua parameter:"),
  bullet([run("n = 10", { bold: true }), run(", yaitu banyak lemparan bebas dalam satu percobaan.")]),
  bullet([run("p", { bold: true }), run(", yaitu peluang satu lemparan bebas masuk. Nilai ini diestimasi dari proporsi lemparan masuk sepanjang musim:")]),
  MEQ(cat(hat(v("p")), o(" = "), pFr(), o(" ≈ "), dec(p), sp(6), hat(v("q")), o(" = 1 − "), hat(v("p")), o(" = "), qFr(), o(" ≈ "), dec(q))),
  P(`Nilai p̂ ini dipakai sebagai parameter p pada seluruh perhitungan berikutnya, sehingga p = ${f(p)} dan q = 1 − p = ${f(q)}. Jadi model yang digunakan adalah X ~ Binomial(10; ${f(p)}). Parameter p di sini didefinisikan sebagai persentase free throw Howard sepanjang musim, sehingga diestimasi dari seluruh ${H.N_total} lemparan. Blok 10 lemparan hanya memakai ${H.k_blok * n} lemparan pertama (${H.made_blok} masuk); estimasi dari blok saja, ${H.made_blok}/${H.k_blok * n} = ${f(H.made_blok / (H.k_blok * n))}, praktis sama dengan p̂ musim.`),
  H2("4.4 Distribusi Peluang Peubah Acak X"),
  P("Dengan rumus (2.3) dan parameter di atas, fungsi massa peluang X adalah:"),
  MEQ(cat(Pof(cat(v("X"), o(" = "), v("x"))), o(" = "), binom(o("10"), v("x")), sup(paren(dec(p)), v("x")), sup(paren(dec(q)), cat(o("10 − "), v("x"))), o(", "), sp(2), v("x"), o(" = 0, 1, …, 10"))),
  P(`Hasilnya disajikan pada tabel distribusi berikut. Kolom “Harapan” adalah frekuensi harapan untuk ${H.k_blok} blok (${H.k_blok} × P(X = x)), sedangkan kolom “Observasi” adalah banyak blok yang benar-benar menghasilkan x lemparan masuk.`),
  tcap(`Tabel 4.2 Distribusi peluang X ~ Binomial(10; ${f(p)}) dan frekuensi pengamatan`),
  table(["x", "C(10,x)", "P(X = x)", "F(x) = P(X ≤ x)", "Harapan", "Observasi"], tabelDist, [700, 1100, 1500, 1837, 1400, 1400]),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 60, after: 120 }, children: [run(`Jumlah seluruh P(X = x) = ${f(T.reduce((a, r) => a + r.pmf, 0))}; jumlah observasi = ${H.k_blok} blok.`, { size: 21, italics: true })] }),
  img("fig_pmf.png"),
  caption(`Gambar 4.1 Perbandingan P(X = x) teoretis dengan frekuensi relatif ${H.k_blok} blok data nyata`),
  P("Gambar 4.1 menunjukkan bahwa bentuk sebaran data nyata mengikuti bentuk distribusi Binomial. Puncak berada di sekitar x = 5 sampai 7, dan kedua ekor sebaran menipis dengan cara yang serupa."),

  H2("4.5 Perhitungan Peluang Peristiwa (Poin d)"),
  P("Ditetapkan empat peristiwa yang relevan dengan permasalahan:"),
  H3(`a) Peluang tepat 6 lemparan masuk, P(X = 6)`),
  MEQ(cat(Pof(cat(v("X"), o(" = 6"))), o(" = "), binom(o("10"), o("6")), sup(paren(pFr()), o("6")), sup(paren(qFr()), o("4"))), null, true),
  MEQ(cat(o("≈ 210 × "), dec(p6, 6), o(" × "), dec(q4, 6), o(" ≈ "), dec(PT["P(X=6)"]))),
  H3("b) Peluang minimal 8 lemparan masuk (penampilan bagus), P(X ≥ 8)"),
  MEQ(cat(Pof(cat(v("X"), o(" ≥ 8"))), o(" = "), sum(cat(v("x"), o("=8")), o("10"), Pof(cat(v("X"), o(" = "), v("x")))),
    o(" ≈ "), dec(pmfOf(8)), o(" + "), dec(pmfOf(9)), o(" + "), dec(pmfOf(10)), o(" ≈ "), dec(PT["P(X>=8)"]))),
  H3("c) Peluang paling banyak 4 lemparan masuk (penampilan buruk), P(X ≤ 4)"),
  MEQ(cat(Pof(cat(v("X"), o(" ≤ 4"))), o(" = "), sum(cat(v("x"), o("=0")), o("4"), Pof(cat(v("X"), o(" = "), v("x"))))), null, true),
  MEQ(cat(o("≈ "), dec(pmfOf(0)), o(" + "), dec(pmfOf(1)), o(" + "), dec(pmfOf(2)), o(" + "), dec(pmfOf(3)), o(" + "), dec(pmfOf(4)), o(" ≈ "), dec(PT["P(X<=4)"]))),
  H3("d) Peluang 5 sampai 7 lemparan masuk, P(5 ≤ X ≤ 7)"),
  MEQ(cat(Pof(cat(o("5 ≤ "), v("X"), o(" ≤ 7"))), o(" = "), v("F"), paren(o("7")), o(" − "), v("F"), paren(o("4")),
    o(" ≈ "), dec(T[7].cdf), o(" − "), dec(T[4].cdf), o(" ≈ "), dec(PT["P(5<=X<=7)"]))),
  P("Perhitungan memakai nilai p eksak (pecahan), sehingga tanda ≈ menunjukkan pembulatan empat desimal. Hasil perhitungan manual sama dengan hasil fungsi scipy.stats.binom di notebook. Tabel 4.3 membandingkan peluang teoretis dengan frekuensi relatif dari data."),
  tcap("Tabel 4.3 Peluang teoretis dan frekuensi relatif data"),
  table(["Peristiwa", "Arti", "Peluang teori", `Frek. relatif (${H.k_blok} blok)`], [
    ["P(X = 6)", "tepat 6 masuk", f(PT["P(X=6)"]), f(PE["P(X=6)"])],
    ["P(X ≥ 8)", "minimal 8 masuk", f(PT["P(X>=8)"]), f(PE["P(X>=8)"])],
    ["P(X ≤ 4)", "paling banyak 4 masuk", f(PT["P(X<=4)"]), f(PE["P(X<=4)"])],
    ["P(5 ≤ X ≤ 7)", "5 sampai 7 masuk", f(PT["P(5<=X<=7)"]), f(PE["P(5<=X<=7)"])],
  ], [1700, 2437, 1800, 2000]),
  space(),
  P(`Interpretasi: dari 10 lemparan bebas, Howard paling mungkin memasukkan 6 lemparan (peluang ${f(PT["P(X=6)"])}). Peluang ia tampil bagus, yaitu minimal 8 masuk, hanya ${f(PT["P(X>=8)"])} atau sekitar 1 dari 6 percobaan. Peluang ia tampil buruk, yaitu paling banyak 4 masuk, ${f(PT["P(X<=4)"])}. Sekitar dua pertiga percobaan (${f(PT["P(5<=X<=7)"])}) berakhir dengan 5 sampai 7 lemparan masuk. Frekuensi relatif data berada dekat dengan nilai teoretis. Selisih terbesar ada pada ${selisihMaks.nama} (${f(selisihMaks.d)}), yang masih wajar untuk sampel yang hanya berisi ${H.k_blok} blok.`),

  H2("4.6 Mean dan Variansi (Poin e)"),
  P("Dengan rumus mean dan variansi distribusi Binomial:"),
  MEQ(cat(v("μ"), o(" = "), v("E"), paren(v("X")), o(" = "), v("np"), o(" = 10 × "), pFr(), o(" ≈ "), dec(H.mean_teori))),
  MEQ(cat(sup(v("σ"), o("2")), o(" = "), o("Var"), paren(v("X")), o(" = "), v("np"), paren(cat(o("1 − "), v("p"))), o(" = 10 × "), pFr(), o(" × "), qFr(), o(" ≈ "), dec(H.var_teori))),
  MEQ(cat(v("σ"), o(" = "), sqrt(dec(H.var_teori)), o(" ≈ "), dec(H.sd_teori))),
  P(`Hasil ini juga diperiksa dengan definisi (2.7) menggunakan Tabel 4.2, dan hasilnya sama. Artinya, dari setiap 10 lemparan bebas Howard diharapkan rata-rata memasukkan sekitar ${f(H.mean_teori, 2)} lemparan, dengan simpangan baku ${f(H.sd_teori, 2)} lemparan.`),
  tcap("Tabel 4.4 Mean dan variansi teoretis dibandingkan dengan data"),
  table(["Ukuran", "Teori Binomial", `Data (${H.k_blok} blok)`], [
    ["Mean", f(H.mean_teori), f(H.mean_emp)],
    ["Variansi", f(H.var_teori), f(H.var_emp)],
  ], [2637, 2650, 2650]),
  space(),
  P(`Mean dan variansi sampel dari ${H.k_blok} blok sangat dekat dengan nilai teoretis. Ini menjadi bukti tambahan bahwa model Binomial sesuai. Pada data yang tidak mengikuti Binomial, misalnya jika peluang masuk sangat berubah-ubah antarpertandingan, variansi data biasanya jauh lebih besar dari npq (overdispersi).`),

  H2("4.7 Uji Kecocokan Model"),
  P(`Hipotesis yang diuji adalah H₀: banyak lemparan masuk per 10 lemparan berdistribusi Binomial(10; ${f(p)}), melawan H₁: tidak berdistribusi Binomial(10; ${f(p)}). Kelas x ≤ 3 dan x ≥ 8 digabung agar frekuensi harapan setiap kelas tidak kurang dari 5.`),
  tcap("Tabel 4.5 Perhitungan uji chi-square"),
  table(["Kelas x", "Oᵢ", "Eᵢ", "(Oᵢ − Eᵢ)² / Eᵢ"],
    C.kelas.map((k, i) => [k.replace("<=", "≤ ").replace(">=", "≥ "), C.obs[i], f(C.exp[i], 2), f((C.obs[i] - C.exp[i]) ** 2 / C.exp[i])])
      .concat([["Jumlah", H.k_blok, f(C.exp.reduce((a, b) => a + b, 0), 2), f(C.stat)]]),
    [1900, 1700, 1900, 2437]),
  space(),
  P(`Derajat bebas = 6 kelas − 1 − 1 parameter (p) = ${C.dof}. Dengan rumus (2.9) diperoleh:`),
  MEQ(cat(sup(v("χ"), o("2")), o(" = "), sum(cat(v("i"), o("=1")), o("6"), frac(sup(paren(cat(sub(v("O"), v("i")), o(" − "), sub(v("E"), v("i")))), o("2")), sub(v("E"), v("i")))),
    o(" ≈ "), dec(C.stat), o(" < "), subsup(v("χ"), tx(`0,05; ${C.dof}`), o("2")), o(" = "), dec(C.kritis_5pct))),
  Pn(`dengan p-value = ${f(C.p_value)} > 0,05. Jadi H₀ tidak ditolak: data lemparan bebas Howard konsisten dengan distribusi Binomial. Gambar 4.2 menunjukkan bahwa fungsi distribusi kumulatif teoretis dan empiris hampir berimpit.`),
  img("fig_cdf.png"),
  caption("Gambar 4.2 Fungsi distribusi kumulatif teoretis F(x) dan empiris"),

  H2("4.8 Kasus Tambahan: Kunjungan Dua Lemparan Bebas"),
  P(`Dalam pertandingan, pemain yang dilanggar saat menembak biasanya mendapat dua lemparan bebas. Ini adalah eksperimen Binomial alami dengan n = 2. Misalkan Y = banyak lemparan masuk dalam satu kunjungan dua lemparan, maka Y ~ Binomial(2; ${f(p)}). Dari data diperoleh ${TR.n_trip} kunjungan dua lemparan.`),
  MEQ(cat(Pof(cat(v("Y"), o(" = 0"))), o(" = "), sup(paren(qFr()), o("2")), o(" ≈ "), dec(TR.pmf[0]))),
  MEQ(cat(Pof(cat(v("Y"), o(" = 1"))), o(" = "), binom(o("2"), o("1")), pFr(), o(" × "), qFr(), o(" ≈ "), dec(TR.pmf[1]))),
  MEQ(cat(Pof(cat(v("Y"), o(" = 2"))), o(" = "), sup(paren(pFr()), o("2")), o(" ≈ "), dec(TR.pmf[2]))),
  tcap("Tabel 4.6 Distribusi Y untuk kunjungan dua lemparan bebas"),
  table(["y", "P(Y = y) teori", `Frekuensi data`, "Frek. relatif data"],
    [0, 1, 2].map((y) => [y, f(TR.pmf[y]), TR.obs[y], f(TR.obs[y] / TR.n_trip)]), [1300, 2200, 2037, 2400]),
  img("fig_trip.png", 430),
  caption(`Gambar 4.3 Distribusi Y teoretis dan frekuensi relatif ${TR.n_trip} kunjungan dua lemparan`),
  P("Nilai harapan dan variansi Y adalah:"),
  MEQ(cat(v("E"), paren(v("Y")), o(" = 2"), v("p"), o(" ≈ "), dec(TR.mean_teori), sp(6), o("Var"), paren(v("Y")), o(" = 2"), v("pq"), o(" ≈ "), dec(TR.var_teori))),
  P(`Rata-rata data adalah ${f(TR.mean_emp)} poin dengan variansi ${f(TR.var_emp)}. Artinya, setiap kali Howard mendapat dua lemparan bebas, timnya rata-rata memperoleh sekitar ${f(TR.mean_teori, 2)} poin. Sebagai pembanding, pemain dengan persentase rata-rata liga (${f(H.liga_p * 100, 2)}%) menghasilkan E(Y) = 2 × ${f(H.liga_p)} ≈ ${f(2 * H.liga_p, 2)} poin. Jadi melanggar Howard “menghemat” sekitar ${f(2 * H.liga_p - TR.mean_teori, 2)} poin per kunjungan dibanding melanggar pemain rata-rata. Apakah strategi sengaja melanggar menguntungkan secara keseluruhan masih bergantung pada faktor lain di luar cakupan makalah ini, misalnya efisiensi serangan normal lawan dan risiko akumulasi pelanggaran.`),

  H2("4.9 Pemeriksaan Asumsi Independensi dan Peluang Konstan"),
  P("Distribusi Binomial mengasumsikan lemparan saling bebas dan peluang sukses yang sama. Kedua asumsi ini diperiksa dengan tiga uji: (1) independensi lemparan pertama dan kedua dalam satu kunjungan, (2) keacakan seluruh barisan lemparan, dan (3) kesamaan peluang lemparan pertama dan kedua."),
  H3("a) Independensi lemparan ke-1 dan ke-2"),
  P("Hipotesis: H₀: hasil lemparan kedua saling bebas dengan hasil lemparan pertama, melawan H₁: keduanya tidak saling bebas."),
  tcap("Tabel 4.7 Tabel kontingensi lemparan ke-1 dan ke-2"),
  table(["", "Ke-2 masuk", "Ke-2 gagal", "Jumlah"], [
    ["Ke-1 masuk", TR.tabel_independensi[0][0], TR.tabel_independensi[0][1], TR.n_in],
    ["Ke-1 gagal", TR.tabel_independensi[1][0], TR.tabel_independensi[1][1], TR.n_out],
    ["Jumlah", TR.tabel_independensi[0][0] + TR.tabel_independensi[1][0], TR.tabel_independensi[0][1] + TR.tabel_independensi[1][1], TR.n_trip],
  ], [2237, 1900, 1900, 1900]),
  space(),
  P(`Diperoleh P(ke-2 masuk | ke-1 masuk) = ${f(TR.p2_given_in)} dan P(ke-2 masuk | ke-1 gagal) = ${f(TR.p2_given_out)}. Uji independensi chi-square pada Tabel 4.7 memakai rumus (2.9) dengan frekuensi harapan tiap sel Eᵢⱼ = (jumlah baris i × jumlah kolom j) / ${TR.n_trip}, derajat bebas 1, tanpa koreksi kontinuitas Yates. Hasilnya:`),
  MEQ(cat(sup(v("χ"), o("2")), o(" = "), dec(TR.ind_chi2), o(" < "), subsup(v("χ"), tx("0,05; 1"), o("2")), o(" = "), dec(TR.ind_kritis))),
  Pn(`dengan p-value = ${f(TR.ind_p_value)} > 0,05. Jadi H₀ tidak ditolak: hasil lemparan pertama tidak terbukti memengaruhi lemparan kedua. Temuan ini sejalan dengan penelitian Gilovich, Vallone, dan Tversky (1985) yang tidak menemukan bukti kuat bahwa keberhasilan lemparan bebas pertama memengaruhi lemparan kedua.`),
  H3("b) Keacakan seluruh barisan lemparan"),
  P(`Uji pada butir (a) hanya mencakup pasangan dalam satu kunjungan. Untuk seluruh barisan ${H.N_total} lemparan (termasuk antarkunjungan dan antarpertandingan) dipakai uji runs Wald–Wolfowitz. Dengan n₁ = ${RU.n1} masuk dan n₀ = ${RU.n0} gagal, banyak runs yang teramati R = ${RU.runs}, sedangkan menurut (2.10) dan (2.11) nilai harapan banyak runs adalah ${f(RU.mean, 2)} dengan simpangan baku ${f(Math.sqrt(RU.var), 2)}. Dengan (2.12):`),
  MEQ(cat(v("z"), o(" = "), frac(cat(o(`${RU.runs} − `), dec(RU.mean, 2)), dec(Math.sqrt(RU.var), 2)), o(" ≈ "), dec(RU.z, 2))),
  Pn(`dengan p-value = ${f(RU.p_value)} > 0,05, sehingga keacakan barisan tidak ditolak. Korelasi antara hasil satu lemparan dan lemparan berikutnya juga hampir nol (r = ${f(RU.lag1, 3)}). Karena itu, blok 10 lemparan yang melintasi batas pertandingan tetap dapat dipandang sebagai 10 percobaan yang saling bebas.`),
  H3("c) Kesamaan peluang lemparan ke-1 dan ke-2"),
  P(`Peluang masuk lemparan pertama (${f(TR.p_ke1)}) lebih kecil daripada lemparan kedua (${f(TR.p_ke2)}). Uji McNemar untuk H₀: p₁ = p₂ memakai pasangan yang hasilnya berbeda (masuk–gagal = ${TR.b10}, gagal–masuk = ${TR.b01}). Dengan (2.13):`),
  MEQ(cat(sup(v("χ"), o("2")), o(" = "), frac(sup(paren(o(`${TR.b10} − ${TR.b01}`)), o("2")), o(`${TR.b10} + ${TR.b01}`)), o(" ≈ "), dec(TR.mcnemar), o(" > "), subsup(v("χ"), tx("0,05; 1"), o("2")), o(" = "), dec(TR.ind_kritis))),
  Pn(`dengan p-value = ${f(TR.mcnemar_p)} < 0,05. Jadi H₀ ditolak: lemparan kedua memang lebih sering masuk.`),
  P("Artinya, asumsi p konstan adalah penyederhanaan, bukan syarat yang terpenuhi secara mutlak. Jika peluang tiap lemparan sedikit berbeda, banyak sukses mengikuti distribusi Poisson-Binomial dengan mean dan variansi:"),
  MEQ(cat(v("E"), paren(v("X")), o(" = "), sum(cat(v("i"), o("=1")), v("n"), sub(v("p"), v("i"))), o(" = "), v("n"), bar(v("p")))),
  MEQ(cat(o("Var"), paren(v("X")), o(" = "), sum(cat(v("i"), o("=1")), v("n"), cat(sub(v("p"), v("i")), paren(cat(o("1 − "), sub(v("p"), v("i")))))), o(" = "), v("n"), bar(v("p")), paren(cat(o("1 − "), bar(v("p")))), o(" − "), sum(cat(v("i"), o("=1")), v("n"), sup(paren(cat(sub(v("p"), v("i")), o(" − "), bar(v("p")))), o("2"))))),
  Pn("Mean sama dengan Binomial, sedangkan variansi sedikit lebih kecil. Selisih p₁ dan p₂ di sini kecil, sehingga Σ(pᵢ − p̄)² juga kecil dan distribusi Binomial(n, p̄) tetap menjadi pendekatan yang sangat dekat. Hal ini dikonfirmasi oleh uji kecocokan pada Subbab 4.7 dan oleh kedekatan variansi data dengan npq pada Subbab 4.6."),
];

// ---------------- BAB V
const bab5 = [
  H1("BAB V\nPENUTUP"),
  H2("5.1 Kesimpulan"),
  ...numList([
    `Banyak lemparan bebas yang masuk dari 10 lemparan Dwight Howard pada musim reguler NBA 2010–2011 dapat dimodelkan dengan distribusi Binomial. Uji chi-square menghasilkan χ² = ${f(C.stat)} (p-value = ${f(C.p_value)}), sehingga model tidak ditolak.`,
    `Peubah acak X = banyak lemparan masuk dari 10 lemparan, dengan X ~ Binomial(n = 10; p = ${f(p)}). Parameter p diestimasi dari ${H.made_total} lemparan masuk dari ${H.N_total} lemparan.`,
    `Peluang peristiwa: P(X = 6) = ${f(PT["P(X=6)"])}, P(X ≥ 8) = ${f(PT["P(X>=8)"])}, P(X ≤ 4) = ${f(PT["P(X<=4)"])}, dan P(5 ≤ X ≤ 7) = ${f(PT["P(5<=X<=7)"])}.`,
    `Mean E(X) = ${f(H.mean_teori)} dan variansi Var(X) = ${f(H.var_teori)}. Nilai ini dekat dengan mean data ${f(H.mean_emp)} dan variansi data ${f(H.var_emp)}.`,
    `Pada kunjungan dua lemparan bebas, Y ~ Binomial(2; ${f(p)}) dengan E(Y) = ${f(TR.mean_teori)} poin per kunjungan. Independensi lemparan ke-1 dan ke-2 tidak ditolak (p-value = ${f(TR.ind_p_value)}), begitu pula keacakan seluruh barisan lemparan (uji runs, p-value = ${f(RU.p_value)}). Peluang lemparan ke-2 lebih besar dari ke-1 (uji McNemar, p-value = ${f(TR.mcnemar_p)}), sehingga p konstan merupakan pendekatan, tetapi pendekatan ini terbukti cocok dengan data.`,
  ]),
  H2("5.2 Saran"),
  ...numList([
    "Analisis dapat diperluas ke pemain lain atau musim lain untuk membandingkan nilai p antarpemain.",
    "Perbedaan peluang lemparan pertama dan kedua dapat dimodelkan lebih lanjut, misalnya dengan dua parameter p yang berbeda.",
    "Untuk sampel yang lebih besar, dapat dibandingkan hasil distribusi Binomial dengan pendekatan distribusi Normal.",
  ]),
];

const pustaka = [
  "Gilovich, T., Vallone, R., & Tversky, A. (1985). The hot hand in basketball: On the misperception of random sequences. Cognitive Psychology, 17(3), 295–314.",
  "Mantey, S. (t.t.). NBA Free Throws [Dataset]. Kaggle. Diakses dari https://www.kaggle.com/datasets/sebastianmantey/nba-free-throws",
  "Montgomery, D. C., & Runger, G. C. (2014). Applied Statistics and Probability for Engineers (6th ed.). Hoboken, NJ: John Wiley & Sons.",
  "Ross, S. M. (2019). A First Course in Probability (10th ed.). Boston: Pearson.",
  "Virtanen, P., Gommers, R., Oliphant, T. E., dkk. (2020). SciPy 1.0: Fundamental algorithms for scientific computing in Python. Nature Methods, 17, 261–272.",
  "Walpole, R. E., Myers, R. H., Myers, S. L., & Ye, K. (2012). Probability & Statistics for Engineers & Scientists (9th ed.). Boston: Pearson.",
];
const babPustaka = [
  H1("DAFTAR PUSTAKA"),
  ...pustaka.map((t) => new Paragraph({ children: [run(t)], alignment: AlignmentType.LEFT, spacing: { line: 300, after: 160 }, indent: { left: 567, hanging: 567 } })),
];

const lampiran = [
  H1("LAMPIRAN"),
  H2("Lampiran A. Berkas Pengolahan Data"),
  Pn("Seluruh perhitungan dapat dijalankan ulang dengan berkas berikut:"),
  bullet("notebook/Demo_Binomial_FreeThrow.ipynb: notebook demo untuk Google Colab/Jupyter (dataset diunduh otomatis)."),
  bullet("scripts/analisis.py: skrip yang menghasilkan semua angka dan grafik pada makalah ini."),
  H2("Lampiran B. Potongan Kode Inti (Python)"),
  ...[
    "import pandas as pd, scipy.stats",
    "df = pd.read_csv(\"free_throws.csv\")",
    "allstar = df.game.isin([\"EAST - WEST\", \"WEST - EAST\"])",
    "df = df[~allstar]                          # buang laga All-Star",
    "d = df[(df.player == \"Dwight Howard\") & (df.season == \"2010 - 2011\")",
    "       & (df.playoffs == \"regular\")].copy()",
    "d[\"urutan\"] = range(len(d))",
    "d = d.sort_values([\"game_id\", \"urutan\"], kind=\"stable\")",
    "p = d.shot_made.sum() / len(d)            # estimasi p",
    "X = d.shot_made.to_numpy()[:910].reshape(91, 10).sum(axis=1)",
    "B = scipy.stats.binom(10, p)",
    "B.pmf(6), B.sf(7), B.cdf(4), B.cdf(7) - B.cdf(4)",
    "B.mean(), B.var()                         # mean dan variansi",
  ].map((t) => new Paragraph({ spacing: { line: 260, after: 0 }, children: [new TextRun({ text: t, font: "Courier New", size: 19 })] })),
];

// ================================================================== DOKUMEN
const footerNum = (fmt) => new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 22 })] })] });
const page = { size: { width: 11906, height: 16838 }, margin: { top: 1701, bottom: 1701, left: 2268, right: 1701 } };

const numberingConfig = [
  { reference: "bullet", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 567, hanging: 283 } } } }] },
  ...NUM_REFS.map((ref) => ({ reference: ref, levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 567, hanging: 360 } } } }] })),
];

const doc = new Document({
  creator: "Kelompok M",
  title: "Penerapan Distribusi Binomial pada Free Throw Dwight Howard",
  features: { updateFields: true },
  styles: {
    default: { document: { run: { font: FONT, size: 24 } } },
    paragraphStyles: [
      { id: "TOC1", name: "toc 1", basedOn: "Normal", next: "Normal", run: { font: FONT, size: 24 }, paragraph: { spacing: { before: 0, after: 0, line: 252 } } },
      { id: "TOC2", name: "toc 2", basedOn: "Normal", next: "Normal", run: { font: FONT, size: 24 }, paragraph: { spacing: { before: 0, after: 0, line: 252 }, indent: { left: 240 } } },
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 28, bold: true }, paragraph: { spacing: { before: 0, after: 360, line: 360 }, alignment: AlignmentType.CENTER, keepNext: true, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 24, bold: true }, paragraph: { spacing: { before: 240, after: 120 }, keepNext: true, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 24, bold: true, italics: true }, paragraph: { spacing: { before: 160, after: 60 }, keepNext: true, outlineLevel: 2 } },
    ],
  },
  numbering: { config: numberingConfig },
  sections: [
    { properties: { page }, children: sampul },
    { properties: { page: { ...page, pageNumbers: { start: 1, formatType: NumberFormat.LOWER_ROMAN } }, type: SectionType.NEXT_PAGE },
      footers: { default: footerNum() }, children: depan },
    { properties: { page: { ...page, pageNumbers: { start: 1, formatType: NumberFormat.DECIMAL } }, type: SectionType.NEXT_PAGE },
      footers: { default: footerNum() }, children: [...bab1, ...bab2, ...bab3, ...bab4, ...bab5, ...babPustaka, ...lampiran] },
  ],
});

// Judul BAB memakai dua baris: ganti "\n" di H1 menjadi break
const out = path.join(OUT_DIR, "Makalah_Binomial_FreeThrow.docx");
const JSZip = require("jszip");
Packer.toBuffer(doc).then(async (buf) => {
  const zip = await JSZip.loadAsync(buf);
  let xml = await zip.file("word/document.xml").async("string");
  let diganti = 0;
  xml = xml.replace(/<w:p>(?:(?!<w:p>)[\s\S])*?@@EQ(\d+)@@[\s\S]*?<\/w:p>/g, (_, i) => {
    diganti++; const e = EQS[+i]; return M.paragraph(e.math, e.num, CONTENT_W, e.keep);
  });
  if (diganti !== EQS.length || xml.includes("@@EQ")) throw new Error(`Rumus terpasang ${diganti} dari ${EQS.length}`);
  zip.file("word/document.xml", xml);
  fs.writeFileSync(out, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
  console.log("Tersimpan:", out, "| rumus:", EQS.length, "| bernomor:", EQS.filter((e) => e.num).length);
});
