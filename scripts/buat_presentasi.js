// Membuat slide presentasi .pptx dari output/hasil.json.
// Jalankan dari folder proyek:  node scripts/buat_presentasi.js
const fs = require("fs");
const path = require("path");
const pptxgen = require("pptxgenjs");

const ROOT = path.resolve(__dirname, "..");
const H = JSON.parse(fs.readFileSync(path.join(ROOT, "output", "hasil.json"), "utf8"));
const OUT_DIR = path.join(ROOT, "presentasi");
fs.mkdirSync(OUT_DIR, { recursive: true });
const OUT = path.join(OUT_DIR, "Presentasi_Binomial_FreeThrow.pptx");
const LOGO = path.join(ROOT, "makalah", "logo-telkom-university.png");
const { applyTheme } = require("./apply_theme.js");

const f = (v, d = 4) => v.toFixed(d).replace(".", ",").replace(/^-/, "−");
const ribu = (v) => v.toLocaleString("en-US").replace(/,/g, ".");
const n = H.n, p = H.p, q = H.q, T = H.tabel, PT = H.peristiwa_teori, PE = H.peristiwa_empiris, C = H.chi2, TR = H.trip, RU = H.runs;
const FR = `${H.made_total}/${H.N_total}`, FQ = `${H.missed_total}/${H.N_total}`;

// ---------------------------------------------------------------- tema
const HEX = { marun: "8B1E2D", marunTua: "5A1420", abu: "8A8F98", teks: "222222", teks2: "555B66", latar2: "F6F0F1", garis: "E3E3E3" };
const THEME = {
  name: "Akademik Marun", headFontFace: "Calibri", bodyFontFace: "Calibri",
  colors: { dk1: HEX.teks, lt1: "FFFFFF", dk2: HEX.teks2, lt2: HEX.latar2, accent1: HEX.marun, accent2: HEX.abu,
    accent3: "C8A24A", accent4: "2F4858", accent5: "B85C6A", accent6: "6B7280", hlink: HEX.marun, folHlink: HEX.marunTua },
};

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9"; // 10 x 5.625 in
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
pres.title = "Penerapan Distribusi Binomial pada Free Throw Dwight Howard";
pres.author = "Kelompok [Nomor Kelompok]";
const SC = pres.SchemeColor;

// ---------------------------------------------------------------- layout
pres.defineSlideMaster({
  title: "JUDUL", background: { color: "FFFFFF" },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 1.2, w: 6.5, h: 1.75, fontSize: 32, bold: true, color: SC.accent1, valign: "bottom", align: "left", margin: 0 }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 0.6, y: 3.1, w: 6.2, h: 1.6, fontSize: 16, color: SC.text1, valign: "top", margin: 0 }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "ISI", background: { color: "FFFFFF" },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.5, y: 0.3, w: 9, h: 0.7, fontSize: 28, bold: true, color: SC.accent1, valign: "middle", margin: 0 }, text: "" } },
    { text: { text: "Teori Peluang (CAK2GAB3) · Distribusi Binomial", options: { x: 0.5, y: 5.2, w: 6, h: 0.3, fontSize: 10, color: SC.accent2, margin: 0 } } },
  ],
  slideNumber: { x: 9.0, y: 5.2, w: 0.5, h: 0.3, fontSize: 10, color: SC.accent2, align: "right" },
});
pres.defineSlideMaster({
  title: "PEMBATAS", background: { color: HEX.marun },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 1.8, w: 8.4, h: 1.2, fontSize: 40, bold: true, color: SC.background1, valign: "bottom", align: "left", margin: 0 }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 0.8, y: 3.1, w: 8.4, h: 0.8, fontSize: 18, color: SC.background1, valign: "top", margin: 0 }, text: "" } },
  ],
});

// ---------------------------------------------------------------- helper
const tb = (s, text, o) => s.addText(text, { isTextBox: true, fontSize: 15, color: SC.text1, margin: 0, valign: "top", ...o });
// Gambar rumus dari scripts/rumus_slide.py (ukuran fisik sudah sesuai pt). cx: rata tengah dalam lebar kotak.
const RZ_DIR = path.join(ROOT, "output", "rumus");
const RZ = JSON.parse(fs.readFileSync(path.join(RZ_DIR, "ukuran.json"), "utf8"));
const rumus = (s, nama, x, y, alt, cx = null) => {
  const { w, h } = RZ[nama];
  s.addImage({ path: path.join(RZ_DIR, `${nama}.png`), x: cx ? x + (cx - w) / 2 : x, y, w, h, altText: alt, objectName: `rumus-${nama}` });
  return y + h;
};
const card = (s, x, y, w, h, name) => s.addShape(pres.shapes.ROUNDED_RECTANGLE, {
  x, y, w, h, rectRadius: 0.08, fill: { color: SC.background2 }, line: { color: SC.background2 }, objectName: name });
const badge = (s, x, y, label, name) => {
  s.addShape(pres.shapes.OVAL, { x, y, w: 0.42, h: 0.42, fill: { color: SC.accent1 }, line: { color: SC.accent1 }, objectName: name });
  s.addText(label, { isTextBox: true, x, y, w: 0.42, h: 0.42, fontSize: 14, bold: true, color: SC.background1, align: "center", valign: "middle", margin: 0 });
};
const stat = (s, x, y, w, big, small, o = {}) => {
  tb(s, big, { x, y, w, h: 0.8, fontSize: o.size || 40, bold: true, color: o.color || SC.accent1, valign: "bottom" });
  tb(s, small, { x, y: y + 0.85, w, h: 0.6, fontSize: 13, color: SC.text2 });
};
const tableOpts = (x, y, w, colW) => ({ x, y, w, colW, fontSize: 13, fontFace: "Calibri", color: HEX.teks, border: { type: "solid", pt: 0.75, color: HEX.garis }, align: "center", valign: "middle", rowH: 0.3 });
const th = (t) => ({ text: t, options: { bold: true, color: "FFFFFF", fill: { color: HEX.marun } } });
const chartBase = {
  catAxisLabelColor: HEX.teks2, valAxisLabelColor: HEX.teks2, catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt",
  catAxisLabelFontSize: 11, valAxisLabelFontSize: 10, valGridLine: { color: HEX.garis, size: 0.5 }, catGridLine: { style: "none" },
  chartColors: [HEX.marun, HEX.abu], showLegend: true, legendPos: "t", legendFontSize: 11, legendFontFace: "+mn-lt", legendColor: HEX.teks2,
  barGapWidthPct: 40, dataLabelFontFace: "+mn-lt", dataLabelColor: HEX.teks, dataLabelFontSize: 9,
  catAxisTitleFontFace: "+mn-lt", valAxisTitleFontFace: "+mn-lt", titleFontFace: "+mn-lt",
};

let sec = "";
const slide = (master, section) => { if (section !== sec) { pres.addSection({ title: section }); sec = section; } return pres.addSlide({ masterName: master, sectionTitle: section }); };

// ================================================================ 1. Judul
let s = slide("JUDUL", "Pembukaan");
s.addText("Penerapan Distribusi Binomial pada Free Throw Dwight Howard", { placeholder: "title" });
s.addText([
  { text: "NBA musim reguler 2010–2011", options: { breakLine: true } },
  { text: "Tugas Besar Teori Peluang (CAK2GAB3)", options: { breakLine: true, color: SC.text2 } },
  { text: "Kelompok [Nomor Kelompok] · [Kelas]", options: { color: SC.text2 } },
], { placeholder: "body" });
s.addImage({ path: LOGO, x: 7.45, y: 1.25, w: 1.9, h: 1.9 * 2371 / 1943, altText: "Logo Telkom University", objectName: "logo" });
s.addNotes("Perkenalkan kelompok. Topik: memodelkan lemparan bebas Dwight Howard dengan distribusi Binomial memakai data nyata NBA.");

// ================================================================ 2. Agenda
s = slide("ISI", "Pembukaan");
s.addText("Lima poin tugas yang kami jawab", { placeholder: "title" });
const agenda = [
  ["a", "Permasalahan & data", `Free throw Howard, ${H.N_total} lemparan nyata`],
  ["b", "Peubah acak", "X = banyak masuk dari 10 lemparan"],
  ["c", "Parameter", `n = 10, p = ${FR}`],
  ["d", "Peluang peristiwa", "4 peristiwa + cek dengan data"],
  ["e", "Mean & variansi", "np dan np(1 − p)"],
  ["+", "Validasi model", "Uji chi-square & independensi"],
];
agenda.forEach(([k, t, d], i) => {
  const col = i % 2, row = Math.floor(i / 2);
  const x = 0.5 + col * 4.6, y = 1.3 + row * 1.2;
  card(s, x, y, 4.4, 1.0, `agenda-${k}`);
  badge(s, x + 0.25, y + 0.29, k, `badge-${k}`);
  tb(s, t, { x: x + 0.85, y: y + 0.17, w: 3.4, h: 0.35, fontSize: 16, bold: true });
  tb(s, d, { x: x + 0.85, y: y + 0.52, w: 3.4, h: 0.35, fontSize: 13, color: SC.text2 });
});
s.addNotes("Presentasi mengikuti lima poin uraian tugas a sampai e, ditambah validasi model sebagai nilai tambah.");

// ================================================================ 3. Permasalahan
s = slide("ISI", "a. Permasalahan & Data");
s.addText("Howard kuat di bawah ring, lemah di garis free throw", { placeholder: "title" });
stat(s, 0.5, 1.3, 2.8, `${f(p * 100, 1)}%`, "persentase free throw Howard, musim reguler 2010–2011");
stat(s, 3.5, 1.3, 2.8, `${f(H.liga_p * 100, 1)}%`, "rata-rata seluruh pemain NBA pada musim yang sama", { color: SC.accent2 });
stat(s, 6.5, 1.3, 3.0, ribu(H.N_total), "lemparan bebas Howard, terbanyak di liga musim itu");
card(s, 0.5, 3.2, 9, 1.7, "pertanyaan");
tb(s, "Pertanyaan peluang", { x: 0.8, y: 3.4, w: 8.4, h: 0.35, fontSize: 16, bold: true, color: SC.accent1 });
tb(s, "Jika Howard melakukan 10 lemparan bebas, berapa peluang ia memasukkan sejumlah tertentu, dan berapa yang bisa diharapkan rata-rata? Tim lawan sering sengaja melanggarnya, jadi jawabannya punya arti strategis.",
  { x: 0.8, y: 3.8, w: 8.4, h: 1.0, fontSize: 15 });
s.addNotes(`Howard hanya ${f(p * 100, 2)}% sementara rata-rata liga ${f(H.liga_p * 100, 2)}% (dihitung dari ${ribu(H.liga_n)} lemparan di dataset). Karena itu lawan sengaja melanggarnya.`);

// ================================================================ 4. Data & eksperimen
s = slide("ISI", "a. Permasalahan & Data");
s.addText(`Dari 618 ribu catatan menjadi ${H.k_blok} percobaan Binomial`, { placeholder: "title" });
const alur = [
  [ribu(H.sumber.total_baris), "catatan free throw NBA 2006–2016 (Kaggle)"],
  [ribu(H.N_total), "free throw Howard, reguler 2010–2011, urut kronologis"],
  [`${H.made_total} / ${H.missed_total}`, `masuk / gagal dari ${H.n_game} pertandingan (tanpa laga All-Star)`],
  [String(H.k_blok), `blok berisi 10 lemparan berurutan (sisa ${H.sisa} tidak dipakai)`],
];
alur.forEach(([big, small], i) => {
  const x = 0.5 + i * 2.35;
  card(s, x, 1.35, 2.1, 2.3, `alur-${i}`);
  tb(s, big, { x: x + 0.15, y: 1.55, w: 1.8, h: 0.7, fontSize: 28, bold: true, color: SC.accent1, align: "center", valign: "middle" });
  tb(s, small, { x: x + 0.15, y: 2.35, w: 1.8, h: 1.2, fontSize: 13, color: SC.text2, align: "center" });
  if (i < 3) s.addShape(pres.shapes.RIGHT_ARROW, { x: x + 2.13, y: 2.35, w: 0.19, h: 0.3, fill: { color: SC.accent2 }, line: { color: SC.accent2 }, objectName: `panah-${i}` });
});
tb(s, [
  { text: "Eksperimen acak: ", options: { bold: true } },
  { text: "satu lemparan bebas, hasilnya masuk (sukses) atau gagal. Setiap blok 10 lemparan adalah satu kali pengulangan eksperimen “10 lemparan bebas”." },
], { x: 0.5, y: 3.95, w: 9, h: 0.9, fontSize: 15 });
s.addNotes("Sumber: dataset NBA Free Throws di Kaggle. Kolom shot_made bernilai 1 jika masuk. Data difilter lalu dibagi menjadi blok 10 lemparan.");

// ================================================================ 5. Teori
s = slide("ISI", "b–c. Peubah Acak & Parameter");
s.addText("Syarat distribusi Binomial dan asumsinya", { placeholder: "title" });
const syarat = [
  ["Jumlah percobaan tetap", "n = 10 lemparan per blok"],
  ["Dua hasil", "masuk atau gagal"],
  ["Peluang sukses sama (asumsi)", "kondisi seragam; pendekatan, diuji di slide 13"],
  ["Saling bebas", "diuji dengan data (slide 13)"],
];
syarat.forEach(([t, d], i) => {
  const y = 1.25 + i * 0.85;
  badge(s, 0.5, y + 0.05, String(i + 1), `syarat-${i}`);
  tb(s, t, { x: 1.1, y, w: 3.6, h: 0.32, fontSize: 16, bold: true });
  tb(s, d, { x: 1.1, y: y + 0.34, w: 3.6, h: 0.32, fontSize: 13, color: SC.text2 });
});
card(s, 5.1, 1.25, 4.4, 3.3, "rumus");
tb(s, "Fungsi massa peluang", { x: 5.4, y: 1.45, w: 3.8, h: 0.35, fontSize: 16, bold: true, color: SC.accent1 });
rumus(s, "s5_pmf", 5.4, 1.95, "P(X = x) = C(n, x) p^x (1 − p)^(n − x)", 3.8);
tb(s, "x = 0, 1, …, n", { x: 5.4, y: 2.55, w: 3.8, h: 0.35, fontSize: 13, color: SC.text2, align: "center" });
rumus(s, "s5_mean", 5.4, 3.1, "E(X) = np", 3.8);
rumus(s, "s5_var", 5.4, 3.6, "Var(X) = np(1 − p)", 3.8);
s.addNotes("Empat syarat proses Bernoulli dan rumus Binomial. Syarat independensi kami uji langsung dengan data di bagian validasi.");

// ================================================================ 6. Peubah acak & parameter
s = slide("ISI", "b–c. Peubah Acak & Parameter");
s.addText(`X ∼ Binomial(n = 10; p = ${f(p)})`, { placeholder: "title" });
card(s, 0.5, 1.25, 4.3, 3.4, "peubah");
badge(s, 0.75, 1.45, "b", "badge-b2");
tb(s, "Peubah acak", { x: 1.3, y: 1.5, w: 3.3, h: 0.35, fontSize: 18, bold: true, color: SC.accent1 });
tb(s, [
  { text: "X", options: { bold: true } },
  { text: " = banyaknya free throw yang masuk dari 10 lemparan bebas Dwight Howard", options: { breakLine: true } },
  { text: " ", options: { breakLine: true } },
  { text: "Nilai: X ∈ {0, 1, 2, …, 10} → diskret", options: { color: SC.text2 } },
], { x: 0.8, y: 2.1, w: 3.8, h: 2.3, fontSize: 15 });
card(s, 5.2, 1.25, 4.3, 3.4, "parameter");
badge(s, 5.45, 1.45, "c", "badge-c2");
tb(s, "Parameter", { x: 6.0, y: 1.5, w: 3.3, h: 0.35, fontSize: 18, bold: true, color: SC.accent1 });
tb(s, "n = 10", { x: 5.5, y: 2.1, w: 3.8, h: 0.4, fontSize: 20, bold: true });
tb(s, "banyak lemparan per percobaan", { x: 5.5, y: 2.5, w: 3.8, h: 0.3, fontSize: 13, color: SC.text2 });
rumus(s, "s6_p", 5.5, 2.95, `p̂ = ${FR} ≈ ${f(p)}`);
tb(s, [{ text: "peluang satu lemparan masuk, dipakai sebagai p", options: { breakLine: true } }, { text: `q = 1 − p ≈ ${f(q)}` }], { x: 5.5, y: 3.65, w: 3.8, h: 0.6, fontSize: 13, color: SC.text2 });
s.addNotes("p diestimasi dengan proporsi sukses sampel, yaitu persentase free throw sepanjang musim. Ini penduga kemungkinan maksimum.");

// ================================================================ 7. Distribusi
s = slide("ISI", "d. Peluang Peristiwa");
s.addText("Bentuk data nyata mengikuti kurva Binomial", { placeholder: "title" });
const labels = T.map((r) => String(r.x));
s.addChart(pres.charts.BAR, [
  { name: `Teori Binomial(10; ${f(p)})`, labels, values: T.map((r) => +r.pmf.toFixed(4)) },
  { name: `Data nyata (${H.k_blok} blok)`, labels, values: T.map((r) => +(r.observasi / H.k_blok).toFixed(4)) },
], { ...chartBase, x: 0.4, y: 1.1, w: 6.0, h: 3.9, barDir: "col", valAxisMaxVal: 0.3, valAxisLabelFormatCode: "0.00",
  showCatAxisTitle: true, catAxisTitle: "x = banyak free throw masuk dari 10", catAxisTitleColor: HEX.teks2, catAxisTitleFontSize: 11,
  objectName: "grafik-pmf" });
s.addTable([
  [th("x"), th("P(X = x)"), th("Harapan"), th("Obs.")],
  ...T.filter((r) => r.x >= 2 && r.x <= 9).map((r) => [String(r.x), f(r.pmf), f(r.harapan, 1), String(r.observasi)]),
], tableOpts(6.55, 1.2, 2.95, [0.45, 0.95, 0.85, 0.7]));
tb(s, `Harapan = ${H.k_blok} × P(X = x); Obs. = banyak blok. x = 0, 1, 10 berpeluang < 0,006 (tidak ditampilkan).`, { x: 6.55, y: 4.05, w: 2.95, h: 0.75, fontSize: 11, color: SC.text2 });
s.addNotes(`Batang marun adalah peluang teoretis, batang abu-abu adalah frekuensi relatif ${H.k_blok} blok nyata. Puncaknya di 5–7.`);

// ================================================================ 8. Peluang peristiwa
s = slide("ISI", "d. Peluang Peristiwa");
s.addText("Empat peristiwa yang kami hitung", { placeholder: "title" });
const ev = [
  ["P(X = 6)", "tepat 6 masuk", PT["P(X=6)"], PE["P(X=6)"]],
  ["P(X ≥ 8)", "tampil bagus", PT["P(X>=8)"], PE["P(X>=8)"]],
  ["P(X ≤ 4)", "tampil buruk", PT["P(X<=4)"], PE["P(X<=4)"]],
  ["P(5 ≤ X ≤ 7)", "hasil biasa", PT["P(5<=X<=7)"], PE["P(5<=X<=7)"]],
];
ev.forEach(([nm, arti, t, e], i) => {
  const x = 0.5 + i * 2.3;
  card(s, x, 1.25, 2.1, 2.75, `peristiwa-${i}`);
  tb(s, nm, { x: x + 0.15, y: 1.4, w: 1.8, h: 0.4, fontSize: 17, bold: true, align: "center" });
  tb(s, arti, { x: x + 0.15, y: 1.8, w: 1.8, h: 0.3, fontSize: 12, color: SC.text2, align: "center" });
  tb(s, f(t), { x: x + 0.15, y: 2.2, w: 1.8, h: 0.75, fontSize: 32, bold: true, color: SC.accent1, align: "center", valign: "middle" });
  tb(s, "teori", { x: x + 0.15, y: 2.95, w: 1.8, h: 0.25, fontSize: 11, color: SC.text2, align: "center" });
  tb(s, `data: ${f(e)}`, { x: x + 0.15, y: 3.35, w: 1.8, h: 0.35, fontSize: 14, color: SC.text2, align: "center" });
});
tb(s, `Howard hanya punya peluang ${f(PT["P(X>=8)"] * 100, 1)}% (sekitar 1 dari 6) untuk memasukkan minimal 8 dari 10 lemparan. Dua pertiga waktu ia memasukkan 5 sampai 7.`,
  { x: 0.5, y: 4.25, w: 9, h: 0.7, fontSize: 15 });
s.addNotes(`Nilai teori dihitung dengan rumus Binomial; nilai data adalah frekuensi relatif ${H.k_blok} blok. Keduanya dekat.`);

// ================================================================ 9. Contoh manual
s = slide("ISI", "d. Peluang Peristiwa");
s.addText("Contoh perhitungan manual", { placeholder: "title" });
card(s, 0.5, 1.25, 4.4, 2.5, "manual-1");
tb(s, "Tepat 6 masuk", { x: 0.8, y: 1.4, w: 3.8, h: 0.35, fontSize: 17, bold: true, color: SC.accent1 });
rumus(s, "s9_a1", 0.8, 1.9, `P(X = 6) = C(10, 6) (${FR})^6 (${FQ})^4`);
rumus(s, "s9_a2", 0.8, 2.6, `≈ 210 × ${f(Math.pow(p, 6), 6)} × ${f(Math.pow(q, 4), 6)}`);
rumus(s, "s9_a3", 0.8, 3.05, `≈ ${f(PT["P(X=6)"])}`);
card(s, 5.1, 1.25, 4.4, 2.5, "manual-2");
tb(s, "Minimal 8 masuk", { x: 5.4, y: 1.4, w: 3.8, h: 0.35, fontSize: 17, bold: true, color: SC.accent1 });
rumus(s, "s9_b1", 5.4, 1.85, "P(X ≥ 8) = jumlah P(X = x) untuk x = 8 sampai 10");
rumus(s, "s9_b2", 5.4, 2.6, `≈ ${f(T[8].pmf)} + ${f(T[9].pmf)} + ${f(T[10].pmf)}`);
rumus(s, "s9_b3", 5.4, 3.05, `≈ ${f(PT["P(X>=8)"])}`);
tb(s, "dijumlahkan dari nilai eksak, baru dibulatkan", { x: 5.4, y: 3.42, w: 3.8, h: 0.25, fontSize: 11, color: SC.text2 });
tb(s, [
  { text: "Dengan cara yang sama: ", options: { bold: true } },
  { text: `P(X ≤ 4) = P(X = 0) + … + P(X = 4) ≈ ${f(PT["P(X<=4)"])}   ·   P(5 ≤ X ≤ 7) = F(7) − F(4) ≈ ${f(PT["P(5<=X<=7)"])}` },
], { x: 0.5, y: 4.0, w: 9, h: 0.8, fontSize: 14 });
s.addNotes(`Dengan cara sama: P(X ≤ 4) = ${f(PT["P(X<=4)"])} dan P(5 ≤ X ≤ 7) = F(7) − F(4) = ${f(PT["P(5<=X<=7)"])}. Semua dicocokkan dengan scipy.stats.binom di notebook.`);

// ================================================================ 10. Mean & variansi
s = slide("ISI", "e. Mean & Variansi");
s.addText("Rata-rata 6 dari 10 masuk, teori dan data sejalan", { placeholder: "title" });
card(s, 0.5, 1.25, 4.4, 2.6, "mean");
tb(s, "Mean  E(X) = np", { x: 0.8, y: 1.4, w: 3.8, h: 0.35, fontSize: 16, bold: true, color: SC.accent1 });
rumus(s, "s10_mean", 0.8, 1.78, `10 × ${FR}`);
stat(s, 0.8, 2.15, 1.8, f(H.mean_teori, 3), "teori", { size: 34 });
stat(s, 2.8, 2.15, 1.8, f(H.mean_emp, 3), `data (${H.k_blok} blok)`, { size: 34, color: SC.accent2 });
card(s, 5.1, 1.25, 4.4, 2.6, "variansi");
tb(s, "Variansi  Var(X) = np(1 − p)", { x: 5.4, y: 1.4, w: 3.8, h: 0.35, fontSize: 16, bold: true, color: SC.accent1 });
rumus(s, "s10_var", 5.4, 1.78, `10 × ${FR} × ${FQ}`);
stat(s, 5.4, 2.15, 1.8, f(H.var_teori, 3), "teori", { size: 34 });
stat(s, 7.4, 2.15, 1.8, f(H.var_emp, 3), "data (sampel)", { size: 34, color: SC.accent2 });
tb(s, `Simpangan baku σ = ${f(H.sd_teori, 2)} lemparan. Variansi data tidak lebih besar dari npq, jadi tidak ada tanda overdispersi.`, { x: 0.5, y: 4.1, w: 9, h: 0.6, fontSize: 15 });
s.addNotes("Mean dan variansi juga dicek lewat definisi E(X) = Σ x·P(x) dan E(X²) − [E(X)]²; hasilnya sama.");

// ================================================================ 11. Uji chi-square
s = slide("ISI", "Validasi Model");
s.addText("Uji chi-square: data cocok dengan Binomial", { placeholder: "title" });
s.addTable([
  [th("Kelas x"), th("Observasi"), th("Harapan")],
  ...C.kelas.map((k, i) => [k.replace("<=", "≤ ").replace(">=", "≥ "), String(C.obs[i]), f(C.exp[i], 2)]),
], tableOpts(0.5, 1.25, 4.2, [1.4, 1.4, 1.4]));
stat(s, 5.2, 1.2, 2.1, f(C.stat, 2), "statistik χ²");
stat(s, 7.4, 1.2, 2.1, f(C.p_value, 2), "p-value", { color: SC.accent2 });
card(s, 5.2, 3.0, 4.3, 1.6, "kesimpulan-chi");
rumus(s, "s11_chi", 5.45, 3.15, `χ² = ${f(C.stat, 2)} < χ² kritis (α = 0,05; db = ${C.dof}) = ${f(C.kritis_5pct, 2)}`);
tb(s, `H₀ tidak ditolak: banyak free throw masuk per 10 lemparan konsisten dengan Binomial(10; ${f(p)}).`, { x: 5.45, y: 3.6, w: 3.85, h: 0.9, fontSize: 14 });
s.addNotes(`Kelas ujung digabung agar frekuensi harapan minimal 5. Derajat bebas = 6 − 1 − 1 = ${C.dof} karena p diestimasi dari data.`);

// ================================================================ 12. Kasus n = 2
s = slide("ISI", "Validasi Model");
s.addText("Kasus nyata n = 2: setiap kali dilanggar", { placeholder: "title" });
s.addChart(pres.charts.BAR, [
  { name: "Teori Binomial(2; p)", labels: ["0 masuk", "1 masuk", "2 masuk"], values: TR.pmf.map((v) => +v.toFixed(3)) },
  { name: `Data (${TR.n_trip} kunjungan)`, labels: ["0 masuk", "1 masuk", "2 masuk"], values: TR.obs.map((o) => +(o / TR.n_trip).toFixed(3)) },
], { ...chartBase, x: 0.4, y: 1.1, w: 5.6, h: 3.9, barDir: "col", showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.000",
  valAxisMaxVal: 0.6, valAxisLabelFormatCode: "0.0", objectName: "grafik-trip" });
stat(s, 6.4, 1.3, 3.1, f(TR.mean_teori, 2), "poin rata-rata per 2 free throw");
rumus(s, "s12_ey", 6.4, 2.5, `E(Y) = 2p ≈ ${f(TR.mean_teori, 2)}`);
tb(s, `Data: ${f(TR.mean_emp, 2)} poin. Pemain rata-rata liga: 2 × ${f(H.liga_p, 3)} ≈ ${f(2 * H.liga_p, 2)} poin. Melanggar Howard “menghemat” ~${f(2 * H.liga_p - TR.mean_teori, 2)} poin per kunjungan.`,
  { x: 6.4, y: 2.95, w: 3.1, h: 1.6, fontSize: 14 });
s.addNotes(`Y = banyak masuk dalam satu kunjungan 2 lemparan, Y ~ Binomial(2; p). Var(Y) teori ${f(TR.var_teori)}, data ${f(TR.var_emp)}.`);

// ================================================================ 13. Uji asumsi
s = slide("ISI", "Validasi Model");
s.addText("Saling bebas: ya. p konstan: hanya pendekatan", { placeholder: "title" });
const uji = [
  ["Ke-1 vs ke-2 saling bebas?", "Uji χ² kontingensi 2×2", `χ² = ${f(TR.ind_chi2, 2)}`, `p-value = ${f(TR.ind_p_value, 3)}`, "H₀ tidak ditolak", false],
  ["Seluruh barisan acak?", `Uji runs, ${H.N_total} lemparan`, `z = ${f(RU.z, 2)}`, `p-value = ${f(RU.p_value, 3)}`, "H₀ tidak ditolak", false],
  ["Peluang ke-1 = ke-2?", "Uji McNemar", `χ² = ${f(TR.mcnemar, 2)}`, `p-value = ${f(TR.mcnemar_p, 3)}`, `H₀ ditolak: ${f(TR.p_ke1, 3)} vs ${f(TR.p_ke2, 3)}`, true],
];
uji.forEach(([judul, metode, stat1, pv, hasil, tolak], i) => {
  const x = 0.5 + i * 3.05;
  card(s, x, 1.2, 2.85, 2.85, `uji-${i}`);
  tb(s, judul, { x: x + 0.2, y: 1.35, w: 2.45, h: 0.35, fontSize: 16, bold: true });
  tb(s, metode, { x: x + 0.2, y: 1.72, w: 2.45, h: 0.3, fontSize: 12, color: SC.text2 });
  tb(s, stat1, { x: x + 0.2, y: 2.1, w: 2.45, h: 0.6, fontSize: 28, bold: true, color: tolak ? SC.accent1 : SC.accent2, valign: "middle" });
  tb(s, pv, { x: x + 0.2, y: 2.72, w: 2.45, h: 0.3, fontSize: 14 });
  tb(s, hasil, { x: x + 0.2, y: 3.2, w: 2.45, h: 0.6, fontSize: 14, bold: true, color: tolak ? SC.accent1 : SC.text1 });
});
tb(s, "Lemparan saling bebas. Lemparan ke-2 sedikit lebih sering masuk, tetapi selisihnya kecil, sehingga Binomial(10; p) tetap cocok (uji kecocokan slide 11).",
  { x: 0.5, y: 4.25, w: 9, h: 0.7, fontSize: 15 });
s.addNotes(`Tabel kontingensi: ke-1 masuk → ke-2 masuk ${TR.tabel_independensi[0][0]}, gagal ${TR.tabel_independensi[0][1]}; ke-1 gagal → ke-2 masuk ${TR.tabel_independensi[1][0]}, gagal ${TR.tabel_independensi[1][1]}. Uji kontingensi derajat bebas 1, nilai kritis ${f(TR.ind_kritis)}. Uji runs: R = ${RU.runs}, harapan ${f(RU.mean, 2)}. Sejalan dengan Gilovich, Vallone & Tversky (1985). Dengan p berbeda per lemparan, distribusinya Poisson-Binomial yang sangat dekat dengan Binomial karena selisih p kecil.`);

// ================================================================ 14. Demo
s = slide("PEMBATAS", "Demo");
s.addText("Demo di Google Colab", { placeholder: "title" });
s.addText("notebook/Demo_Binomial_FreeThrow.ipynb · Runtime → Run all", { placeholder: "body" });
s.addNotes("Urutan demo: 1) unduh dan baca dataset, 2) buang laga All-Star dan filter data Howard, 3) bentuk blok 10 lemparan, 4) hitung p, 5) tabel distribusi manual vs scipy, 6) empat peluang peristiwa, 7) mean dan variansi, 8) grafik, 9) uji chi-square, 10) kasus n = 2, uji independensi, uji runs, dan uji McNemar.");

// ================================================================ 15. Kesimpulan
s = slide("ISI", "Penutup");
s.addText("Kesimpulan", { placeholder: "title" });
const kes = [
  ["Model cocok", `X ∼ Binomial(10; ${f(p)}) diterima uji chi-square (p-value ${f(C.p_value, 2)}).`],
  ["Peluang", `P(X = 6) = ${f(PT["P(X=6)"])}, P(X ≥ 8) = ${f(PT["P(X>=8)"])}, P(X ≤ 4) = ${f(PT["P(X<=4)"])}, P(5 ≤ X ≤ 7) = ${f(PT["P(5<=X<=7)"])}.`],
  ["Mean & variansi", `E(X) = ${f(H.mean_teori)}, Var(X) = ${f(H.var_teori)}; data: ${f(H.mean_emp)} dan ${f(H.var_emp)}.`],
  ["Asumsi & makna", `Lemparan saling bebas; p konstan = pendekatan. Dua free throw Howard ≈ ${f(TR.mean_teori, 2)} poin.`],
];
kes.forEach(([t, d], i) => {
  const y = 1.2 + i * 0.95;
  badge(s, 0.5, y + 0.1, String(i + 1), `kes-${i}`);
  tb(s, t, { x: 1.15, y, w: 8.3, h: 0.35, fontSize: 17, bold: true });
  tb(s, d, { x: 1.15, y: y + 0.38, w: 8.3, h: 0.45, fontSize: 14, color: SC.text2 });
});
s.addNotes("Ringkas jawaban lima poin tugas.");

// ================================================================ 16. Terima kasih
s = slide("PEMBATAS", "Penutup");
s.addText("Terima kasih", { placeholder: "title" });
s.addText("Sesi tanya jawab", { placeholder: "body" });
s.addText([
  { text: "Referensi: Walpole dkk. (2012) Probability & Statistics for Engineers & Scientists; Ross (2019) A First Course in Probability; Montgomery & Runger (2014) Applied Statistics and Probability for Engineers; Gilovich, Vallone & Tversky (1985) Cognitive Psychology 17(3); Mantey, NBA Free Throws dataset, Kaggle." },
], { isTextBox: true, x: 0.8, y: 4.4, w: 8.4, h: 0.8, fontSize: 10, color: SC.background1, margin: 0, valign: "bottom" });

pres.writeFile({ fileName: OUT }).then(async () => {
  await applyTheme(OUT, THEME);
  console.log("Tersimpan:", OUT);
});
