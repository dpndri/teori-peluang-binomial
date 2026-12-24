// Builder kecil untuk rumus Word asli (Office Math Markup Language, OMML).
// Setiap fungsi mengembalikan potongan XML <m:...>; gabungkan dengan join("") atau template string.
const esc = (t) => String(t).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const FONT = '<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>';

// variabel/simbol (miring bila huruf)
const v = (t) => `<m:r>${FONT}<m:t xml:space="preserve">${esc(t)}</m:t></m:r>`;
// teks tegak: nama fungsi (Var), operator, bilangan bulat
// spasi biasa dibuang: Word mengatur jarak operator (=, +, −, ≈) secara otomatis
const o = (t) => `<m:r><m:rPr><m:sty m:val="p"/></m:rPr>${FONT}<m:t xml:space="preserve">${esc(String(t).replace(/ /g, ""))}</m:t></m:r>`;
// teks biasa tanpa aturan spasi matematis: kata-kata dan bilangan desimal berkoma (0,5961)
const tx = (t) => `<m:r><m:rPr><m:nor/></m:rPr>${FONT}<m:t xml:space="preserve">${esc(t)}</m:t></m:r>`;

const frac = (num, den) => `<m:f><m:num>${num}</m:num><m:den>${den}</m:den></m:f>`;
const sup = (base, e) => `<m:sSup><m:e>${base}</m:e><m:sup>${e}</m:sup></m:sSup>`;
const sub = (base, s) => `<m:sSub><m:e>${base}</m:e><m:sub>${s}</m:sub></m:sSub>`;
const subsup = (base, s, e) => `<m:sSubSup><m:e>${base}</m:e><m:sub>${s}</m:sub><m:sup>${e}</m:sup></m:sSubSup>`;
const paren = (body, l = "(", r = ")") =>
  `<m:d><m:dPr><m:begChr m:val="${esc(l)}"/><m:endChr m:val="${esc(r)}"/></m:dPr><m:e>${body}</m:e></m:d>`;
const binom = (n, k) => paren(`<m:f><m:fPr><m:type m:val="noBar"/></m:fPr><m:num>${n}</m:num><m:den>${k}</m:den></m:f>`);
const sum = (lo, hi, body) =>
  `<m:nary><m:naryPr><m:chr m:val="∑"/><m:limLoc m:val="undOvr"/>${lo ? "" : '<m:subHide m:val="1"/>'}${hi ? "" : '<m:supHide m:val="1"/>'}</m:naryPr>` +
  `<m:sub>${lo || ""}</m:sub><m:sup>${hi || ""}</m:sup><m:e>${body}</m:e></m:nary>`;
const sqrt = (body) => `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${body}</m:e></m:rad>`;
const hat = (body) => `<m:acc><m:accPr><m:chr m:val="̂"/></m:accPr><m:e>${body}</m:e></m:acc>`;
const bar = (body) => `<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>${body}</m:e></m:bar>`;
const sp = (n = 1) => tx(" ".repeat(n)); // jarak antarbagian rumus
const cat = (...xs) => xs.join("");

// Blok rumus dalam mode tampilan (display).
// num = "(2.1)": tabel tanpa garis 3 kolom (kosong | rumus rata tengah | nomor rata kanan), cara lazim di makalah/skripsi.
// num = null  : satu paragraf rata tengah.
const NOSP = '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>';
const RUN_TNR = '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr>';
function paragraph(math, num, contentWidth, keepNext = false) {
  // urutan anak w:pPr mengikuti skema: keepNext, keepLines, spacing
  const mathPara = (spacing, keep = '') => `<w:p><w:pPr>${keep}<w:keepLines/>${spacing}</w:pPr><m:oMathPara><m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr><m:oMath>${math}</m:oMath></m:oMathPara></w:p>`;
  if (!num) return keepNext ? mathPara('<w:spacing w:before="100" w:after="40"/>', '<w:keepNext/>') : mathPara('<w:spacing w:before="100" w:after="160"/>');
  const side = 1000, mid = contentWidth - 2 * side;
  const none = ["top", "left", "bottom", "right", "insideH", "insideV"].map((k) => `<w:${k} w:val="nil"/>`).join("");
  const cell = (w, inner) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>${inner}</w:tc>`;
  return `<w:tbl><w:tblPr><w:tblW w:w="${contentWidth}" w:type="dxa"/><w:jc w:val="center"/><w:tblBorders>${none}</w:tblBorders>` +
    `<w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="80" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="80" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>` +
    `<w:tblLook w:val="0000" w:firstRow="0" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="1" w:noVBand="1"/></w:tblPr>` +
    `<w:tblGrid><w:gridCol w:w="${side}"/><w:gridCol w:w="${mid}"/><w:gridCol w:w="${side}"/></w:tblGrid>` +
    `<w:tr><w:trPr><w:cantSplit/></w:trPr>` +
    cell(side, `<w:p><w:pPr>${NOSP}</w:pPr></w:p>`) +
    cell(mid, mathPara(NOSP)) +
    cell(side, `<w:p><w:pPr>${NOSP}<w:jc w:val="right"/></w:pPr><w:r>${RUN_TNR}<w:t>${esc(num)}</w:t></w:r></w:p>`) +
    `</w:tr></w:tbl>`;
}

module.exports = { v, o, tx, frac, sup, sub, subsup, paren, binom, sum, sqrt, hat, bar, sp, cat, paragraph };
