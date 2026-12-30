/*!
 * EBONI — build_template.js : membuat template laporan analisis vegetasi (.docx) berplaceholder. v0.0 dev-06
 *
 * Jalankan:  node build_template.js <folder EBONI_app> <file output .docx> [url template relatif dari index.html]
 * Butuh paket npm "docx" (9.x) dan "jszip" (lihat package.json di folder ini).
 * Hasilnya juga ditanam ke EBONI_app/assets/template_laporan.js lewat sync_template.js, agar tombol
 * "Laporan" bisa memakai template bawaan tanpa server (file://).
 *
 * Struktur (sesuai permintaan pengguna, dev-05):
 *   Cover → Ringkasan Eksekutif → Daftar Isi/Tabel/Gambar/Grafik/Peta (Heading 1, spasi 6 pt sebelum, 10 pt sesudah)
 *   → 1 Temuan Spesies & Status Konservasi (H2: jumlah, lokasi temuan, IUCN, CITES, P.106/2018)
 *   → 2 INP (H2 per tingkat) → 3 Shannon-Wiener → 4 Pielou → Referensi
 *   Setiap pembahasan: tabel → narasi → grafik/peta.
 */
const fs = require('fs'), path = require('path'), crypto = require('crypto');
const D = require('docx'), JSZip = require('jszip');
const APP = process.argv[2], OUT = process.argv[3], TPL_URL = process.argv[4];
if (!APP || !OUT) { console.error('Pakai: node build_template.js <EBONI_app> <output.docx>'); process.exit(1); }

// dev-05 rev: font laporan Courier Prime (SIL OFL). Bila font belum terpasang, Word memakai pengganti "Courier New" (altName di fontTable).
const FONT = 'Courier Prime', FONT_ALT = 'Courier New', BODY = 22, EVG = '05472A';
const LEVELS = [['Semai', 'semai'], ['Pancang', 'pancang'], ['Tiang', 'tiang'], ['Pohon', 'pohon']];

// ---------- teks mini-markup: *miring*  **tebal** ----------
function runs(s, base) {
  base = base || {};
  return String(s).split(/(\*\*[^*]+\*\*|\*[^*]+\*)/).filter(Boolean).map(function (t) {
    if (/^\*\*[^*]+\*\*$/.test(t)) return new D.TextRun(Object.assign({}, base, { text: t.slice(2, -2), bold: true }));
    if (/^\*[^*]+\*$/.test(t)) return new D.TextRun(Object.assign({}, base, { text: t.slice(1, -1), italics: true }));
    return new D.TextRun(Object.assign({}, base, { text: t }));
  });
}
const P = (s, o) => new D.Paragraph(Object.assign({ children: runs(s, (o && o.run) || {}) }, o || {}, { run: undefined }));
const H1 = (s, o) => new D.Paragraph(Object.assign({ heading: D.HeadingLevel.HEADING_1, children: runs(s), numbering: { reference: 'bab', level: 0 }, pageBreakBefore: true }, o || {}));
const H1u = (s, o) => new D.Paragraph(Object.assign({ heading: D.HeadingLevel.HEADING_1, children: runs(s) }, o || {})); // tanpa nomor
const H2 = s => new D.Paragraph({ heading: D.HeadingLevel.HEADING_2, children: runs(s), numbering: { reference: 'bab', level: 1 } });
// Penanda blok: diberi warna & latar supaya mudah terlihat di template; paragrafnya diganti utuh saat diisi.
const BLOCK = (ph, center) => new D.Paragraph({ alignment: center ? D.AlignmentType.CENTER : D.AlignmentType.LEFT, keepNext: !!center,
  shading: { type: D.ShadingType.CLEAR, color: 'auto', fill: 'E8F3EC' }, spacing: { before: 60, after: 60 },
  children: [new D.TextRun({ text: ph, bold: true, color: EVG, font: FONT })] });
function caption(label, text, above) {
  return new D.Paragraph({ style: 'Caption', keepNext: !!above, alignment: D.AlignmentType.CENTER,
    children: [new D.TextRun({ text: label + ' ', bold: true }), new D.SequentialIdentifier(label), new D.TextRun({ text: '. ', bold: true })].concat(runs(text)) });
}
const TABLE = (cap, ph) => [caption('Tabel', cap, true), BLOCK(ph)];
const CHART = (ph, label, cap) => [BLOCK(ph, true), caption(label, cap)];
const REF = s => new D.Paragraph({ children: runs(s), alignment: D.AlignmentType.LEFT, indent: { left: 567, hanging: 567 }, spacing: { after: 120 } });
const LIST_SP = { before: 120, after: 200 }; // 6 pt sebelum, 10 pt sesudah (permintaan pengguna)

// ---------- LOGO (dev-05 rev 2) ----------
// Logo horizontal di cover; ikon di footer mulai halaman romawi. Diambil dari EBONI_app/assets.
const ASSET = f => fs.readFileSync(path.join(APP, 'assets', f));
const LOGO_PNG = ASSET('eboni_logo_horizontal_1640.png'), ICON_PNG = ASSET('eboni_icon_256.png'); // 1640×512 dan 256×256 px
const LOGO_W = 416, LOGO_H = Math.round(LOGO_W * 512 / 1640); // ≈ 11 × 3,4 cm (px pada 96 dpi)
const ICON_PX = 40; // ≈ 1,06 cm

// ---------- COVER ----------
const C = (s, o) => P(s, Object.assign({ alignment: D.AlignmentType.CENTER }, o || {}));
const cover = [
  C('', { spacing: { before: 1500 } }),
  C('LAPORAN', { run: { size: 26, color: '555555', characterSpacing: 60 }, spacing: { after: 120 } }),
  new D.Paragraph({ heading: D.HeadingLevel.TITLE, alignment: D.AlignmentType.CENTER, children: runs('{{judul_laporan}}') }),
  C('{{sub_judul}}', { run: { size: 26 }, spacing: { after: 600 } }),
  C('**Proyek:** {{nama_proyek}}', { spacing: { after: 80 } }),
  C('**Cakupan:** {{cakupan}}', { spacing: { after: 80 } }),
  C('**Lokasi:** {{daftar_lokasi}}', { spacing: { after: 1200 } }),
  C('Disusun oleh:', { run: { color: '555555' }, spacing: { after: 60 } }),
  C('**{{penyusun}}**', { spacing: { after: 60 } }),
  C('{{instansi}}', { spacing: { after: 600 } }),
  C('{{bulan_tahun}}', { run: { bold: true } }),
  C('Dihitung otomatis dengan EBONI {{versi_eboni}} dari data {{nama_file_data}}', { run: { size: 16, color: '777777' }, spacing: { before: 700, after: 160 } }),
  new D.Paragraph({ alignment: D.AlignmentType.CENTER, spacing: { before: 0, after: 0, line: 240 },
    children: [new D.ImageRun({ type: 'png', data: LOGO_PNG, transformation: { width: LOGO_W, height: LOGO_H },
      altText: { name: 'Logo EBONI', title: 'Logo EBONI', description: 'EBONI — Every Branch Of Nature, Indexed' } })] })
];

// ---------- RINGKASAN EKSEKUTIF & DAFTAR ----------
const front = [
  H1u('Ringkasan Eksekutif'),
  P('Laporan ini menyajikan hasil analisis vegetasi di {{cakupan}} berdasarkan {{jumlah_plot}} plot dengan desain {{bentuk_plot}}. Tercatat {{jumlah_individu}} individu hidup dari {{jumlah_spesies}} spesies dan {{jumlah_famili}} famili pada {{jumlah_stratum}} stratum ({{daftar_stratum}}).'),
  P('**Indeks Nilai Penting (INP).** Spesies dengan INP tertinggi adalah *{{inp_semai_sp1}}* pada tingkat semai ({{inp_semai_nilai1}}%), *{{inp_pancang_sp1}}* pada tingkat pancang ({{inp_pancang_nilai1}}%), *{{inp_tiang_sp1}}* pada tingkat tiang ({{inp_tiang_nilai1}}%), dan *{{inp_pohon_sp1}}* pada tingkat pohon ({{inp_pohon_nilai1}}%).'),
  P("**Keanekaragaman Shannon-Wiener (H').** Nilai H' komunitas sebesar {{H_komunitas}} dan tergolong {{kategori_H_komunitas}}. Per tingkat pertumbuhan: semai {{H_semai}}, pancang {{H_pancang}}, tiang {{H_tiang}}, dan pohon {{H_pohon}}."),
  P('**Kemerataan Pielou (E).** Nilai E komunitas sebesar {{E_komunitas}} dan tergolong {{kategori_E_komunitas}}. Per tingkat pertumbuhan: semai {{E_semai}}, pancang {{E_pancang}}, tiang {{E_tiang}}, dan pohon {{E_pohon}}.'),
  P('**Struktur tegakan.** Kerapatan individu ber-DBH sebesar {{nha_total}} ind/ha dengan luas bidang dasar {{lbds_total}} m²/ha. Kelas diameter {{kelas_dbh_dominan}} cm memiliki kerapatan terbesar ({{persen_kelas_dominan}}% dari N/ha), dan sebaran kelas diameternya {{pola_struktur}}.'),
  P('**Status konservasi.** Terdapat {{jml_terancam}} spesies terancam menurut IUCN Red List (CR {{jml_CR}}, EN {{jml_EN}}, VU {{jml_VU}}), {{jml_cites}} spesies yang masuk Apendiks CITES, dan {{jml_p106}} spesies yang dilindungi Permen LHK P.106/2018. Sumber status: {{sumber_status}}.'),
  ...TABLE('Ringkasan hasil analisis vegetasi per tingkat pertumbuhan di {{cakupan}}', '{{tabel:ringkasan_eksekutif}}'),
  H1u('Daftar Isi', { pageBreakBefore: true, spacing: LIST_SP }),
  new D.TableOfContents('Daftar Isi', { hyperlink: true, headingStyleRange: '1-3' }),
  H1u('Daftar Tabel', { spacing: LIST_SP }),
  new D.TableOfContents('Daftar Tabel', { hyperlink: true, captionLabelIncludingNumbers: 'Tabel' }),
  H1u('Daftar Gambar', { spacing: LIST_SP }),
  new D.TableOfContents('Daftar Gambar', { hyperlink: true, captionLabelIncludingNumbers: 'Gambar' }),
  H1u('Daftar Grafik', { spacing: LIST_SP }),
  new D.TableOfContents('Daftar Grafik', { hyperlink: true, captionLabelIncludingNumbers: 'Grafik' }),
  H1u('Daftar Peta', { spacing: LIST_SP }),
  new D.TableOfContents('Daftar Peta', { hyperlink: true, captionLabelIncludingNumbers: 'Peta' })
];

// ---------- ISI ----------
const body = [
  H1('Temuan Spesies dan Status Konservasinya', { pageBreakBefore: false }),
  P('Bab ini menyajikan jumlah spesies yang ditemukan, lokasi temuannya, serta status konservasinya menurut IUCN Red List, CITES, dan Peraturan Menteri LHK P.106/2018.'),
  H2('Jumlah Spesies yang Ditemukan'),
  ...TABLE('Jumlah spesies, famili, dan individu per tingkat pertumbuhan di {{cakupan}}', '{{tabel:jumlah_spesies}}'),
  P('Inventarisasi di {{cakupan}} mencatat {{jumlah_spesies}} spesies dari {{jumlah_famili}} famili dengan total {{jumlah_individu}} individu hidup pada {{jumlah_plot}} plot. Jumlah spesies per tingkat pertumbuhan adalah semai {{S_semai}}, pancang {{S_pancang}}, tiang {{S_tiang}}, dan pohon {{S_pohon}}. Famili dengan individu terbanyak adalah {{famili_dominan}} ({{famili_dominan_individu}} individu dari {{famili_dominan_spesies}} spesies).'),
  ...CHART('{{grafik:famili}}', 'Grafik', 'Sepuluh famili dengan jumlah individu terbanyak di {{cakupan}}'),
  ...CHART('{{gambar:dokumentasi}}', 'Gambar', 'Dokumentasi kegiatan inventarisasi vegetasi'),
  H2('Lokasi Temuan Spesies'),
  ...TABLE('Jumlah spesies dan status konservasi per lokasi dan stratum', '{{tabel:temuan}}'),
  P('Spesies ditemukan di {{jumlah_lokasi}} lokasi ({{daftar_lokasi}}) yang terbagi ke dalam {{jumlah_stratum}} stratum ({{daftar_stratum}}). Rincian jumlah spesies dan status konservasinya pada setiap lokasi dan stratum disajikan pada tabel di atas.'),
  ...CHART('{{peta:sebaran_plot}}', 'Peta', 'Sebaran plot inventarisasi vegetasi di {{cakupan}}'),
  H2('Status Konservasi menurut IUCN Red List'),
  ...TABLE('Spesies berstatus terancam dan hampir terancam menurut IUCN Red List di {{cakupan}}', '{{tabel:iucn}}'),
  P('Berdasarkan IUCN Red List, terdapat {{jml_terancam}} spesies berstatus terancam, yaitu {{jml_CR}} spesies Kritis (CR), {{jml_EN}} spesies Genting (EN), dan {{jml_VU}} spesies Rentan (VU), serta {{jml_NT}} spesies Hampir Terancam (NT). Daftar spesies terancam: {{daftar_terancam}}.'),
  ...CHART('{{grafik:iucn}}', 'Grafik', 'Jumlah spesies per kategori IUCN Red List di {{cakupan}}'),
  H2('Status Perdagangan menurut CITES'),
  ...TABLE('Spesies yang masuk Apendiks CITES di {{cakupan}}', '{{tabel:cites}}'),
  P('Sebanyak {{jml_cites}} spesies masuk Apendiks CITES, terdiri atas {{jml_cites_I}} spesies Apendiks I, {{jml_cites_II}} spesies Apendiks II, dan {{jml_cites_III}} spesies Apendiks III. Daftar spesies: {{daftar_cites}}.'),
  H2('Status Perlindungan menurut Permen LHK P.106/2018'),
  ...TABLE('Spesies dilindungi menurut Permen LHK P.106/2018 di {{cakupan}}', '{{tabel:p106}}'),
  P('Sebanyak {{jml_p106}} spesies termasuk tumbuhan dilindungi menurut Peraturan Menteri LHK Nomor P.106/MENLHK/SETJEN/KUM.1/12/2018. Daftar spesies: {{daftar_p106}}.'),

  H1('Indeks Nilai Penting'),
  P('Indeks Nilai Penting (INP) menunjukkan peran suatu spesies dalam komunitas. Pada tingkat semai dan pancang, INP = KR + FR (maksimum 200%), sedangkan pada tingkat tiang dan pohon INP = KR + FR + DR (maksimum 300%). Desain plot yang dipakai: {{desain_plot}}.')
];
LEVELS.forEach(([L, l]) => {
  body.push(H2('Tingkat ' + L));
  body.push(...TABLE('Indeks Nilai Penting tingkat ' + l + ' di {{cakupan}}', '{{tabel:inp_' + l + '}}'));
  body.push(P('Tingkat ' + l + ' ({{kriteria_' + l + '}}) terdiri atas {{S_' + l + '}} spesies dan {{N_' + l + '}} individu. Spesies dengan INP tertinggi adalah *{{inp_' + l + '_sp1}}* ({{inp_' + l + '_nilai1}}%), diikuti *{{inp_' + l + '_sp2}}* ({{inp_' + l + '_nilai2}}%) dan *{{inp_' + l + '_sp3}}* ({{inp_' + l + '_nilai3}}%), dari INP maksimum {{inp_' + l + '_maks}}%.'));
  body.push(...CHART('{{grafik:inp_' + l + '}}', 'Grafik', 'Sepuluh spesies dengan INP tertinggi tingkat ' + l + ' di {{cakupan}}'));
});
body.push(
  H1('Indeks Keanekaragaman Shannon-Wiener'),
  ...TABLE("Indeks keanekaragaman Shannon-Wiener (H') per tingkat pertumbuhan di {{cakupan}}", '{{tabel:shannon}}'),
  P("Nilai H' komunitas di {{cakupan}} sebesar {{H_komunitas}} dan tergolong {{kategori_H_komunitas}}. Antar tingkat pertumbuhan, H' tertinggi terdapat pada tingkat {{H_tertinggi_tingkat}} ({{H_tertinggi_nilai}}) dan terendah pada tingkat {{H_terendah_tingkat}} ({{H_terendah_nilai}}). Antar lokasi/stratum, H' komunitas tertinggi terdapat di {{H_kelompok_tertinggi}} ({{H_kelompok_tertinggi_nilai}}) dan terendah di {{H_kelompok_terendah}} ({{H_kelompok_terendah_nilai}}). Nilai H' < 1 tergolong rendah, 1–3 sedang, dan > 3 tinggi."),
  ...CHART('{{grafik:shannon}}', 'Grafik', "Indeks Shannon-Wiener (H') per tingkat pertumbuhan di {{cakupan}}"),
  H1('Indeks Kemerataan Pielou'),
  ...TABLE('Indeks kemerataan Pielou (E) per tingkat pertumbuhan di {{cakupan}}', '{{tabel:pielou}}'),
  P('Nilai E komunitas di {{cakupan}} sebesar {{E_komunitas}} dan tergolong {{kategori_E_komunitas}}. Antar tingkat pertumbuhan, E tertinggi terdapat pada tingkat {{E_tertinggi_tingkat}} ({{E_tertinggi_nilai}}) dan terendah pada tingkat {{E_terendah_tingkat}} ({{E_terendah_nilai}}). Antar lokasi/stratum, E komunitas tertinggi terdapat di {{E_kelompok_tertinggi}} ({{E_kelompok_tertinggi_nilai}}) dan terendah di {{E_kelompok_terendah}} ({{E_kelompok_terendah_nilai}}). Nilai E ≤ 0,3 tergolong rendah (komunitas tertekan), 0,3–0,6 sedang (labil), dan > 0,6 tinggi (stabil).'),
  ...CHART('{{grafik:pielou}}', 'Grafik', 'Indeks kemerataan Pielou (E) per tingkat pertumbuhan di {{cakupan}}'),
  H1u('Referensi', { pageBreakBefore: true }),
  REF('BSN. 2011. *SNI 7724:2011 Pengukuran dan Penghitungan Cadangan Karbon: Pengukuran Lapangan untuk Penaksiran Cadangan Karbon Hutan (Ground Based Forest Carbon Accounting)*. Jakarta: Badan Standardisasi Nasional.'),
  REF('CITES. {{tahun}}. *Appendices I, II and III*. Geneva: CITES Secretariat. https://cites.org/eng/app/appendices.php'),
  REF('Curtis JT, McIntosh RP. 1951. An upland forest continuum in the prairie-forest border region of Wisconsin. *Ecology* 32(3): 476–496.'),
  REF('IUCN. 2012. *IUCN Red List Categories and Criteria: Version 3.1*. Second edition. Gland, Switzerland and Cambridge, UK: IUCN.'),
  REF('IUCN. {{tahun}}. *The IUCN Red List of Threatened Species*. https://www.iucnredlist.org'),
  REF('KLHK. 2018. Peraturan Menteri Lingkungan Hidup dan Kehutanan Nomor P.106/MENLHK/SETJEN/KUM.1/12/2018 tentang Perubahan Kedua atas Peraturan Menteri LHK Nomor P.20/MENLHK/SETJEN/KUM.1/6/2018 tentang Jenis Tumbuhan dan Satwa yang Dilindungi. Jakarta: Kementerian Lingkungan Hidup dan Kehutanan.'),
  REF('Magurran AE. 2004. *Measuring Biological Diversity*. Oxford: Blackwell Publishing.'),
  REF('Mueller-Dombois D, Ellenberg H. 1974. *Aims and Methods of Vegetation Ecology*. New York: John Wiley & Sons.'),
  REF('Pielou EC. 1966. The measurement of diversity in different types of biological collections. *Journal of Theoretical Biology* 13: 131–144.'),
  REF('Shannon CE, Weaver W. 1949. *The Mathematical Theory of Communication*. Urbana: University of Illinois Press.'),
  REF('Soerianegara I, Indrawan A. 2005. *Ekologi Hutan Indonesia*. Bogor: Laboratorium Ekologi Hutan, Fakultas Kehutanan IPB.')
);

// ---------- header/footer ----------
const small = { size: 16, color: '777777', font: FONT };
// Footer mulai halaman romawi (rev 3): [ikon EBONI] |Page i — satu paragraf rata kanan, tanpa garis kotak.
// Jarak ikon–tulisan diatur oleh FOOT_GAP (twip); teks dinaikkan (w:position) agar sejajar tengah ikon.
const FOOT_GAP = 85, FOOT_RAISE = 22; // ±0,15 cm; 11 pt
function brandFooter() {
  const t = { size: 20, font: FONT, position: FOOT_RAISE };
  return new D.Footer({ children: [new D.Paragraph({ alignment: D.AlignmentType.RIGHT, spacing: { before: 0, after: 0, line: 240 }, children: [
    new D.ImageRun({ type: 'png', data: ICON_PNG, transformation: { width: ICON_PX, height: ICON_PX }, altText: { name: 'Ikon EBONI', title: 'Ikon EBONI', description: 'Ikon EBONI' } }),
    new D.TextRun(Object.assign({ text: ' ', characterSpacing: FOOT_GAP - 120 }, t)), // spasi Courier 10 pt = 120 twip; dikoreksi ke FOOT_GAP
    new D.TextRun(Object.assign({ text: '|Page ' }, t)), new D.TextRun(Object.assign({ children: [D.PageNumber.CURRENT] }, t))
  ] })] });
}
const bodyHeader = new D.Header({ children: [new D.Paragraph({ alignment: D.AlignmentType.RIGHT, border: { bottom: { style: D.BorderStyle.SINGLE, size: 4, color: 'BBBBBB', space: 4 } },
  children: [new D.TextRun(Object.assign({ text: '{{judul_laporan}} · {{cakupan}}' }, small))] })] });
const PAGE = { size: { width: 11906, height: 16838 }, margin: { top: 1701, bottom: 1418, left: 1701, right: 1418, header: 709, footer: 709 } };

const hs = (size, before, after, extra) => ({ run: Object.assign({ font: FONT, size: size, bold: true, color: '000000' }, extra || {}), paragraph: { spacing: { before: before, after: after }, keepNext: true, keepLines: true } });
const doc = new D.Document({
  creator: 'EBONI', title: 'Template Laporan Analisis Vegetasi (EBONI)', description: 'Template laporan berplaceholder untuk diisi otomatis oleh EBONI',
  features: { updateFields: true },
  numbering: { config: [{ reference: 'bab', levels: [
    { level: 0, format: D.LevelFormat.DECIMAL, text: '%1.', alignment: D.AlignmentType.LEFT, style: { paragraph: { indent: { left: 432, hanging: 432 } } } },
    { level: 1, format: D.LevelFormat.DECIMAL, text: '%1.%2.', alignment: D.AlignmentType.LEFT, style: { paragraph: { indent: { left: 576, hanging: 576 } } } },
    { level: 2, format: D.LevelFormat.DECIMAL, text: '%1.%2.%3.', alignment: D.AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 720 } } } }] }] },
  styles: {
    default: {
      document: { run: { font: FONT, size: BODY }, paragraph: { spacing: { after: 120, line: 300 }, alignment: D.AlignmentType.JUSTIFIED } },
      title: { run: { font: FONT, size: 44, bold: true, color: EVG }, paragraph: { spacing: { before: 0, after: 240 }, alignment: D.AlignmentType.CENTER } },
      heading1: hs(28, 360, 200), heading2: hs(24, 240, 120), heading3: hs(22, 200, 100, { italics: true })
    },
    paragraphStyles: [{ id: 'Caption', name: 'Caption', basedOn: 'Normal', next: 'Normal', quickFormat: true,
      run: { font: FONT, size: 20, color: '000000' }, paragraph: { spacing: { before: 120, after: 120, line: 240 }, alignment: D.AlignmentType.CENTER } }]
  },
  sections: [
    { properties: { page: PAGE, titlePage: false }, children: cover },
    { properties: { page: Object.assign({}, PAGE, { pageNumbers: { start: 1, formatType: D.NumberFormat.LOWER_ROMAN } }), type: D.SectionType.NEXT_PAGE }, footers: { default: brandFooter() }, children: front },
    { properties: { page: Object.assign({}, PAGE, { pageNumbers: { start: 1, formatType: D.NumberFormat.DECIMAL } }), type: D.SectionType.NEXT_PAGE }, headers: { default: bodyHeader },
      footers: { default: brandFooter() }, children: body }
  ]
});

// ---------- pasca-proses: kaitkan penomoran bab ke style Heading 1–3 ----------
function insertAfterLeading(pPrInner, leadingTags, xmlToInsert) {
  const re = new RegExp('^((?:<w:(?:' + leadingTags.join('|') + ')(?:\\s[^>]*)?/>)*)');
  const m = re.exec(pPrInner);
  return m[1] + xmlToInsert + pPrInner.slice(m[1].length);
}
const FONT_FILES = [['embedRegular', 'CourierPrime-Regular.ttf'], ['embedBold', 'CourierPrime-Bold.ttf'], ['embedItalic', 'CourierPrime-Italic.ttf'], ['embedBoldItalic', 'CourierPrime-BoldItalic.ttf']];
function embedFonts(zip) {
  const dir = path.join(__dirname, 'fonts');
  let xml = '', rels = '';
  FONT_FILES.forEach(([tag, file], i) => {
    const p = path.join(dir, file);
    if (!fs.existsSync(p)) { console.warn('Font tidak ditemukan, tidak ditanam:', p); return; }
    const ttf = fs.readFileSync(p);
    const hex = crypto.createHash('md5').update(ttf).digest('hex').toUpperCase(); // GUID stabil dari isi font
    const guid = hex.slice(0, 8) + '-' + hex.slice(8, 12) + '-' + hex.slice(12, 16) + '-' + hex.slice(16, 20) + '-' + hex.slice(20);
    const key = Buffer.from(hex, 'hex').reverse(), data = Buffer.from(ttf);
    for (let j = 0; j < 32; j++) data[j] ^= key[j % 16];
    const id = 'rIdEboniFont' + (i + 1);
    zip.file('word/fonts/eboni_font' + (i + 1) + '.odttf', data);
    rels += '<Relationship Id="' + id + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="fonts/eboni_font' + (i + 1) + '.odttf"/>';
    xml += '<w:' + tag + ' r:id="' + id + '" w:fontKey="{' + guid + '}"/>';
  });
  if (rels) zip.file('word/_rels/fontTable.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + rels + '</Relationships>');
  return xml;
}
(async function () {
  const buf = await D.Packer.toBuffer(doc);
  const zip = await JSZip.loadAsync(buf);
  let num = await zip.file('word/numbering.xml').async('string');
  let styles = await zip.file('word/styles.xml').async('string');
  let xml = await zip.file('word/document.xml').async('string');
  // abstractNum bab = yang memuat lvlText "%1.%2.%3."
  const abs = /<w:abstractNum\b[^>]*w:abstractNumId="(\d+)"[^>]*>(?:(?!<\/w:abstractNum>)[\s\S])*?%1\.%2\.%3\.[\s\S]*?<\/w:abstractNum>/.exec(num);
  if (!abs) throw new Error('abstractNum bab tidak ditemukan');
  const numId = new RegExp('<w:num w:numId="(\\d+)"[^>]*><w:abstractNumId w:val="' + abs[1] + '"/>').exec(num)[1];
  let absXml = abs[0];
  [0, 1, 2].forEach(i => {
    absXml = absXml.replace(new RegExp('(<w:lvl w:ilvl="' + i + '"[^>]*>[\\s\\S]*?<w:numFmt [^>]*/>)'), '$1<w:pStyle w:val="Heading' + (i + 1) + '"/>');
  });
  num = num.replace(abs[0], absXml);
  [1, 2, 3].forEach(i => {
    const re = new RegExp('(<w:style w:type="paragraph" w:styleId="Heading' + i + '">[\\s\\S]*?)(<w:pPr>([\\s\\S]*?)</w:pPr>|</w:style>)');
    styles = styles.replace(re, (all, head, tail, inner) => {
      const np = '<w:numPr>' + (i > 1 ? '<w:ilvl w:val="' + (i - 1) + '"/>' : '') + '<w:numId w:val="' + numId + '"/></w:numPr><w:outlineLvl w:val="' + (i - 1) + '"/>';
      if (inner == null) return head + '<w:pPr>' + np + '</w:pPr></w:style>';
      const ins = insertAfterLeading(inner, ['keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl'], '<w:numPr>' + (i > 1 ? '<w:ilvl w:val="' + (i - 1) + '"/>' : '') + '<w:numId w:val="' + numId + '"/></w:numPr>');
      return head + '<w:pPr>' + ins.replace(/<w:outlineLvl[^>]*\/>/, '') + '<w:outlineLvl w:val="' + (i - 1) + '"/></w:pPr>';
    });
  });
  // Heading tanpa numPr (Ringkasan Eksekutif, Daftar …, Referensi) -> numId 0 agar tidak ikut bernomor
  xml = xml.replace(/<w:p>(<w:pPr>)(<w:pStyle w:val="Heading[123]"\/>)((?:(?!<\/w:pPr>)[\s\S])*?)(<\/w:pPr>)/g, (all, a, ps, rest, z) => {
    if (/<w:numPr>/.test(rest)) return all;
    const ins = insertAfterLeading(rest, ['keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl'], '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/></w:numPr>');
    return '<w:p>' + a + ps + ins + z;
  });
  // fontTable: daftarkan Courier Prime dengan pengganti Courier New (lebar huruf sama, 600/1000 em)
  let ft = await zip.file('word/fontTable.xml').async('string');
  const fontEntry = '<w:font w:name="' + FONT + '"><w:altName w:val="' + FONT_ALT + '"/><w:panose1 w:val="02070309020205020404"/><w:charset w:val="00"/><w:family w:val="modern"/><w:pitch w:val="fixed"/></w:font>';
  ft = ft.replace(new RegExp('<w:font w:name="' + FONT + '"(?:/>|>[\\s\\S]*?</w:font>)', 'g'), '');
  // Tanam file font (tools/fonts/*.ttf, SIL OFL) agar pembaca tanpa Courier Prime tetap melihat font aslinya.
  // Format ECMA-376 §17.8.1: font disimpan sebagai .odttf; 32 byte pertama di-XOR dengan kunci GUID (byte dibalik).
  const embeds = embedFonts(zip);
  ft = ft.replace(/<w:fonts(\b[^>]*?)\s*\/>/, '<w:fonts$1></w:fonts>').replace('</w:fonts>', fontEntry.replace('</w:font>', embeds + '</w:font>') + '</w:fonts>');
  zip.file('word/fontTable.xml', ft);
  if (embeds) {
    let st = await zip.file('word/settings.xml').async('string');
    if (!/<w:embedTrueTypeFonts\b/.test(st)) st = /<w:displayBackgroundShape\/>/.test(st) ? st.replace('<w:displayBackgroundShape/>', '<w:displayBackgroundShape/><w:embedTrueTypeFonts/>') : st.replace(/(<w:settings\b[^>]*>)/, '$1<w:embedTrueTypeFonts/>');
    zip.file('word/settings.xml', st);
    let ct = await zip.file('[Content_Types].xml').async('string');
    if (!/<Default\b[^>]*\bExtension="odttf"/.test(ct)) ct = ct.replace('</Types>', '<Default Extension="odttf" ContentType="application/vnd.openxmlformats-officedocument.obfuscatedFont"/></Types>');
    zip.file('[Content_Types].xml', ct);
  }
  zip.file('word/numbering.xml', num); zip.file('word/styles.xml', styles); zip.file('word/document.xml', xml);
  Object.keys(zip.files).forEach(n => { if (zip.files[n].dir) delete zip.files[n]; }); // tanpa entri folder
  const out = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
  fs.mkdirSync(path.dirname(OUT), { recursive: true });
  fs.writeFileSync(OUT, out);
  require('./sync_template.js').embed(out, APP, { file: path.basename(OUT), url: TPL_URL });
  console.log('ok', OUT, Math.round(out.length / 1024) + ' KB; numId bab =', numId);
})().catch(e => { console.error(e); process.exit(1); });
