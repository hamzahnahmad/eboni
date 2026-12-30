/*!
 * EBONI — build_template.js : membuat template laporan analisis vegetasi (.docx) berplaceholder. v0.0 dev-07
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
// dev-07: --en membangun template berbahasa Inggris (penanda {{…}} sama; isi diisi EBONI dalam bahasa laporan yang dipilih).
const ARGS = process.argv.slice(2).filter(a => !/^--/.test(a)), EN = process.argv.includes('--en');
const APP = ARGS[0], OUT = ARGS[1], TPL_URL = ARGS[2];
if (!APP || !OUT) { console.error('Pakai: node build_template.js <EBONI_app> <output.docx> [url] [--en]'); process.exit(1); }
const X = (id, en) => EN ? en : id;
const LBL = { Tabel: X('Tabel', 'Table'), Gambar: X('Gambar', 'Figure'), Grafik: X('Grafik', 'Chart'), Peta: X('Peta', 'Map') };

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
const TABLE = (cap, ph) => [caption(LBL.Tabel, cap, true), BLOCK(ph)];
const CHART = (ph, label, cap) => [BLOCK(ph, true), caption(LBL[label] || label, cap)];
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
  C(X('LAPORAN', 'REPORT'), { run: { size: 26, color: '555555', characterSpacing: 60 }, spacing: { after: 120 } }),
  new D.Paragraph({ heading: D.HeadingLevel.TITLE, alignment: D.AlignmentType.CENTER, children: runs('{{judul_laporan}}') }),
  C('{{sub_judul}}', { run: { size: 26 }, spacing: { after: 600 } }),
  C(X('**Proyek:** {{nama_proyek}}', '**Project:** {{nama_proyek}}'), { spacing: { after: 80 } }),
  C(X('**Cakupan:** {{cakupan}}', '**Scope:** {{cakupan}}'), { spacing: { after: 80 } }),
  C(X('**Lokasi:** {{daftar_lokasi}}', '**Sites:** {{daftar_lokasi}}'), { spacing: { after: 1200 } }),
  C(X('Disusun oleh:', 'Prepared by:'), { run: { color: '555555' }, spacing: { after: 60 } }),
  C('**{{penyusun}}**', { spacing: { after: 60 } }),
  C('{{instansi}}', { spacing: { after: 600 } }),
  C('{{bulan_tahun}}', { run: { bold: true } }),
  C(X('Dihitung otomatis dengan EBONI {{versi_eboni}} dari data {{nama_file_data}}', 'Computed automatically with EBONI {{versi_eboni}} from {{nama_file_data}}'), { run: { size: 16, color: '777777' }, spacing: { before: 700, after: 160 } }),
  new D.Paragraph({ alignment: D.AlignmentType.CENTER, spacing: { before: 0, after: 0, line: 240 },
    children: [new D.ImageRun({ type: 'png', data: LOGO_PNG, transformation: { width: LOGO_W, height: LOGO_H },
      altText: { name: 'Logo EBONI', title: 'Logo EBONI', description: 'EBONI — Every Branch Of Nature, Indexed' } })] })
];

// ---------- RINGKASAN EKSEKUTIF & DAFTAR ----------
// dev-07: setiap teks ditulis X('Indonesia', 'English'); --en memilih teks Inggris. Penanda {{…}} sama di kedua bahasa.
const front = [
  H1u(X('Ringkasan Eksekutif', 'Executive Summary')),
  P(X('Laporan ini menyajikan hasil analisis vegetasi di {{cakupan}} berdasarkan {{jumlah_plot}} plot dengan desain {{bentuk_plot}}. Tercatat {{jumlah_individu}} individu hidup dari {{jumlah_spesies}} spesies dan {{jumlah_famili}} famili pada {{jumlah_stratum}} stratum ({{daftar_stratum}}).',
    'This report presents the results of the vegetation analysis in {{cakupan}}, based on {{jumlah_plot}} plots with a {{bentuk_plot}} design. A total of {{jumlah_individu}} living individuals from {{jumlah_spesies}} species and {{jumlah_famili}} families were recorded. Strata covered ({{jumlah_stratum}} in total): {{daftar_stratum}}.')),
  P(X('**Indeks Nilai Penting (INP).** Spesies dengan INP tertinggi adalah *{{inp_semai_sp1}}* pada tingkat semai ({{inp_semai_nilai1}}%), *{{inp_pancang_sp1}}* pada tingkat pancang ({{inp_pancang_nilai1}}%), *{{inp_tiang_sp1}}* pada tingkat tiang ({{inp_tiang_nilai1}}%), dan *{{inp_pohon_sp1}}* pada tingkat pohon ({{inp_pohon_nilai1}}%).',
    '**Importance Value Index (IVI).** The species with the highest IVI are *{{inp_semai_sp1}}* at the seedling level ({{inp_semai_nilai1}}%), *{{inp_pancang_sp1}}* at the sapling level ({{inp_pancang_nilai1}}%), *{{inp_tiang_sp1}}* at the pole level ({{inp_tiang_nilai1}}%), and *{{inp_pohon_sp1}}* at the tree level ({{inp_pohon_nilai1}}%).')),
  P(X("**Keanekaragaman Shannon-Wiener (H').** Nilai H' komunitas sebesar {{H_komunitas}} dan tergolong {{kategori_H_komunitas}}. Per tingkat pertumbuhan: semai {{H_semai}}, pancang {{H_pancang}}, tiang {{H_tiang}}, dan pohon {{H_pohon}}.",
    "**Shannon-Wiener diversity (H').** The community H' is {{H_komunitas}}, which is classified as {{kategori_H_komunitas}}. By growth level: seedlings {{H_semai}}, saplings {{H_pancang}}, poles {{H_tiang}}, and trees {{H_pohon}}.")),
  P(X('**Kemerataan Pielou (E).** Nilai E komunitas sebesar {{E_komunitas}} dan tergolong {{kategori_E_komunitas}}. Per tingkat pertumbuhan: semai {{E_semai}}, pancang {{E_pancang}}, tiang {{E_tiang}}, dan pohon {{E_pohon}}.',
    '**Pielou evenness (E).** The community E is {{E_komunitas}}, which is classified as {{kategori_E_komunitas}}. By growth level: seedlings {{E_semai}}, saplings {{E_pancang}}, poles {{E_tiang}}, and trees {{E_pohon}}.')),
  P(X('**Struktur tegakan.** Kerapatan individu ber-DBH sebesar {{nha_total}} ind/ha dengan luas bidang dasar {{lbds_total}} m²/ha. Kelas diameter {{kelas_dbh_dominan}} cm memiliki kerapatan terbesar ({{persen_kelas_dominan}}% dari N/ha), dan sebaran kelas diameternya {{pola_struktur}}.',
    '**Stand structure.** The density of individuals with a recorded DBH is {{nha_total}} ind/ha, with a basal area of {{lbds_total}} m²/ha. The {{kelas_dbh_dominan}} cm diameter class has the highest density ({{persen_kelas_dominan}}% of N/ha), and the diameter-class distribution {{pola_struktur}}.')),
  P(X('**Status konservasi.** Terdapat {{jml_terancam}} spesies terancam menurut IUCN Red List (CR {{jml_CR}}, EN {{jml_EN}}, VU {{jml_VU}}), {{jml_cites}} spesies yang masuk Apendiks CITES, dan {{jml_p106}} spesies yang dilindungi Permen LHK P.106/2018. Sumber status: {{sumber_status}}.',
    '**Conservation status.** There are {{jml_terancam}} threatened species on the IUCN Red List (CR {{jml_CR}}, EN {{jml_EN}}, VU {{jml_VU}}), {{jml_cites}} species listed in the CITES Appendices, and {{jml_p106}} species protected under Minister of Environment and Forestry Regulation P.106/2018. Status source: {{sumber_status}}.')),
  ...TABLE(X('Ringkasan hasil analisis vegetasi per tingkat pertumbuhan di {{cakupan}}', 'Summary of vegetation analysis results by growth level in {{cakupan}}'), '{{tabel:ringkasan_eksekutif}}'),
  H1u(X('Daftar Isi', 'Table of Contents'), { pageBreakBefore: true, spacing: LIST_SP }),
  new D.TableOfContents(X('Daftar Isi', 'Table of Contents'), { hyperlink: true, headingStyleRange: '1-3' }),
  H1u(X('Daftar Tabel', 'List of Tables'), { spacing: LIST_SP }),
  new D.TableOfContents(X('Daftar Tabel', 'List of Tables'), { hyperlink: true, captionLabelIncludingNumbers: LBL.Tabel }),
  H1u(X('Daftar Gambar', 'List of Figures'), { spacing: LIST_SP }),
  new D.TableOfContents(X('Daftar Gambar', 'List of Figures'), { hyperlink: true, captionLabelIncludingNumbers: LBL.Gambar }),
  H1u(X('Daftar Grafik', 'List of Charts'), { spacing: LIST_SP }),
  new D.TableOfContents(X('Daftar Grafik', 'List of Charts'), { hyperlink: true, captionLabelIncludingNumbers: LBL.Grafik }),
  H1u(X('Daftar Peta', 'List of Maps'), { spacing: LIST_SP }),
  new D.TableOfContents(X('Daftar Peta', 'List of Maps'), { hyperlink: true, captionLabelIncludingNumbers: LBL.Peta })
];

// ---------- ISI ----------
const body = [
  H1(X('Temuan Spesies dan Status Konservasinya', 'Species Findings and Conservation Status'), { pageBreakBefore: false }),
  P(X('Bab ini menyajikan jumlah spesies yang ditemukan, lokasi temuannya, serta status konservasinya menurut IUCN Red List, CITES, dan Peraturan Menteri LHK P.106/2018.',
    'This chapter presents the number of species recorded, where they were found, and their conservation status according to the IUCN Red List, CITES, and Minister of Environment and Forestry Regulation P.106/2018.')),
  H2(X('Jumlah Spesies yang Ditemukan', 'Number of Species Recorded')),
  ...TABLE(X('Jumlah spesies, famili, dan individu per tingkat pertumbuhan di {{cakupan}}', 'Number of species, families, and individuals by growth level in {{cakupan}}'), '{{tabel:jumlah_spesies}}'),
  P(X('Inventarisasi di {{cakupan}} mencatat {{jumlah_spesies}} spesies dari {{jumlah_famili}} famili dengan total {{jumlah_individu}} individu hidup pada {{jumlah_plot}} plot. Jumlah spesies per tingkat pertumbuhan adalah semai {{S_semai}}, pancang {{S_pancang}}, tiang {{S_tiang}}, dan pohon {{S_pohon}}. Famili dengan individu terbanyak adalah {{famili_dominan}} ({{famili_dominan_individu}} individu dari {{famili_dominan_spesies}} spesies).',
    'The inventory in {{cakupan}} recorded {{jumlah_spesies}} species from {{jumlah_famili}} families, totalling {{jumlah_individu}} living individuals in {{jumlah_plot}} plots. The number of species is {{S_semai}} at the seedling level, {{S_pancang}} at the sapling level, {{S_tiang}} at the pole level, and {{S_pohon}} at the tree level. The family with the most individuals is {{famili_dominan}} ({{famili_dominan_individu}} individuals from {{famili_dominan_spesies}} species).')),
  ...CHART('{{grafik:famili}}', 'Grafik', X('Sepuluh famili dengan jumlah individu terbanyak di {{cakupan}}', 'Ten families with the most individuals in {{cakupan}}')),
  ...CHART('{{gambar:dokumentasi}}', 'Gambar', X('Dokumentasi kegiatan inventarisasi vegetasi', 'Documentation of the vegetation inventory')),
  H2(X('Lokasi Temuan Spesies', 'Where Species Were Found')),
  ...TABLE(X('Jumlah spesies dan status konservasi per lokasi dan stratum', 'Number of species and conservation status by site and stratum'), '{{tabel:temuan}}'),
  P(X('Spesies ditemukan di {{jumlah_lokasi}} lokasi ({{daftar_lokasi}}) yang terbagi ke dalam {{jumlah_stratum}} stratum ({{daftar_stratum}}). Rincian jumlah spesies dan status konservasinya pada setiap lokasi dan stratum disajikan pada tabel di atas.',
    'Species were recorded at the following sites ({{jumlah_lokasi}} in total): {{daftar_lokasi}}. They cover the following strata ({{jumlah_stratum}} in total): {{daftar_stratum}}. The number of species and their conservation status for each site and stratum are given in the table above.')),
  ...CHART('{{peta:sebaran_plot}}', 'Peta', X('Sebaran plot inventarisasi vegetasi di {{cakupan}}', 'Distribution of vegetation inventory plots in {{cakupan}}')),
  H2(X('Status Konservasi menurut IUCN Red List', 'Conservation Status on the IUCN Red List')),
  ...TABLE(X('Spesies berstatus terancam dan hampir terancam menurut IUCN Red List di {{cakupan}}', 'Threatened and Near Threatened species on the IUCN Red List in {{cakupan}}'), '{{tabel:iucn}}'),
  P(X('Berdasarkan IUCN Red List, terdapat {{jml_terancam}} spesies berstatus terancam, yaitu {{jml_CR}} spesies Kritis (CR), {{jml_EN}} spesies Genting (EN), dan {{jml_VU}} spesies Rentan (VU), serta {{jml_NT}} spesies Hampir Terancam (NT). Daftar spesies terancam: {{daftar_terancam}}.',
    'According to the IUCN Red List, {{jml_terancam}} species are threatened: {{jml_CR}} Critically Endangered (CR), {{jml_EN}} Endangered (EN), and {{jml_VU}} Vulnerable (VU), plus {{jml_NT}} Near Threatened (NT) species. Threatened species: {{daftar_terancam}}.')),
  ...CHART('{{grafik:iucn}}', 'Grafik', X('Jumlah spesies per kategori IUCN Red List di {{cakupan}}', 'Number of species by IUCN Red List category in {{cakupan}}')),
  H2(X('Status Perdagangan menurut CITES', 'Trade Status under CITES')),
  ...TABLE(X('Spesies yang masuk Apendiks CITES di {{cakupan}}', 'Species listed in the CITES Appendices in {{cakupan}}'), '{{tabel:cites}}'),
  P(X('Sebanyak {{jml_cites}} spesies masuk Apendiks CITES, terdiri atas {{jml_cites_I}} spesies Apendiks I, {{jml_cites_II}} spesies Apendiks II, dan {{jml_cites_III}} spesies Apendiks III. Daftar spesies: {{daftar_cites}}.',
    'A total of {{jml_cites}} species are listed in the CITES Appendices: {{jml_cites_I}} in Appendix I, {{jml_cites_II}} in Appendix II, and {{jml_cites_III}} in Appendix III. Species: {{daftar_cites}}.')),
  H2(X('Status Perlindungan menurut Permen LHK P.106/2018', 'Protection Status under Regulation P.106/2018')),
  ...TABLE(X('Spesies dilindungi menurut Permen LHK P.106/2018 di {{cakupan}}', 'Species protected under Regulation P.106/2018 in {{cakupan}}'), '{{tabel:p106}}'),
  P(X('Sebanyak {{jml_p106}} spesies termasuk tumbuhan dilindungi menurut Peraturan Menteri LHK Nomor P.106/MENLHK/SETJEN/KUM.1/12/2018. Daftar spesies: {{daftar_p106}}.',
    'A total of {{jml_p106}} species are protected plants under Minister of Environment and Forestry Regulation No. P.106/MENLHK/SETJEN/KUM.1/12/2018. Species: {{daftar_p106}}.')),

  H1(X('Indeks Nilai Penting', 'Importance Value Index')),
  P(X('Indeks Nilai Penting (INP) menunjukkan peran suatu spesies dalam komunitas. Pada tingkat semai dan pancang, INP = KR + FR (maksimum 200%), sedangkan pada tingkat tiang dan pohon INP = KR + FR + DR (maksimum 300%). Desain plot yang dipakai: {{desain_plot}}.',
    'The Importance Value Index (IVI) expresses the ecological role of a species in the community. For seedlings and saplings, IVI = RD + RF (maximum 200%); for poles and trees, IVI = RD + RF + RDo (maximum 300%), where RD, RF and RDo are relative density, frequency and dominance. Plot design: {{desain_plot}}.'))
];
const LV_EN = { Semai: ['Seedling', 'seedling'], Pancang: ['Sapling', 'sapling'], Tiang: ['Pole', 'pole'], Pohon: ['Tree', 'tree'] };
LEVELS.forEach(([L, l]) => {
  const E1 = LV_EN[L][0], e1 = LV_EN[L][1];
  body.push(H2(X('Tingkat ' + L, E1 + ' Level')));
  body.push(...TABLE(X('Indeks Nilai Penting tingkat ' + l + ' di {{cakupan}}', 'Importance Value Index at the ' + e1 + ' level in {{cakupan}}'), '{{tabel:inp_' + l + '}}'));
  body.push(P(X('Tingkat ' + l + ' ({{kriteria_' + l + '}}) terdiri atas {{S_' + l + '}} spesies dan {{N_' + l + '}} individu. Spesies dengan INP tertinggi adalah *{{inp_' + l + '_sp1}}* ({{inp_' + l + '_nilai1}}%), diikuti *{{inp_' + l + '_sp2}}* ({{inp_' + l + '_nilai2}}%) dan *{{inp_' + l + '_sp3}}* ({{inp_' + l + '_nilai3}}%), dari INP maksimum {{inp_' + l + '_maks}}%.',
    'The ' + e1 + ' level ({{kriteria_' + l + '}}) comprises {{S_' + l + '}} species and {{N_' + l + '}} individuals. The species with the highest IVI is *{{inp_' + l + '_sp1}}* ({{inp_' + l + '_nilai1}}%), followed by *{{inp_' + l + '_sp2}}* ({{inp_' + l + '_nilai2}}%) and *{{inp_' + l + '_sp3}}* ({{inp_' + l + '_nilai3}}%), out of a maximum IVI of {{inp_' + l + '_maks}}%.')));
  body.push(...CHART('{{grafik:inp_' + l + '}}', 'Grafik', X('Sepuluh spesies dengan INP tertinggi tingkat ' + l + ' di {{cakupan}}', 'Ten species with the highest IVI at the ' + e1 + ' level in {{cakupan}}')));
});
body.push(
  H1(X('Indeks Keanekaragaman Shannon-Wiener', 'Shannon-Wiener Diversity Index')),
  ...TABLE(X("Indeks keanekaragaman Shannon-Wiener (H') per tingkat pertumbuhan di {{cakupan}}", "Shannon-Wiener diversity index (H') by growth level in {{cakupan}}"), '{{tabel:shannon}}'),
  P(X("Nilai H' komunitas di {{cakupan}} sebesar {{H_komunitas}} dan tergolong {{kategori_H_komunitas}}. Antar tingkat pertumbuhan, H' tertinggi terdapat pada tingkat {{H_tertinggi_tingkat}} ({{H_tertinggi_nilai}}) dan terendah pada tingkat {{H_terendah_tingkat}} ({{H_terendah_nilai}}). Antar lokasi/stratum, H' komunitas tertinggi terdapat di {{H_kelompok_tertinggi}} ({{H_kelompok_tertinggi_nilai}}) dan terendah di {{H_kelompok_terendah}} ({{H_kelompok_terendah_nilai}}). Nilai H' < 1 tergolong rendah, 1–3 sedang, dan > 3 tinggi.",
    "The community H' in {{cakupan}} is {{H_komunitas}}, which is classified as {{kategori_H_komunitas}}. Among growth levels, H' is highest at the {{H_tertinggi_tingkat}} level ({{H_tertinggi_nilai}}) and lowest at the {{H_terendah_tingkat}} level ({{H_terendah_nilai}}). Among sites/strata, the community H' is highest in {{H_kelompok_tertinggi}} ({{H_kelompok_tertinggi_nilai}}) and lowest in {{H_kelompok_terendah}} ({{H_kelompok_terendah_nilai}}). H' < 1 is classified as low, 1–3 as moderate, and > 3 as high.")),
  ...CHART('{{grafik:shannon}}', 'Grafik', X("Indeks Shannon-Wiener (H') per tingkat pertumbuhan di {{cakupan}}", "Shannon-Wiener index (H') by growth level in {{cakupan}}")),
  H1(X('Indeks Kemerataan Pielou', 'Pielou Evenness Index')),
  ...TABLE(X('Indeks kemerataan Pielou (E) per tingkat pertumbuhan di {{cakupan}}', 'Pielou evenness index (E) by growth level in {{cakupan}}'), '{{tabel:pielou}}'),
  P(X('Nilai E komunitas di {{cakupan}} sebesar {{E_komunitas}} dan tergolong {{kategori_E_komunitas}}. Antar tingkat pertumbuhan, E tertinggi terdapat pada tingkat {{E_tertinggi_tingkat}} ({{E_tertinggi_nilai}}) dan terendah pada tingkat {{E_terendah_tingkat}} ({{E_terendah_nilai}}). Antar lokasi/stratum, E komunitas tertinggi terdapat di {{E_kelompok_tertinggi}} ({{E_kelompok_tertinggi_nilai}}) dan terendah di {{E_kelompok_terendah}} ({{E_kelompok_terendah_nilai}}). Nilai E ≤ 0,3 tergolong rendah (komunitas tertekan), 0,3–0,6 sedang (labil), dan > 0,6 tinggi (stabil).',
    'The community E in {{cakupan}} is {{E_komunitas}}, which is classified as {{kategori_E_komunitas}}. Among growth levels, E is highest at the {{E_tertinggi_tingkat}} level ({{E_tertinggi_nilai}}) and lowest at the {{E_terendah_tingkat}} level ({{E_terendah_nilai}}). Among sites/strata, the community E is highest in {{E_kelompok_tertinggi}} ({{E_kelompok_tertinggi_nilai}}) and lowest in {{E_kelompok_terendah}} ({{E_kelompok_terendah_nilai}}). E ≤ 0.3 is classified as low (depressed community), 0.3–0.6 as moderate (unstable), and > 0.6 as high (stable).')),
  ...CHART('{{grafik:pielou}}', 'Grafik', X('Indeks kemerataan Pielou (E) per tingkat pertumbuhan di {{cakupan}}', 'Pielou evenness index (E) by growth level in {{cakupan}}')),
  H1u(X('Referensi', 'References'), { pageBreakBefore: true }),
  REF('BSN. 2011. *SNI 7724:2011 Pengukuran dan Penghitungan Cadangan Karbon: Pengukuran Lapangan untuk Penaksiran Cadangan Karbon Hutan (Ground Based Forest Carbon Accounting)*. Jakarta: Badan Standardisasi Nasional.'),
  REF('CITES. {{tahun}}. *Appendices I, II and III*. Geneva: CITES Secretariat. https://cites.org/eng/app/appendices.php'),
  REF('Curtis JT, McIntosh RP. 1951. An upland forest continuum in the prairie-forest border region of Wisconsin. *Ecology* 32(3): 476–496.'),
  REF('IUCN. 2012. *IUCN Red List Categories and Criteria: Version 3.1*. Second edition. Gland, Switzerland and Cambridge, UK: IUCN.'),
  REF('IUCN. {{tahun}}. *The IUCN Red List of Threatened Species*. https://www.iucnredlist.org'),
  REF(X('KLHK. 2018. Peraturan Menteri Lingkungan Hidup dan Kehutanan Nomor P.106/MENLHK/SETJEN/KUM.1/12/2018 tentang Perubahan Kedua atas Peraturan Menteri LHK Nomor P.20/MENLHK/SETJEN/KUM.1/6/2018 tentang Jenis Tumbuhan dan Satwa yang Dilindungi. Jakarta: Kementerian Lingkungan Hidup dan Kehutanan.',
    'KLHK [Ministry of Environment and Forestry]. 2018. Peraturan Menteri Lingkungan Hidup dan Kehutanan Nomor P.106/MENLHK/SETJEN/KUM.1/12/2018 [Regulation of the Minister of Environment and Forestry No. P.106/2018 on protected plant and animal species]. Jakarta: KLHK.')),
  REF('Magurran AE. 2004. *Measuring Biological Diversity*. Oxford: Blackwell Publishing.'),
  REF('Mueller-Dombois D, Ellenberg H. 1974. *Aims and Methods of Vegetation Ecology*. New York: John Wiley & Sons.'),
  REF('Pielou EC. 1966. The measurement of diversity in different types of biological collections. *Journal of Theoretical Biology* 13: 131–144.'),
  REF('Shannon CE, Weaver W. 1949. *The Mathematical Theory of Communication*. Urbana: University of Illinois Press.'),
  REF(X('Soerianegara I, Indrawan A. 2005. *Ekologi Hutan Indonesia*. Bogor: Laboratorium Ekologi Hutan, Fakultas Kehutanan IPB.',
    'Soerianegara I, Indrawan A. 2005. *Ekologi Hutan Indonesia* [Indonesian Forest Ecology]. Bogor: Laboratorium Ekologi Hutan, Fakultas Kehutanan IPB.'))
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
  creator: 'EBONI', title: X('Template Laporan Analisis Vegetasi (EBONI)', 'Vegetation Analysis Report Template (EBONI)'), description: X('Template laporan berplaceholder untuk diisi otomatis oleh EBONI', 'Placeholder report template filled automatically by EBONI'),
  features: { updateFields: true },
  numbering: { config: [{ reference: 'bab', levels: [
    { level: 0, format: D.LevelFormat.DECIMAL, text: '%1.', alignment: D.AlignmentType.LEFT, style: { paragraph: { indent: { left: 432, hanging: 432 } } } },
    { level: 1, format: D.LevelFormat.DECIMAL, text: '%1.%2.', alignment: D.AlignmentType.LEFT, style: { paragraph: { indent: { left: 576, hanging: 576 } } } },
    { level: 2, format: D.LevelFormat.DECIMAL, text: '%1.%2.%3.', alignment: D.AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 720 } } } }] }] },
  styles: {
    default: {
      document: { run: { font: FONT, size: BODY, language: { value: X('id-ID', 'en-US') } }, paragraph: { spacing: { after: 120, line: 300 }, alignment: D.AlignmentType.JUSTIFIED } },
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
  require('./sync_template.js').embed(out, APP, { file: path.basename(OUT), url: TPL_URL, lang: EN ? 'en' : 'id' });
  console.log('ok', OUT, Math.round(out.length / 1024) + ' KB; numId bab =', numId);
})().catch(e => { console.error(e); process.exit(1); });
