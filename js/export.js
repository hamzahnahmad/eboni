/*!
 * EBONI — export.js : ekspor XLSX yang dapat ditelusuri (traceable). v0.0 dev-07
 * Setiap angka analisis ditulis sebagai RUMUS Excel (COUNTIFS/SUMIFS/SUMPRODUCT/SUMSQ)
 * yang merujuk ke sheet raw_data & Parameter, plus nilai hasil (cache) dari aplikasi.
 * Ubah jari-jari plot / ambang DBH / ambang gabung di sheet Parameter -> seluruh workbook ikut terhitung ulang.
 * dev-02: kelompok per lokasi DAN per stratum, Sørensen + Morisita-Horn antar stratum, struktur tegakan N/ha.
 * dev-03: rekap temuan format laporan (Jumlah Spesies, CR, EN, VU, App I, App II, P.106/2018) + sheet Temuan_Lokasi.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./engine.js'), require('./narrative.js'));
  else root.EBONI_EXPORT = factory(root.EBONI_ENGINE, root.EBONI_NARRATIVE);
})(typeof self !== 'undefined' ? self : this, function (E, N) {
  'use strict';
  var APP = { name: 'EBONI', version: 'v0.0 dev-07', tagline: 'Every Branch Of Nature, Indexed' };
  var COL = { black: 'FF000000', teal: 'FF05472A', tealDark: 'FF05472A', tealSoft: 'FFEAF4EE', white: 'FFFFFFFF', input: 'FFFFF2CC', grey: 'FFF3F3F3', line: 'FFBFBFBF' };
  var HELP = N.HELP;
  // dev-07: bahasa workbook aktif (diset di awal build). Catatan sel judul kolom memakai N.helpText(key, HL).
  var HL = 'id';
  function helpOf(key) { return HL === 'en' ? N.helpText(key, 'en') : HELP[key]; }

  function L(n) { var s = ''; n++; while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; } // 0-based -> huruf
  function F(f, r) { return r === undefined || r === null || (typeof r === 'number' && !isFinite(r)) ? { formula: f } : { formula: f, result: r }; }
  function q(s) { return '"' + String(s).replace(/"/g, '""') + '"'; }
  function sheetRef(name) { return /^[A-Za-z0-9_]+$/.test(name) ? name : "'" + name.replace(/'/g, "''") + "'"; }

  var thin = { style: 'thin', color: { argb: COL.line } };
  var BORDER = { top: thin, left: thin, bottom: thin, right: thin };
  // helpKey: catatan sel (versi Excel dari tanda "?" di dashboard)
  function hdr(cell, helpKey) {
    cell.font = { bold: true, color: { argb: COL.white }, size: 10 };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COL.black } };
    cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
    cell.border = BORDER;
    if (helpKey && helpOf(helpKey)) cell.note = helpOf(helpKey);
  }
  function heads(ws, row, list, col0) { list.forEach(function (h, i) { var c = ws.getCell(row, (col0 || 1) + i); if (Array.isArray(h)) { c.value = h[0]; hdr(c, h[1]); } else { c.value = h; hdr(c); } }); }
  function titleRow(ws, ref, text, span) {
    ws.mergeCells(ref + ':' + span);
    var c = ws.getCell(ref); c.value = text;
    c.font = { bold: true, size: 14, color: { argb: COL.white } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COL.teal } };
    c.alignment = { vertical: 'middle' };
    ws.getRow(c.row).height = 24;
  }
  function section(ws, ref, text, span) {
    if (span) ws.mergeCells(ref + ':' + span);
    var c = ws.getCell(ref); c.value = text;
    c.font = { bold: true, size: 11, color: { argb: COL.tealDark } };
  }
  function note(ws, ref, text) { var c = ws.getCell(ref); c.value = text; c.font = { italic: true, size: 9, color: { argb: 'FF666666' } }; }
  function label(cell, text) { cell.value = text; cell.font = { bold: true, size: 10 }; cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COL.grey } }; cell.border = BORDER; }
  function val(cell, v, fmt) { cell.value = v; cell.border = BORDER; if (fmt) cell.numFmt = fmt; }
  function inputCell(cell, v, fmt) { val(cell, v, fmt); cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COL.input } }; cell.font = { bold: true, color: { argb: 'FF7F6000' } }; }

  // dev-07: literal kategori di rumus IF mengikuti bahasa workbook (tr = E.term dengan bahasa workbook)
  function catFns(tr) {
    var Q = function (s) { return q(tr(s)); };
    return {
      H: function (c) { return 'IF(' + c + '<1,' + Q('Rendah') + ',IF(' + c + '<=3,' + Q('Sedang') + ',' + Q('Tinggi') + '))'; },
      E: function (c) { return 'IF(' + c + '<=0.3,' + Q('Rendah (Tertekan)') + ',IF(' + c + '<=0.6,' + Q('Sedang (Labil)') + ',' + Q('Tinggi (Stabil)') + '))'; },
      D: function (c) { return 'IF(' + c + '<2.5,' + Q('Rendah') + ',IF(' + c + '<=4,' + Q('Sedang') + ',' + Q('Tinggi') + '))'; },
      IS: function (c) { return 'IF(' + c + '="","–",IF(' + c + '<25,' + Q('Sangat Rendah') + ',IF(' + c + '<50,' + Q('Rendah - Sedang') + ',IF(' + c + '<75,' + Q('Tinggi') + ',' + Q('Sangat Tinggi') + '))))'; }
    };
  }
  var DIM_LABELS = { id: { all: 'Semua', lokasi: 'Lokasi', stratum: 'Stratum' }, en: { all: 'All', lokasi: 'Site', stratum: 'Stratum' } };

  /**
   * @param ExcelJS  library ExcelJS
   * @param R        hasil EBONI_ENGINE.analyze/run
   * @param opt      { fileName, images: { key: {dataUrl,width,height} }, lang: 'id' | 'en' (bawaan = bahasa antarmuka I18N.lang) }
   * dev-07: dengan lang 'en' seluruh teks workbook (nama sheet, judul, catatan, kategori, literal rumus) berbahasa Inggris;
   * nilai turunan rumus (Hidup/Ya/Semai/Rendah/Mirip/…) dan nama stratum baku ikut diterjemahkan secara konsisten
   * sehingga semua COUNTIFS/IF tetap cocok. Nilai input mentah (lokasi, nama ilmiah, kolom CSV asli) tidak diubah.
   */
  function build(ExcelJS, R, opt) {
    opt = opt || {};
    var lang = (opt.lang || (E.I18N && E.I18N.lang)) === 'en' ? 'en' : 'id', EN = lang === 'en';
    HL = lang;
    var X = function (id, en) { return EN ? en : id; };
    var t = function (v) { return EN ? E.term(v, 'en') : v; };          // istilah/nilai tampilan
    var cvOf = function (g) { return g.group.dim === 'stratum' ? t(g.group.criteria) : g.group.criteria; }; // nilai kriteria (stratum baku diterjemahkan, sama dengan raw_data!D)
    var YES = X('Ya', 'Yes'), NO = X('Tidak', 'No');
    var CAT = catFns(t), CAT_H = CAT.H, CAT_E = CAT.E, CAT_D = CAT.D, CAT_IS = CAT.IS;
    var DIM_LABEL = DIM_LABELS[lang];
    var HELP = {}; Object.keys(N.HELP).forEach(function (k) { HELP[k] = helpOf(k); });
    // Nama sheet (dirujuk rumus lintas sheet)
    var SN = { sum: X('Ringkasan', 'Summary'), nar: X('Narasi', 'Narrative'), par: X('Parameter', 'Parameters'), ms: X('Matriks_Spesies', 'Species_Matrix'),
      mp: X('Matriks_Plot', 'Plot_Matrix'), k: X('Spesies_Konservasi', 'Species_Conservation'), tl: X('Temuan_Lokasi', 'Site_Findings'), st: X('Struktur_Famili', 'Structure_Families') };
    var PAR = SN.par + '!';
    var images = opt.images || {};
    var wb = new ExcelJS.Workbook();
    wb.creator = APP.name + ' ' + APP.version; wb.created = new Date();
    wb.calcProperties = { fullCalcOnLoad: true };
    var LEVELS = E.LEVELS, P = R.params, recs = R.records, n = recs.length, last = n + 1;
    function addImg(ws, key, tl, scale) {
      var img = images[key]; if (!img) return false;
      var id = wb.addImage({ base64: img.dataUrl, extension: 'png' });
      ws.addImage(id, { tl: tl, ext: { width: img.width * (scale || 0.75), height: img.height * (scale || 0.75) } });
      return true;
    }

    // ---------- Urutan sheet ----------
    var wsReadme = wb.addWorksheet('README', { properties: { tabColor: { argb: COL.teal } } });
    var wsSum = wb.addWorksheet(SN.sum, { properties: { tabColor: { argb: COL.teal } } });
    var wsNar = wb.addWorksheet(SN.nar, { properties: { tabColor: { argb: COL.teal } } });
    var wsPar = wb.addWorksheet(SN.par, { properties: { tabColor: { argb: 'FFFFC000' } } });
    var wsRaw = wb.addWorksheet('raw_data', { properties: { tabColor: { argb: COL.black } }, views: [{ state: 'frozen', ySplit: 1, xSplit: 3 }] });

    // ---------- Parameter ----------
    var SH = E.plotShape ? E.plotShape(P.plotShape, lang) : E.PLOT_SHAPES[P.plotShape], SHK = { circle: 'r', square: 's', area: 'Ain' }[P.plotShape];
    var SHF = { circle: function (c) { return 'PI()*' + c + '^2'; }, square: function (c) { return c + '^2'; }, area: function (c) { return c; } }[P.plotShape];
    titleRow(wsPar, 'A1', X('PARAMETER PLOT BERSARANG (' + SH.label.toUpperCase() + ') & AMBANG KLASIFIKASI — sel kuning dapat diubah',
      'NESTED PLOT PARAMETERS (' + SH.label.toUpperCase() + ') & CLASSIFICATION THRESHOLDS — yellow cells are editable'), 'I1');
    heads(wsPar, 3, [X('Tingkat Vegetasi', 'Growth Level'), X('Kriteria Klasifikasi', 'Classification Criteria'), [SH.sizeLabel + ' [' + SH.unit + ']', SHK],
      X('Luas 1 Plot [m²]', 'Area of 1 Plot [m²]'), X('Luas 1 Plot [ha]', 'Area of 1 Plot [ha]'), X('Rumus INP', 'IVI Formula'), X('Maks. INP', 'Max. IVI')]);
    var crit = EN ? {
      Semai: '0 < DBH < C11 cm (or blank DBH & height < C10 m)', Pancang: 'C11 ≤ DBH < C12 cm (or blank DBH & height ≥ C10 m)',
      Tiang: 'C12 cm ≤ DBH < C13 cm', Pohon: 'DBH ≥ C13 cm'
    } : {
      Semai: '0 < DBH < C11 cm (atau DBH kosong & tinggi < C10 m)', Pancang: 'C11 ≤ DBH < C12 cm (atau DBH kosong & tinggi ≥ C10 m)',
      Tiang: 'C12 cm ≤ DBH < C13 cm', Pohon: 'DBH ≥ C13 cm'
    };
    var PR = {}; // baris parameter per tingkat
    LEVELS.forEach(function (Lv, i) {
      var r = 4 + i; PR[Lv] = r;
      val(wsPar.getCell(r, 1), t(Lv)); wsPar.getCell(r, 1).font = { bold: true };
      val(wsPar.getCell(r, 2), crit[Lv]);
      inputCell(wsPar.getCell(r, 3), P.plotSize[Lv], '0.00');
      val(wsPar.getCell(r, 4), F(SHF('C' + r), E.plotArea(P, Lv)), '0.00');
      val(wsPar.getCell(r, 5), F('D' + r + '/10000', E.plotArea(P, Lv) / 10000), '0.000000');
      val(wsPar.getCell(r, 6), E.LEVEL_USES_DR[Lv] ? X('KR + FR + DR', 'RD + RF + RDo') : X('KR + FR', 'RD + RF'));
      val(wsPar.getCell(r, 7), E.LEVEL_USES_DR[Lv] ? '300%' : '200%');
    });
    note(wsPar, 'A8', EN
      ? 'Plot shape: ' + SH.name + ' · area of 1 plot = ' + SH.formula + (P.plotShape === 'area' ? ' (entered directly, e.g. rectangle l × w)' : '') + '. Change the yellow cells in column C for other sizes.'
      : 'Bentuk plot: ' + SH.name + ' · luas 1 plot = ' + SH.formula + (P.plotShape === 'area' ? ' (diisi langsung, mis. persegi panjang p × l)' : '') + '. Ubah sel kuning kolom C untuk ukuran lain.');
    section(wsPar, 'A9', X('Ambang klasifikasi tingkat pertumbuhan', 'Growth level classification thresholds'));
    label(wsPar.getCell('A10'), X('Tinggi batas semai (tanpa DBH) [m]', 'Seedling height limit (no DBH) [m]')); wsPar.mergeCells('A10:B10'); inputCell(wsPar.getCell('C10'), P.semaiMaxHeight, '0.00');
    label(wsPar.getCell('A11'), X('DBH minimum pancang [cm] (di bawahnya = semai)', 'Minimum sapling DBH [cm] (below = seedling)')); wsPar.mergeCells('A11:B11'); inputCell(wsPar.getCell('C11'), P.pancangMinDbh, '0.0');
    label(wsPar.getCell('A12'), X('DBH minimum tiang [cm]', 'Minimum pole DBH [cm]')); wsPar.mergeCells('A12:B12'); inputCell(wsPar.getCell('C12'), P.tiangMinDbh, '0.0');
    label(wsPar.getCell('A13'), X('DBH minimum pohon [cm]', 'Minimum tree DBH [cm]')); wsPar.mergeCells('A13:B13'); inputCell(wsPar.getCell('C13'), P.pohonMinDbh, '0.0');
    section(wsPar, 'E9', X('Ambang uji gabung antar lokasi (stratum sama)', 'Pooling test thresholds between sites (same stratum)'), 'G9');
    label(wsPar.getCell('E10'), X('IS Sørensen minimum [%]', 'Minimum Sørensen IS [%]')); wsPar.mergeCells('E10:F10'); inputCell(wsPar.getCell('G10'), R.pooling.IS, '0');
    label(wsPar.getCell('E11'), X('Morisita-Horn minimum (0–1)', 'Minimum Morisita-Horn (0–1)')); wsPar.mergeCells('E11:F11'); inputCell(wsPar.getCell('G11'), R.pooling.MH, '0.00');
    label(wsPar.getCell('E12'), X('Plot minimum per kelompok', 'Minimum plots per group')); wsPar.mergeCells('E12:F12'); inputCell(wsPar.getCell('G12'), R.pooling.minPlots, '0');
    section(wsPar, 'A14', X('Kelompok analisis (semua data · per lokasi · per stratum) & luas total sampel = Luas 1 plot × N_plot',
      'Analysis groups (all data · per site · per stratum) & total sample area = area of 1 plot × N_plot'));
    heads(wsPar, 15, EN
      ? ['Code', 'Group', 'COUNTIFS criterion', ['Number of Plots (N_plot)', 'plot'], 'Seedling Sample Area [ha]', 'Sapling Sample Area [ha]', 'Pole Sample Area [ha]', 'Tree Sample Area [ha]', 'Criterion column (raw_data)']
      : ['Kode', 'Kelompok', 'Kriteria COUNTIFS', ['Jumlah Plot (N_plot)', 'plot'], 'Luas Sampel Semai [ha]', 'Luas Sampel Pancang [ha]', 'Luas Sampel Tiang [ha]', 'Luas Sampel Pohon [ha]', 'Kolom kriteria (raw_data)']);
    var GR = {}; // baris parameter per kelompok
    var RAW = {
      lok: 'raw_data!$B$2:$B$' + last, plot: 'raw_data!$C$2:$C$' + last, str: 'raw_data!$D$2:$D$' + last, fam: 'raw_data!$E$2:$E$' + last, dbh: 'raw_data!$H$2:$H$' + last,
      status: 'raw_data!$K$2:$K$' + last, inc: 'raw_data!$L$2:$L$' + last, sp: 'raw_data!$M$2:$M$' + last, lvl: 'raw_data!$N$2:$N$' + last,
      lbds: 'raw_data!$O$2:$O$' + last, keyPlot: 'raw_data!$P$2:$P$' + last, fPlot: 'raw_data!$Q$2:$Q$' + last,
      fPlotSp: 'raw_data!$S$2:$S$' + last, fPlotLvl: 'raw_data!$U$2:$U$' + last
    };
    // Rentang kolom kriteria sesuai dimensi kelompok (lokasi -> kolom B, stratum -> kolom D; "Semua" memakai B dengan "*")
    function dimRange(g) { return g.group.dim === 'stratum' ? RAW.str : RAW.lok; }
    R.results.forEach(function (g, i) {
      var r = 16 + i; GR[g.group.code] = r;
      val(wsPar.getCell(r, 1), g.group.code); wsPar.getCell(r, 1).font = { bold: true };
      val(wsPar.getCell(r, 2), t(g.group.name));
      inputCell(wsPar.getCell(r, 3), cvOf(g));
      val(wsPar.getCell(r, 4), F('SUMIFS(' + RAW.fPlot + ',' + dimRange(g) + ',C' + r + ')', g.nPlot), '0');
      LEVELS.forEach(function (Lv, j) { val(wsPar.getCell(r, 5 + j), F('$E$' + PR[Lv] + '*D' + r, g.levels[Lv].area), '0.0000'); });
      val(wsPar.getCell(r, 9), g.group.dim === 'stratum' ? X('Stratum (kolom D)', 'Stratum (column D)') : (g.group.dim === 'lokasi' ? X('Lokasi (kolom B)', 'Site (column B)') : X('Semua ("*" pada kolom B)', 'All ("*" in column B)')));
    });
    var pn = 16 + R.results.length + 1;
    note(wsPar, 'A' + pn, X('Catatan: kriteria "*" = semua data (wildcard COUNTIFS). N_plot dihitung dari plot unik (termasuk plot tanpa individu hidup/"plot kosong"). Satu plot = satu stratum, sehingga N_plot per stratum = jumlah plot berstratum tsb.',
      'Note: criterion "*" = all data (COUNTIFS wildcard). N_plot counts unique plots (including plots without live individuals/"empty plots"). One plot = one stratum, so N_plot per stratum = number of plots in that stratum.'));
    note(wsPar, 'A' + (pn + 1), EN
      ? 'Standard strata: ' + E.STRATA.map(function (s) { return t(s.name); }).join(' · ') + '. Differing values in the CSV are standardised by the app (shown in English in raw_data column D); the original values are kept in raw_data column W.'
      : 'Stratum baku: ' + E.STRATA.map(function (s) { return s.name; }).join(' · ') + '. Nilai di CSV yang berbeda dibakukan aplikasi; nilai aslinya tersimpan di raw_data kolom W.');
    wsPar.columns = [{ width: 16 }, { width: 44 }, { width: 24 }, { width: 18 }, { width: 18 }, { width: 18 }, { width: 18 }, { width: 18 }, { width: 26 }];

    // ---------- raw_data ----------
    var rawHead = EN ? ['No', 'Site', 'Plot ID', 'Stratum (standard)', 'Family', 'Scientific Name', 'Local Name', 'dbh_cm', 'height_m', 'Status (input)',
      'Status_Data', 'Include_IVI', 'Species_Clean', 'Growth_Level', 'BA_m2', 'Key_Plot', 'Flag_Unique_Plot',
      'Key_Plot_Level_Sp', 'Flag_Unique_Plot_Sp', 'Key_Plot_Level', 'Flag_Unique_Plot_Level', 'CSV Row', 'Stratum (CSV input)', 'Land Cover (optional)']
      : ['No', 'Lokasi', 'Plot ID', 'Stratum (baku)', 'Famili', 'Nama Ilmiah', 'Nama Lokal', 'dbh_cm', 'height_m', 'Status (input)',
      'Status_Data', 'Include_INP', 'Species_Clean', 'Tingkat_Vegetasi', 'LBDS_m2', 'Key_Plot', 'Flag_Plot_Unik',
      'Key_Plot_Tingkat_Sp', 'Flag_Plot_Sp_Unik', 'Key_Plot_Tingkat', 'Flag_Plot_Tingkat_Unik', 'Baris CSV', 'Stratum (input CSV)', 'Tutupan Lahan (opsional)'];
    var ST_DEAD = t('Mati'), ST_EMPTY = t('Plot Kosong'), ST_ALIVE = t('Hidup');
    var LV = {}; LEVELS.forEach(function (Lv) { LV[Lv] = t(Lv); }); // nama tingkat di raw_data!N & semua kriteria tingkat
    rawHead.forEach(function (h, i) { var c = wsRaw.getCell(1, i + 1); c.value = h; hdr(c, i === 3 ? 'stratum' : null); if (i >= 10 && i <= 20) c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COL.tealDark } }; });
    wsRaw.getRow(1).height = 30;
    var seenPlot = {}, seenPlotSp = {}, seenPlotLvl = {};
    recs.forEach(function (r, i) {
      var x = i + 2, row = wsRaw.getRow(x);
      var nb = 'OR(TRIM(F' + x + ')="",TRIM(F' + x + ')="0",TRIM(F' + x + ')="-",UPPER(TRIM(F' + x + '))="NA",UPPER(TRIM(F' + x + '))="N/A",UPPER(TRIM(F' + x + '))="#N/A")';
      var dead = 'OR(ISNUMBER(SEARCH("mati",J' + x + ')),ISNUMBER(SEARCH("dead",J' + x + ')),ISNUMBER(SEARCH("mati",G' + x + ')),LEFT(LOWER(TRIM(F' + x + ')),4)="mati",LEFT(LOWER(TRIM(F' + x + ')),4)="dead",LEFT(LOWER(TRIM(F' + x + ')),10)="pohon mati",LEFT(LOWER(TRIM(F' + x + ')),11)="anakan mati")';
      var kPlot = (r.lokasi + '::' + r.plot_id).toLowerCase();
      var kPS = r.include ? kPlot + '::' + r.level.toLowerCase() + '::' + r.speciesKey : '';
      var kPL = r.include ? kPlot + '::' + r.level.toLowerCase() : '';
      var fP = seenPlot[kPlot] ? 0 : 1; seenPlot[kPlot] = 1;
      var fPS = kPS === '' ? 0 : (seenPlotSp[kPS] ? 0 : 1); if (kPS) seenPlotSp[kPS] = 1;
      var fPL = kPL === '' ? 0 : (seenPlotLvl[kPL] ? 0 : 1); if (kPL) seenPlotLvl[kPL] = 1;
      row.values = [
        i + 1, r.lokasi, r.plot_id, t(r.stratum), t(r.family), r.nama_ilmiah, r.nama_lokal,
        isFinite(r.dbh) ? r.dbh : (r.dbhRaw === '' ? null : r.dbhRaw),
        isFinite(r.height) ? r.height : (r.heightRaw === '' ? null : r.heightRaw),
        r.status,
        F('IF(' + dead + ',' + q(ST_DEAD) + ',IF(AND(' + nb + ',N(H' + x + ')<=0,N(I' + x + ')<=0),' + q(ST_EMPTY) + ',' + q(ST_ALIVE) + '))', t(r.statusData)),
        F('IF(K' + x + '=' + q(ST_ALIVE) + ',' + q(YES) + ',' + q(NO) + ')', r.include ? YES : NO),
        F('IF(' + nb + ',IF(TRIM(G' + x + ')="","Indet.","Indet. ("&TRIM(G' + x + ')&")"),TRIM(F' + x + '))', r.species),
        F('IF(L' + x + '<>' + q(YES) + ',"-",IF(N(H' + x + ')<=0,IF(N(I' + x + ')>=' + PAR + '$C$10,' + q(LV.Pancang) + ',' + q(LV.Semai) + '),IF(H' + x + '<' + PAR + '$C$11,' + q(LV.Semai) + ',IF(H' + x + '<' + PAR + '$C$12,' + q(LV.Pancang) + ',IF(H' + x + '<' + PAR + '$C$13,' + q(LV.Tiang) + ',' + q(LV.Pohon) + ')))))', LV[r.level] || r.level),
        F('IF(AND(L' + x + '=' + q(YES) + ',N(H' + x + ')>0),PI()*(N(H' + x + ')/100)^2/4,0)', r.lbds),
        F('B' + x + '&"::"&C' + x, r.lokasi + '::' + r.plot_id),
        F('IF(COUNTIF($P$2:P' + x + ',P' + x + ')=1,1,0)', fP),
        F('IF(L' + x + '=' + q(YES) + ',P' + x + '&"::"&N' + x + '&"::"&M' + x + ',"")', r.include ? r.lokasi + '::' + r.plot_id + '::' + LV[r.level] + '::' + r.species : ''),
        F('IF(R' + x + '="",0,IF(COUNTIF($R$2:R' + x + ',R' + x + ')=1,1,0))', fPS),
        F('IF(L' + x + '=' + q(YES) + ',P' + x + '&"::"&N' + x + ',"")', r.include ? r.lokasi + '::' + r.plot_id + '::' + LV[r.level] : ''),
        F('IF(T' + x + '="",0,IF(COUNTIF($T$2:T' + x + ',T' + x + ')=1,1,0))', fPL),
        r.line, r.stratumInput, r.tutupan_lahan
      ];
      row.getCell(15).numFmt = '0.000000';
      if (r.stratumInput !== r.stratum) row.getCell(4).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COL.tealSoft } };
      if (!r.include) row.eachCell(function (c) { c.font = { color: { argb: 'FF9C0006' } }; });
    });
    wsRaw.autoFilter = { from: 'A1', to: 'X' + last };
    [6, 20, 9, 20, 18, 28, 20, 9, 9, 12, 12, 11, 28, 14, 12, 26, 9, 40, 9, 32, 9, 9, 24, 26].forEach(function (w, i) { wsRaw.getColumn(i + 1).width = w; });

    // ---------- Sheet INP per kelompok × tingkat ----------
    var SHEET = {}; // SHEET[code][level] = { name, first, lastRow, tot, c }
    R.results.forEach(function (g) {
      SHEET[g.group.code] = {};
      var DR_ = dimRange(g);
      LEVELS.forEach(function (Lv) {
        var l = g.levels[Lv], imgKey = g.group.code + '_' + Lv, name = g.group.code + '_' + LV[Lv], ws = wb.addWorksheet(name, { views: [{ state: 'frozen', ySplit: 10 }] });
        var gr = GR[g.group.code], dr = l.useDR;
        var ctx = g.group.dim === 'stratum' ? 'stratum' : (g.strata.length > 1 ? g.strata.length + X(' stratum', ' strata') : t(g.strata[0]) || '');
        titleRow(ws, 'A1', EN ? LV[Lv].toUpperCase() + ' VEGETATION ANALYSIS — ' + t(g.group.name).toUpperCase() + ' (' + ctx + ')'
          : 'ANALISIS VEGETASI ' + Lv.toUpperCase() + ' — ' + g.group.name.toUpperCase() + ' (' + ctx + ')', dr ? 'R1' : 'O1');
        var rows = l.rows, first = 11, lastRow = first + Math.max(rows.length, 1) - 1, tot = lastRow + 1;
        var cE = dr ? { ni: 'E', pl: 'F', K: 'G', KR: 'H', F: 'I', FR: 'J', LB: 'K', D: 'L', DR: 'M', INP: 'N', RK: 'O', pi: 'P', ln: 'Q', hc: 'R' }
          : { ni: 'E', pl: 'F', K: 'G', KR: 'H', F: 'I', FR: 'J', INP: 'K', RK: 'L', pi: 'M', ln: 'N', hc: 'O' };
        var rng = function (c) { return '$' + c + '$' + first + ':$' + c + '$' + lastRow; };
        SHEET[g.group.code][Lv] = { name: name, first: first, lastRow: lastRow, tot: tot, c: cE };
        // Blok info
        label(ws.getCell('B3'), X('Kelompok', 'Group')); val(ws.getCell('C3'), F(PAR + 'B' + gr, t(g.group.name)));
        label(ws.getCell('B4'), EN ? { all: 'Criterion (all data)', lokasi: 'Site criterion', stratum: 'Stratum criterion' }[g.group.dim] : 'Kriteria ' + DIM_LABEL[g.group.dim]); val(ws.getCell('C4'), F(PAR + 'C' + gr, cvOf(g)));
        label(ws.getCell('B5'), X('Tingkat Vegetasi', 'Growth Level')); val(ws.getCell('C5'), LV[Lv]); ws.getCell('C5').font = { bold: true };
        label(ws.getCell('B6'), EN ? 'Plot ' + SH.sizeLabel.toLowerCase() + ' [' + SH.unit + ']' : SH.sizeLabel + ' plot [' + SH.unit + ']'); val(ws.getCell('C6'), F(PAR + 'C' + PR[Lv], l.size), '0.00');
        label(ws.getCell('B7'), X('Luas 1 plot [ha]', 'Area of 1 plot [ha]')); val(ws.getCell('C7'), F(PAR + 'E' + PR[Lv], l.plotHa), '0.000000');
        label(ws.getCell('B8'), X('Jumlah plot (N_plot)', 'Number of plots (N_plot)')); val(ws.getCell('C8'), F(PAR + 'D' + gr, g.nPlot), '0');
        label(ws.getCell('E3'), X('Total luas sampel [ha]', 'Total sample area [ha]')); val(ws.getCell('F3'), F('C7*C8', l.area), '0.0000');
        label(ws.getCell('E4'), X('Plot terisi (hidup)', 'Occupied plots (live)')); val(ws.getCell('F4'), F('SUMIFS(' + RAW.fPlotLvl + ',' + DR_ + ',$C$4,' + RAW.lvl + ',$C$5)', l.filledPlots), '0');
        label(ws.getCell('E5'), X('Kekayaan jenis (S)', 'Species richness (S)')); val(ws.getCell('F5'), rows.length ? F('COUNTIF(' + rng(cE.ni) + ',">0")', l.S) : 0, '0'); ws.getCell('E5').note = HELP.S;
        label(ws.getCell('E6'), X('Total individu hidup (N)', 'Total live individuals (N)')); val(ws.getCell('F6'), rows.length ? F(cE.ni + tot, l.N) : 0, '0'); ws.getCell('E6').note = HELP.N;
        label(ws.getCell('E7'), X('Kerapatan total [ind/ha]', 'Total density [ind/ha]')); val(ws.getCell('F7'), rows.length ? F(cE.K + tot, l.Ktot) : 0, '0.00');
        label(ws.getCell('E8'), X('Metode INP', 'IVI method')); val(ws.getCell('F8'), dr ? X('KR + FR + DR (maks. 300%)', 'RD + RF + RDo (max. 300%)') : X('KR + FR (maks. 200%)', 'RD + RF (max. 200%)'));
        label(ws.getCell('H3'), X("Indeks Keanekaragaman (H')", "Diversity index (H')")); val(ws.getCell('I3'), rows.length ? F(cE.hc + tot, l.H) : 0, '0.0000'); ws.getCell('H3').note = HELP.H;
        label(ws.getCell('H4'), X("Kategori H'", "H' category")); val(ws.getCell('I4'), F(CAT_H('I3'), t(l.Hcat)));
        label(ws.getCell('H5'), X('Kemerataan Pielou (E)', 'Pielou evenness (E)')); val(ws.getCell('I5'), F('IF(F5>1,I3/LN(F5),0)', l.E), '0.0000'); ws.getCell('H5').note = HELP.E;
        label(ws.getCell('H6'), X('Kategori E', 'E category')); val(ws.getCell('I6'), F(CAT_E('I5'), t(l.Ecat)));
        label(ws.getCell('H7'), X('Kekayaan Margalef (Dmg)', 'Margalef richness (Dmg)')); val(ws.getCell('I7'), F('IF(F6>1,(F5-1)/LN(F6),0)', l.Dmg), '0.0000'); ws.getCell('H7').note = HELP.Dmg;
        label(ws.getCell('H8'), X('Kategori Dmg', 'Dmg category')); val(ws.getCell('I8'), F(CAT_D('I7'), t(l.Dmgcat)));
        label(ws.getCell('K3'), X('Spesies dominan (INP #1)', 'Dominant species (IVI #1)')); val(ws.getCell('L3'), rows.length ? F('INDEX(' + rng('B') + ',MATCH(MAX(' + rng(cE.INP) + '),' + rng(cE.INP) + ',0))', l.dominant) : '-');
        label(ws.getCell('K4'), X('INP tertinggi [%]', 'Highest IVI [%]')); val(ws.getCell('L4'), rows.length ? F('MAX(' + rng(cE.INP) + ')', l.maxINP) : 0, '0.00');
        label(ws.getCell('K5'), X('Spesies INP < 5%', 'Species with IVI < 5%')); val(ws.getCell('L5'), rows.length ? F('COUNTIF(' + rng(cE.INP) + ',"<5")', l.lowINP) : 0, '0');
        label(ws.getCell('K6'), X('Dominansi total [m²/ha]', 'Total dominance [m²/ha]')); val(ws.getCell('L6'), dr && rows.length ? F(cE.D + tot, l.Dtot) : 'N/A', '0.0000');
        label(ws.getCell('K7'), X('Total LBDS [m²]', 'Total basal area [m²]')); val(ws.getCell('L7'), dr && rows.length ? F(cE.LB + tot, l.LBDStot) : 'N/A', '0.0000');
        // Header tabel (dengan catatan sel = tanda "?" di dashboard)
        var hd = EN
          ? (dr ? ['No', 'Scientific Name', 'Family', 'Local Name', ['Number of Individuals (ni)', 'ni'], ['Number of Plots Found', 'plotSp'], ['Density (D)\n[ind/ha]', 'K'], ['RD\n[%]', 'KR'], ['Frequency (F)', 'F'], ['RF\n[%]', 'FR'], ['Total BA\n[m²]', 'LBDS'], ['Dominance (Do)\n[m²/ha]', 'D'], ['RDo\n[%]', 'DR'], ['IVI\n[%]', 'INP'], 'Rank', ['pi = ni/N', 'pi'], 'ln(pi)', ["-pi·ln(pi)\n(H' component)", 'hcomp']]
            : ['No', 'Scientific Name', 'Family', 'Local Name', ['Number of Individuals (ni)', 'ni'], ['Number of Plots Found', 'plotSp'], ['Density (D)\n[ind/ha]', 'K'], ['RD\n[%]', 'KR'], ['Frequency (F)', 'F'], ['RF\n[%]', 'FR'], ['IVI\n[%]', 'INP'], 'Rank', ['pi = ni/N', 'pi'], 'ln(pi)', ["-pi·ln(pi)\n(H' component)", 'hcomp']])
          : (dr ? ['No', 'Nama Ilmiah', 'Famili', 'Nama Lokal', ['Jumlah Individu (ni)', 'ni'], ['Jumlah Plot Ditemukan', 'plotSp'], ['Kerapatan (K)\n[ind/ha]', 'K'], ['KR\n[%]', 'KR'], ['Frekuensi (F)', 'F'], ['FR\n[%]', 'FR'], ['Total LBDS\n[m²]', 'LBDS'], ['Dominansi (D)\n[m²/ha]', 'D'], ['DR\n[%]', 'DR'], ['INP\n[%]', 'INP'], 'Rank', ['pi = ni/N', 'pi'], 'ln(pi)', ["-pi·ln(pi)\n(komponen H')", 'hcomp']]
            : ['No', 'Nama Ilmiah', 'Famili', 'Nama Lokal', ['Jumlah Individu (ni)', 'ni'], ['Jumlah Plot Ditemukan', 'plotSp'], ['Kerapatan (K)\n[ind/ha]', 'K'], ['KR\n[%]', 'KR'], ['Frekuensi (F)', 'F'], ['FR\n[%]', 'FR'], ['INP\n[%]', 'INP'], 'Rank', ['pi = ni/N', 'pi'], 'ln(pi)', ["-pi·ln(pi)\n(komponen H')", 'hcomp']]);
        heads(ws, 10, hd);
        ws.getRow(10).height = 42;
        if (!rows.length) {
          ws.mergeCells('A11:' + (dr ? 'R' : 'O') + '11');
          ws.getCell('A11').value = EN ? 'No live ' + LV[Lv].toLowerCase() + ' individuals in this group.' : 'Tidak ada individu hidup tingkat ' + Lv.toLowerCase() + ' pada kelompok ini.';
          ws.getCell('A11').font = { italic: true, color: { argb: 'FF9C0006' } };
        }
        var crit4 = function (rr) { return DR_ + ',$C$4,' + RAW.sp + ',$B' + rr + ',' + RAW.lvl + ',$C$5,' + RAW.inc + ',' + q(YES); };
        rows.forEach(function (x, i) {
          var rr = first + i, row = ws.getRow(rr);
          row.getCell(1).value = i + 1;
          row.getCell(2).value = x.name; if (!/^Indet\./.test(x.name)) row.getCell(2).font = { italic: true };
          row.getCell(3).value = t(x.family); row.getCell(4).value = x.nama_lokal;
          ws.getCell(cE.ni + rr).value = F('COUNTIFS(' + crit4(rr) + ')', x.ni);
          ws.getCell(cE.pl + rr).value = F('SUMIFS(' + RAW.fPlotSp + ',' + crit4(rr) + ')', x.nPlotSp);
          ws.getCell(cE.K + rr).value = F('IF($F$3>0,' + cE.ni + rr + '/$F$3,0)', x.K);
          ws.getCell(cE.KR + rr).value = F('IF($' + cE.K + '$' + tot + '>0,' + cE.K + rr + '/$' + cE.K + '$' + tot + '*100,0)', x.KR);
          ws.getCell(cE.F + rr).value = F('IF($C$8>0,' + cE.pl + rr + '/$C$8,0)', x.F);
          ws.getCell(cE.FR + rr).value = F('IF($' + cE.F + '$' + tot + '>0,' + cE.F + rr + '/$' + cE.F + '$' + tot + '*100,0)', x.FR);
          if (dr) {
            ws.getCell(cE.LB + rr).value = F('SUMIFS(' + RAW.lbds + ',' + crit4(rr) + ')', x.lbds);
            ws.getCell(cE.D + rr).value = F('IF($F$3>0,' + cE.LB + rr + '/$F$3,0)', x.D);
            ws.getCell(cE.DR + rr).value = F('IF($' + cE.D + '$' + tot + '>0,' + cE.D + rr + '/$' + cE.D + '$' + tot + '*100,0)', x.DR);
            ws.getCell(cE.INP + rr).value = F(cE.KR + rr + '+' + cE.FR + rr + '+' + cE.DR + rr, x.INP);
          } else ws.getCell(cE.INP + rr).value = F(cE.KR + rr + '+' + cE.FR + rr, x.INP);
          ws.getCell(cE.RK + rr).value = F('RANK(' + cE.INP + rr + ',' + rng(cE.INP) + ')', x.rank);
          ws.getCell(cE.pi + rr).value = F('IF($' + cE.ni + '$' + tot + '>0,' + cE.ni + rr + '/$' + cE.ni + '$' + tot + ',0)', x.pi);
          ws.getCell(cE.ln + rr).value = F('IF(' + cE.pi + rr + '>0,LN(' + cE.pi + rr + '),0)', x.lnpi);
          ws.getCell(cE.hc + rr).value = F('IF(' + cE.pi + rr + '>0,-' + cE.pi + rr + '*' + cE.ln + rr + ',0)', x.hComp);
          row.eachCell({ includeEmpty: false }, function (c) { c.border = BORDER; });
          if (i < 3) ws.getCell(cE.INP + rr).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COL.tealSoft } };
        });
        // Baris total
        var tr = ws.getRow(tot);
        var spw = X(' spesies', ' species');
        tr.getCell(2).value = 'TOTAL'; tr.getCell(3).value = rows.length ? F('F5&' + q(spw), l.S + spw) : '0' + spw;
        var sumCols = dr ? ['ni', 'pl', 'K', 'KR', 'F', 'FR', 'LB', 'D', 'DR', 'INP', 'pi', 'hc'] : ['ni', 'pl', 'K', 'KR', 'F', 'FR', 'INP', 'pi', 'hc'];
        var totVals = { ni: l.N, pl: l.rows.reduce(function (a, x) { return a + x.nPlotSp; }, 0), K: l.Ktot, KR: l.S ? 100 : 0, F: l.Ftot, FR: l.S ? 100 : 0, LB: l.LBDStot, D: l.Dtot, DR: l.S ? 100 : 0, INP: l.rows.reduce(function (a, x) { return a + x.INP; }, 0), pi: l.S ? 1 : 0, hc: l.H };
        sumCols.forEach(function (k) { if (rows.length) ws.getCell(cE[k] + tot).value = F('SUM(' + cE[k] + first + ':' + cE[k] + lastRow + ')', totVals[k]); });
        tr.eachCell({ includeEmpty: true }, function (c, ci) { if (ci <= hd.length) { c.font = { bold: true }; c.border = { top: { style: 'medium' }, bottom: { style: 'medium' } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COL.tealSoft } }; } });
        for (var rr = first; rr <= tot; rr++) {
          [cE.K, cE.KR, cE.FR, cE.INP, cE.D, cE.DR].forEach(function (c) { if (c) ws.getCell(c + rr).numFmt = '0.00'; });
          [cE.F, cE.pi, cE.ln, cE.hc, cE.LB].forEach(function (c) { if (c) ws.getCell(c + rr).numFmt = '0.0000'; });
        }
        [5, 30, 18, 20, 14, 12, 24, 9, 11, 9, 24, 13, 9, 10, 7, 10, 10, 12].forEach(function (w, i) { ws.getColumn(i + 1).width = w; });
        var nr = tot + 2;
        section(ws, 'A' + nr, X('Narasi otomatis', 'Automatic narrative'), 'F' + nr);
        ws.mergeCells('A' + (nr + 1) + ':' + (dr ? 'R' : 'O') + (nr + 3));
        var nc = ws.getCell('A' + (nr + 1)); nc.value = N.plain(N.inp(g, Lv, lang)); nc.alignment = { wrapText: true, vertical: 'top' };
        addImg(ws, imgKey, { col: dr ? 19 : 16, row: 9 });
      });
    });

    // ---------- Matriks spesies (kolom = kelompok × tingkat, + sel stratum×lokasi untuk uji gabung) ----------
    var wsMS = wb.addWorksheet(SN.ms, { views: [{ state: 'frozen', ySplit: 4, xSplit: 2 }] });
    titleRow(wsMS, 'A1', X('MATRIKS JUMLAH INDIVIDU HIDUP PER SPESIES — dasar indeks komunitas, Sørensen & Morisita-Horn', 'MATRIX OF LIVE INDIVIDUALS PER SPECIES — basis for community indices, Sørensen & Morisita-Horn'), 'H1');
    var spList = R.speciesList, msFirst = 5, msLast = msFirst + spList.length - 1, msTot = msLast + 1;
    hdr(wsMS.getCell('A4')); wsMS.getCell('A4').value = X('Nama Ilmiah (Species_Clean)', 'Scientific Name (Species_Clean)');
    hdr(wsMS.getCell('B4')); wsMS.getCell('B4').value = X('Famili', 'Family');
    wsMS.getCell('A2').value = X('Kriteria lokasi (kolom B raw_data) →', 'Site criterion (raw_data column B) →'); wsMS.getCell('A3').value = X('Kriteria stratum (kolom D raw_data) →', 'Stratum criterion (raw_data column D) →');
    ['A2', 'A3'].forEach(function (a) { wsMS.getCell(a).font = { size: 8, color: { argb: 'FF888888' } }; });
    var MSCOLS = [];
    R.results.forEach(function (g) {
      var gr = GR[g.group.code];
      MSCOLS.push({ id: g.group.code, head: g.group.code, res: g,
        lok: g.group.dim === 'lokasi' ? F(PAR + 'C' + gr, cvOf(g)) : '*', str: g.group.dim === 'stratum' ? F(PAR + 'C' + gr, cvOf(g)) : '*',
        match: function (r) { return !g.group.field || r[g.group.field] === g.group.criteria; } });
    });
    function cellId(s, l) { return 'C|' + s + '|' + l; }
    R.withinStratum.forEach(function (w) {
      if (!w.pairs.length) return;
      var code = E.stratumInfo(w.stratum).code;
      w.cells.forEach(function (c) {
        MSCOLS.push({ id: cellId(w.stratum, c.lokasi), head: code + '@' + c.lokasi, res: c.res, lok: c.lokasi, str: t(w.stratum),
          match: function (r) { return r.stratum === w.stratum && r.lokasi === c.lokasi; } });
      });
    });
    var MS = {}, col = 2, KEYS = ['ALL_LEVELS'].concat(LEVELS);
    MSCOLS.forEach(function (m) {
      MS[m.id] = {};
      KEYS.forEach(function (k) {
        var c = L(col++); MS[m.id][k] = c;
        var h = wsMS.getCell(c + '4'); h.value = m.head + (k === 'ALL_LEVELS' ? X(' · Semua tingkat', ' · All levels') : ' · ' + LV[k]); hdr(h);
        if (k === 'ALL_LEVELS') h.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COL.tealDark } };
        wsMS.getCell(c + '2').value = m.lok; wsMS.getCell(c + '3').value = m.str;
        [c + '2', c + '3'].forEach(function (a) { wsMS.getCell(a).font = { size: 8, color: { argb: 'FF888888' } }; });
        wsMS.getColumn(c).width = 13;
      });
      var cnt = {};
      recs.forEach(function (r) {
        if (!r.include || !m.match(r)) return;
        var o = cnt[r.speciesKey] = cnt[r.speciesKey] || { ALL_LEVELS: 0, Semai: 0, Pancang: 0, Tiang: 0, Pohon: 0 };
        o.ALL_LEVELS++; o[r.level]++;
      });
      m.cnt = cnt;
    });
    spList.forEach(function (s, i) {
      var rr = msFirst + i;
      wsMS.getCell('A' + rr).value = s.name; if (!/^Indet\./.test(s.name)) wsMS.getCell('A' + rr).font = { italic: true };
      wsMS.getCell('B' + rr).value = t(s.family);
      MSCOLS.forEach(function (m) {
        var cnt = m.cnt[s.key] || { ALL_LEVELS: 0, Semai: 0, Pancang: 0, Tiang: 0, Pohon: 0 };
        KEYS.forEach(function (k) {
          var c = MS[m.id][k];
          var f = 'COUNTIFS(' + RAW.lok + ',' + c + '$2,' + RAW.str + ',' + c + '$3,' + RAW.sp + ',$A' + rr + ',' + RAW.inc + ',' + q(YES) + (k === 'ALL_LEVELS' ? '' : ',' + RAW.lvl + ',' + q(LV[k])) + ')';
          wsMS.getCell(c + rr).value = F(f, cnt[k]);
        });
      });
    });
    var msRows = [[X('S (spesies hadir)', 'S (species present)'), 'COUNTIF({r},">0")', 'S'], [X('N (individu)', 'N (individuals)'), 'SUM({r})', 'N'],
      ["H' Shannon-Wiener", '-SUMPRODUCT(({r}/MAX(1,SUM({r})))*LN(({r}+({r}=0))/MAX(1,SUM({r}))))', 'H'],
      ['E Pielou', 'IF({S}>1,{H}/LN({S}),0)', 'E'], ['Dmg Margalef', 'IF({N}>1,({S}-1)/LN({N}),0)', 'Dmg']];
    var MSR = { S: msTot, N: msTot + 1, H: msTot + 2, E: msTot + 3, D: msTot + 4 };
    msRows.forEach(function (def, j) {
      var rr = msTot + j; label(wsMS.getCell('A' + rr), def[0]); wsMS.mergeCells('A' + rr + ':B' + rr); wsMS.getCell('A' + rr).note = HELP[def[2]];
      MSCOLS.forEach(function (m) {
        KEYS.forEach(function (k) {
          var c = MS[m.id][k], r_ = c + '$' + msFirst + ':' + c + '$' + msLast;
          var f = def[1].replace(/\{r\}/g, r_).replace(/\{S\}/g, c + MSR.S).replace(/\{H\}/g, c + MSR.H).replace(/\{N\}/g, c + MSR.N);
          var o = k === 'ALL_LEVELS' ? m.res.overall : m.res.levels[k];
          var res = [o.S, o.N, o.H, o.E, o.Dmg][j];
          var cell = wsMS.getCell(c + rr); cell.value = spList.length ? F(f, res) : 0; cell.numFmt = j >= 2 ? '0.0000' : '0'; cell.font = { bold: true }; cell.border = BORDER;
        });
      });
    });
    wsMS.getColumn(1).width = 34; wsMS.getColumn(2).width = 18;

    // ---------- Sørensen & Morisita-Horn ----------
    var wsSo = wb.addWorksheet('Sorensen', { properties: { tabColor: { argb: COL.teal } }, views: [{ state: 'frozen', xSplit: 2 }] });
    titleRow(wsSo, 'A1', X('KESAMAAN KOMUNITAS: SØRENSEN (IS, kehadiran jenis) & MORISITA-HORN (MH, kelimpahan) — dasar keputusan pisah/gabung perhitungan INP',
      'COMMUNITY SIMILARITY: SØRENSEN (IS, species occurrence) & MORISITA-HORN (MH, abundance) — basis for the separate/pool decision for the IVI calculation'), 'V1');
    var MSX = SN.ms + '!';
    var spR = function (c) { return MSX + '$' + c + '$' + msFirst + ':$' + c + '$' + msLast; };
    var soHead = EN
      ? [['Group A', null], ['Group B', null], ['Plots A', 'plot'], ['Plots B', 'plot'], ['a (species in A)', 'a'], ['b (species in B)', 'b'], ['c (shared species)', 'c'], ['IS all levels [%]', 'IS'], ['IS category', null]]
      : [['Kelompok A', null], ['Kelompok B', null], ['Plot A', 'plot'], ['Plot B', 'plot'], ['a (spesies A)', 'a'], ['b (spesies B)', 'b'], ['c (spesies sama)', 'c'], ['IS semua tingkat [%]', 'IS'], ['Kategori IS', null]];
    LEVELS.forEach(function (Lv) { soHead.push(['IS ' + LV[Lv] + ' [%]', 'IS'], ['MH ' + LV[Lv], 'MH']); });
    if (EN) soHead.push(['Reference level', 'MHref'], ['Reference MH', 'MHref'], ['Similarity test', null], ['IVI decision', 'dec'], ['Decision basis', null]);
    else soHead.push(['Tingkat acuan', 'MHref'], ['MH acuan', 'MHref'], ['Uji kemiripan', null], ['Keputusan INP', 'dec'], ['Dasar keputusan', null]);
    var LVC = { Semai: ['J', 'K'], Pancang: ['L', 'M'], Tiang: ['N', 'O'], Pohon: ['P', 'Q'] };
    function soRow(rr, p, colsA, colsB, mode) {
      var ca = colsA.ALL_LEVELS, cb = colsB.ALL_LEVELS;
      wsSo.getCell('A' + rr).value = t(p.a); wsSo.getCell('B' + rr).value = t(p.b);
      wsSo.getCell('C' + rr).value = F('SUMIFS(' + RAW.fPlot + ',' + RAW.lok + ',' + MSX + '$' + ca + '$2,' + RAW.str + ',' + MSX + '$' + ca + '$3)', p.plotsA);
      wsSo.getCell('D' + rr).value = F('SUMIFS(' + RAW.fPlot + ',' + RAW.lok + ',' + MSX + '$' + cb + '$2,' + RAW.str + ',' + MSX + '$' + cb + '$3)', p.plotsB);
      wsSo.getCell('E' + rr).value = F('COUNTIF(' + spR(ca) + ',">0")', p.na);
      wsSo.getCell('F' + rr).value = F('COUNTIF(' + spR(cb) + ',">0")', p.nb);
      wsSo.getCell('G' + rr).value = F('SUMPRODUCT((' + spR(ca) + '>0)*(' + spR(cb) + '>0))', p.c);
      wsSo.getCell('H' + rr).value = F('IF(AND(E' + rr + '>0,F' + rr + '>0),2*G' + rr + '/(E' + rr + '+F' + rr + ')*100,"")', p.IS == null ? '' : p.IS);
      wsSo.getCell('I' + rr).value = F(CAT_IS('H' + rr), t(p.cat));
      LEVELS.forEach(function (Lv) {
        var ra = spR(colsA[Lv]), rb = spR(colsB[Lv]), b = p.byLevel[Lv];
        wsSo.getCell(LVC[Lv][0] + rr).value = F('IF(AND(COUNTIF(' + ra + ',">0")>0,COUNTIF(' + rb + ',">0")>0),2*SUMPRODUCT((' + ra + '>0)*(' + rb + '>0))/(COUNTIF(' + ra + ',">0")+COUNTIF(' + rb + ',">0"))*100,"")', b.IS == null ? '' : b.IS);
        wsSo.getCell(LVC[Lv][1] + rr).value = F('IF(AND(SUM(' + ra + ')>0,SUM(' + rb + ')>0),2*SUMPRODUCT(' + ra + ',' + rb + ')/((SUMSQ(' + ra + ')/SUM(' + ra + ')^2+SUMSQ(' + rb + ')/SUM(' + rb + ')^2)*SUM(' + ra + ')*SUM(' + rb + ')),"")', b.MH == null ? '' : b.MH);
        wsSo.getCell(LVC[Lv][0] + rr).numFmt = '0.00'; wsSo.getCell(LVC[Lv][1] + rr).numFmt = '0.000';
      });
      var QL = function (Lv) { return q(LV[Lv]); };
      wsSo.getCell('R' + rr).value = F('IF(P' + rr + '<>"",' + QL('Pohon') + ',IF(N' + rr + '<>"",' + QL('Tiang') + ',IF(L' + rr + '<>"",' + QL('Pancang') + ',IF(J' + rr + '<>"",' + QL('Semai') + ',"–"))))', p.primaryLevel ? LV[p.primaryLevel] : '–');
      wsSo.getCell('S' + rr).value = F('IF(R' + rr + '=' + QL('Pohon') + ',Q' + rr + ',IF(R' + rr + '=' + QL('Tiang') + ',O' + rr + ',IF(R' + rr + '=' + QL('Pancang') + ',M' + rr + ',IF(R' + rr + '=' + QL('Semai') + ',K' + rr + ',""))))', p.primaryMH == null ? '' : p.primaryMH);
      var sim = p.IS != null && p.IS >= R.pooling.IS && p.primaryMH != null && p.primaryMH >= R.pooling.MH;
      var SIM = t('Mirip'), DIF = t('Berbeda'), SEP = t('Pisahkan');
      wsSo.getCell('T' + rr).value = F('IF(AND(N(H' + rr + ')>=' + PAR + '$G$10,N(S' + rr + ')>=' + PAR + '$G$11),' + q(SIM) + ',' + q(DIF) + ')', sim ? SIM : DIF);
      if (mode === 'strata') { wsSo.getCell('U' + rr).value = SEP; wsSo.getCell('V' + rr).value = X('Beda tipe ekosistem (stratifikasi a priori); uji kemiripan hanya pendukung', 'Different ecosystem types (a priori stratification); the similarity test is supporting evidence only'); }
      else if (mode === 'within') {
        wsSo.getCell('U' + rr).value = F('IF(MIN(C' + rr + ',D' + rr + ')<' + PAR + '$G$12,' + q(t('Data belum cukup')) + ',IF(T' + rr + '=' + q(SIM) + ',' + q(t('Boleh digabung')) + ',' + q(SEP) + '))', E.decisionText ? E.decisionText(p, lang).label : p.decision.label);
        wsSo.getCell('V' + rr).value = EN ? 'Same stratum: pool if IS ≥ ' + PAR + 'G10, reference MH ≥ ' + PAR + 'G11, and plots ≥ ' + PAR + 'G12'
          : 'Stratum sama: gabung bila IS ≥ Parameter!G10, MH acuan ≥ Parameter!G11, dan plot ≥ Parameter!G12';
      } else { wsSo.getCell('U' + rr).value = X('Informatif', 'Informative'); wsSo.getCell('V' + rr).value = X('Lokasi berisi campuran stratum; jangan dipakai untuk keputusan INP', 'Sites contain a mix of strata; do not use for the IVI decision'); }
      ['H'].forEach(function (c) { wsSo.getCell(c + rr).numFmt = '0.00'; }); wsSo.getCell('S' + rr).numFmt = '0.000';
      wsSo.getCell('U' + rr).font = { bold: true };
      for (var i = 1; i <= 22; i++) wsSo.getCell(rr, i).border = BORDER;
    }
    var sr = 3;
    function soSection(title, pairs, mode, colsOf, extra) {
      section(wsSo, 'A' + sr, title, 'V' + sr); sr++;
      heads(wsSo, sr, soHead); wsSo.getRow(sr).height = 42; sr++;
      pairs.forEach(function (p) { var cc = colsOf(p); soRow(sr++, p, cc[0], cc[1], mode); });
      if (extra) { note(wsSo, 'A' + sr, extra); sr++; }
      sr++;
    }
    var codeOf = {}; R.results.forEach(function (g) { codeOf[g.group.dim + '|' + g.group.name] = g.group.code; });
    if (spList.length) {
      if (R.stratumPairs.length) soSection(X('A. Antar stratum: apakah INP antar ekosistem harus dipisah?', 'A. Between strata: should the IVI be calculated separately per ecosystem?'), R.stratumPairs, 'strata',
        function (p) { return [MS[codeOf['stratum|' + p.a]], MS[codeOf['stratum|' + p.b]]]; },
        X('Keputusan antar stratum selalu "Pisahkan" karena stratum ditetapkan a priori (SNI 7724:2011, pedoman IPCC & FAO). Kolom "Uji kemiripan" hanya bukti pendukung.',
          'The decision between strata is always "Separate" because strata are defined a priori (SNI 7724:2011, IPCC & FAO guidelines). The "Similarity test" column is supporting evidence only.'));
      var wp = [];
      R.withinStratum.forEach(function (w) { w.pairs.forEach(function (p) { wp.push({ p: p, s: w.stratum }); }); });
      if (wp.length) {
        var wpairs = wp.map(function (x) { return Object.assign({}, x.p, { a: x.s + ' · ' + x.p.a, b: x.s + ' · ' + x.p.b, _s: x.s, _la: x.p.a, _lb: x.p.b }); });
        soSection(X('B. Satu stratum, beda lokasi: boleh digabung?', 'B. Same stratum, different sites: can they be pooled?'), wpairs, 'within',
          function (p) { return [MS[cellId(p._s, p._la)], MS[cellId(p._s, p._lb)]]; },
          EN ? 'Column U is a formula: change the thresholds in ' + PAR + 'G10:G12 to re-test. Reference MH = Morisita-Horn at the highest growth level present in both groups.'
            : 'Kolom U berumus: ubah ambang di Parameter!G10:G12 untuk menguji ulang. MH acuan = Morisita-Horn pada tingkat tertinggi yang terisi di kedua kelompok.');
      }
      if (R.groupPairs.length) soSection(X('C. Antar lokasi (semua stratum digabung, informatif)', 'C. Between sites (all strata combined, informative)'), R.groupPairs, 'lokasi',
        function (p) { return [MS[codeOf['lokasi|' + p.a]], MS[codeOf['lokasi|' + p.b]]]; });
    }
    note(wsSo, 'A' + sr, X('IS = 2c/(a+b)×100 (Sørensen 1948). MH = 2Σaᵢbᵢ / [(Σaᵢ²/Nₐ² + Σbᵢ²/N_b²)·Nₐ·N_b] (Horn 1966), per tingkat agar luas plotnya sama. Kategori IS: < 25 Sangat Rendah · 25–50 Rendah-Sedang · 50–75 Tinggi · ≥ 75 Sangat Tinggi. "–" = salah satu kelompok kosong.',
      'IS = 2c/(a+b)×100 (Sørensen 1948). MH = 2Σaᵢbᵢ / [(Σaᵢ²/Nₐ² + Σbᵢ²/N_b²)·Nₐ·N_b] (Horn 1966), per growth level so that plot areas are equal. IS categories: < 25 Very low · 25–50 Low - moderate · 50–75 High · ≥ 75 Very high. "–" = one of the groups is empty.'));
    note(wsSo, 'A' + (sr + 1), X('Sejak dev-02, Sørensen antar tingkat pertumbuhan (semai–pancang–tiang–pohon) tidak dihitung lagi. Matriks antar plot ada di sheet Sorensen_Plot.',
      'Since dev-02, Sørensen between growth levels (seedling–sapling–pole–tree) is no longer calculated. The plot-by-plot matrix is in the Sorensen_Plot sheet.'));
    [30, 30, 8, 8, 10, 10, 10, 12, 16, 9, 9, 9, 9, 9, 9, 9, 9, 11, 10, 11, 16, 60].forEach(function (w, i) { wsSo.getColumn(i + 1).width = w; });

    // ---------- Matriks plot & Sørensen antar plot ----------
    var plots = R.plots, MAXP = 150;
    var wsMP = wb.addWorksheet(SN.mp, { views: [{ state: 'frozen', ySplit: 4, xSplit: 2 }] });
    titleRow(wsMP, 'A1', X('MATRIKS INDIVIDU HIDUP PER SPESIES × PLOT (semua tingkat) & INDEKS PER PLOT', 'MATRIX OF LIVE INDIVIDUALS PER SPECIES × PLOT (all levels) & INDICES PER PLOT'), 'J1');
    hdr(wsMP.getCell('A4')); wsMP.getCell('A4').value = X('Nama Ilmiah', 'Scientific Name'); hdr(wsMP.getCell('B4')); wsMP.getCell('B4').value = X('Famili', 'Family');
    wsMP.getCell('A2').value = 'Key_Plot →'; wsMP.getCell('A3').value = X('Lokasi · Stratum →', 'Site · Stratum →');
    var mpFirst = 5, mpLast = mpFirst + spList.length - 1, mpTot = mpLast + 1, PC = {};
    plots.forEach(function (p, j) {
      var c = L(2 + j); PC[p.key] = c;
      wsMP.getCell(c + '2').value = p.lokasi + '::' + p.plot_id; wsMP.getCell(c + '2').font = { size: 8, color: { argb: 'FF888888' } };
      wsMP.getCell(c + '3').value = p.lokasi + ' · ' + t(p.stratum); wsMP.getCell(c + '3').font = { size: 8, color: { argb: 'FF888888' } };
      var h = wsMP.getCell(c + '4'); h.value = p.plot_id; hdr(h); wsMP.getColumn(c).width = 9;
    });
    spList.forEach(function (s, i) {
      var rr = mpFirst + i;
      wsMP.getCell('A' + rr).value = s.name; if (!/^Indet\./.test(s.name)) wsMP.getCell('A' + rr).font = { italic: true };
      wsMP.getCell('B' + rr).value = t(s.family);
      plots.forEach(function (p) {
        var c = PC[p.key];
        wsMP.getCell(c + rr).value = F('COUNTIFS(' + RAW.keyPlot + ',' + c + '$2,' + RAW.sp + ',$A' + rr + ',' + RAW.inc + ',' + q(YES) + ')', p.counts[s.key] || 0);
      });
    });
    var mpDefs = [[X('S (spesies)', 'S (species)'), 'COUNTIF({r},">0")', 'S', '0'], [X('N (individu)', 'N (individuals)'), 'SUM({r})', 'N', '0'],
      ["H' Shannon-Wiener", '-SUMPRODUCT(({r}/MAX(1,SUM({r})))*LN(({r}+({r}=0))/MAX(1,SUM({r}))))', 'H', '0.0000'],
      ['E Pielou', 'IF({S}>1,{H}/LN({S}),0)', 'E', '0.0000'], ['Dmg Margalef', 'IF({N}>1,({S}-1)/LN({N}),0)', 'Dmg', '0.0000'],
      [X("H' kategori", "H' category"), CAT_H('{H}'), 'Hcat', null]];
    var MPR = { S: mpTot, N: mpTot + 1, H: mpTot + 2 };
    mpDefs.forEach(function (def, j) {
      var rr = mpTot + j; label(wsMP.getCell('A' + rr), def[0]); wsMP.mergeCells('A' + rr + ':B' + rr); if (HELP[def[2]]) wsMP.getCell('A' + rr).note = HELP[def[2]];
      plots.forEach(function (p) {
        var c = PC[p.key], r_ = c + '$' + mpFirst + ':' + c + '$' + mpLast;
        var f = def[1].replace(/\{r\}/g, r_).replace(/\{S\}/g, c + MPR.S).replace(/\{H\}/g, c + MPR.H).replace(/\{N\}/g, c + MPR.N);
        var res = def[2] === 'Hcat' ? t(E.catH(p.H)) : p[def[2]];
        var cell = wsMP.getCell(c + rr); cell.value = spList.length ? F(f, res) : 0; if (def[3]) cell.numFmt = def[3]; cell.font = { bold: true }; cell.border = BORDER;
      });
    });
    wsMP.getColumn(1).width = 32; wsMP.getColumn(2).width = 16;

    if (plots.length <= MAXP && spList.length) {
      var wsSP = wb.addWorksheet('Sorensen_Plot', { views: [{ state: 'frozen', ySplit: 3, xSplit: 1 }] });
      var MPX = SN.mp + '!';
      titleRow(wsSP, 'A1', X('MATRIKS SØRENSEN ANTAR PLOT [%] — IS = 2c/(a+b)×100 dari kolom Matriks_Plot', 'SØRENSEN MATRIX BETWEEN PLOTS [%] — IS = 2c/(a+b)×100 from the ' + SN.mp + ' columns'), 'J1');
      hdr(wsSP.getCell('A3')); wsSP.getCell('A3').value = 'Plot';
      plots.forEach(function (p, j) { var h = wsSP.getCell(L(1 + j) + '3'); h.value = p.plot_id; hdr(h); wsSP.getColumn(L(1 + j)).width = 7; });
      plots.forEach(function (p, i) {
        var rr = 4 + i; var lc = wsSP.getCell('A' + rr); lc.value = p.plot_id + ' (' + p.lokasi + ' · ' + t(p.stratum) + ')'; lc.font = { bold: true };
        var ca = PC[p.key], ra = MPX + '$' + ca + '$' + mpFirst + ':$' + ca + '$' + mpLast;
        plots.forEach(function (q2, j) {
          var cb = PC[q2.key], rb = MPX + '$' + cb + '$' + mpFirst + ':$' + cb + '$' + mpLast;
          var sa = MPX + '$' + ca + '$' + mpTot, sb = MPX + '$' + cb + '$' + mpTot;
          var cell = wsSP.getCell(L(1 + j) + rr);
          cell.value = F('IF(' + sa + '+' + sb + '>0,2*SUMPRODUCT((' + ra + '>0)*(' + rb + '>0))/(' + sa + '+' + sb + ')*100,0)', R.plotMatrix[i][j]);
          cell.numFmt = '0'; var v = R.plotMatrix[i][j];
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + ['EEF7F1', 'CFE8D8', 'A6D4B6', '76BC91', '469F6C', '227F4D', '0F6138', '05472A'][Math.min(7, Math.floor(v / 12.5))] } };
          if (v >= 62.5) cell.font = { color: { argb: COL.white } };
        });
      });
      wsSP.getColumn(1).width = 40;
    }

    // ---------- Spesies & status konservasi ----------
    var wsK = wb.addWorksheet(SN.k, { views: [{ state: 'frozen', ySplit: 3 }] });
    titleRow(wsK, 'A1', X('DAFTAR SPESIES, STATUS KONSERVASI (pustaka EBONI) & KEHADIRAN PER LOKASI DAN STRATUM', 'SPECIES LIST, CONSERVATION STATUS (EBONI library) & PRESENCE PER SITE AND STRATUM'), 'L1');
    var lokList = R.lokasiList, strList = R.stratumList, presence = [];
    lokList.forEach(function (l) { presence.push({ label: X('Hadir di ', 'Present in ') + l, rng: RAW.lok, v: l, cv: l, has: function (s) { return s.byLokasi[l]; }, kind: 'Lokasi' }); });
    strList.forEach(function (l) { presence.push({ label: X('Hadir di stratum ', 'Present in stratum ') + t(l), rng: RAW.str, v: l, cv: t(l), has: function (s) { return s.byStratum[l]; }, kind: 'Stratum' }); });
    heads(wsK, 3, (EN ? ['No', 'Scientific Name', 'Family', 'Local Name', ['IUCN', 'iucn'], ['CITES', 'cites'], ['P.106/2018', 'p106'], 'RTE?', ['Total Live Individuals', 'N']]
      : ['No', 'Nama Ilmiah', 'Famili', 'Nama Lokal', ['IUCN', 'iucn'], ['CITES', 'cites'], ['P.106/2018', 'p106'], 'RTE?', ['Total Individu Hidup', 'N']]).concat(presence.map(function (p) { return p.label; })).concat([X('Sumber status', 'Status source')]));
    wsK.getRow(3).height = 42;
    spList.forEach(function (s, i) {
      var rr = 4 + i;
      wsK.getCell('A' + rr).value = i + 1;
      wsK.getCell('B' + rr).value = s.name; if (!/^Indet\./.test(s.name)) wsK.getCell('B' + rr).font = { italic: true };
      wsK.getCell('C' + rr).value = t(s.family); wsK.getCell('D' + rr).value = s.nama_lokal;
      var ic = wsK.getCell('E' + rr); ic.value = s.iucn || '-'; ic.alignment = { horizontal: 'center' };
      var cat = N.IUCN[s.iucn];
      if (cat) { ic.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + cat.bg.slice(1) } }; ic.font = { bold: true, color: { argb: 'FF' + cat.fg.slice(1) } }; ic.note = EN ? s.iucn + ' · ' + cat.name : s.iucn + ' · ' + cat.name + ' (' + cat.id + ')'; }
      wsK.getCell('F' + rr).value = s.citesApp ? 'App. ' + s.citesApp : '-'; if (s.cites && s.cites !== 'NA') wsK.getCell('F' + rr).note = X('Teks asli pustaka: ', 'Original library text: ') + s.cites; wsK.getCell('G' + rr).value = s.p106 || '-';
      wsK.getCell('H' + rr).value = F('IF(OR(E' + rr + '="CR",E' + rr + '="EN",E' + rr + '="VU",LEFT(F' + rr + ',3)="App",G' + rr + '="P"),' + q(YES) + ',' + q(NO) + ')', s.rte ? YES : NO);
      wsK.getCell('I' + rr).value = F('COUNTIFS(' + RAW.sp + ',B' + rr + ',' + RAW.inc + ',' + q(YES) + ')', s.ni);
      presence.forEach(function (p, j) {
        wsK.getCell(L(9 + j) + rr).value = F('IF(COUNTIFS(' + p.rng + ',' + q(p.cv) + ',' + RAW.sp + ',B' + rr + ',' + RAW.inc + ',' + q(YES) + ')>0,' + q(YES) + ',' + q(NO) + ')', p.has(s) ? YES : NO);
      });
      wsK.getCell(L(9 + presence.length) + rr).value = EN
        ? ({ data: 'Status column in the data', pustaka: 'Conservation status library', 'data+pustaka': 'Data column + library' })[s.statusSrc] || 'No status yet. Check IUCN/CITES/P.106 manually'
        : ({ data: 'Kolom status di data', pustaka: 'Pustaka status konservasi', 'data+pustaka': 'Kolom data + pustaka' })[s.statusSrc] || 'Belum ada status. Cek IUCN/CITES/P.106 manual';
      if (s.rte) wsK.getCell('H' + rr).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFC7CE' } };
    });
    var kEnd = 3 + spList.length, kr = kEnd + 2;
    section(wsK, 'A' + kr, X('Rekap temuan tumbuhan per kelompok (format tabel laporan)', 'Summary of plant findings per group (report table format)'), 'I' + kr); kr++;
    var FC = N.FIND_COLS[lang];
    heads(wsK, kr, [X('Kelompok', 'Group'), X('Dimensi', 'Dimension')].concat(FC));
    kr++;
    var REKAP = []; // baris rekap untuk sheet Temuan_Lokasi
    var KIND = { Semua: DIM_LABEL.all, Lokasi: DIM_LABEL.lokasi, Stratum: DIM_LABEL.stratum };
    var rekapRows = [{ v: 'Semua data', kind: 'Semua', pr: null, F_: E.findings(R, null, null) }].concat(presence.map(function (p, j) {
      return { v: p.v, kind: p.kind, pr: '$' + L(9 + j) + '$4:$' + L(9 + j) + '$' + kEnd, F_: E.findings(R, p.kind === 'Lokasi' ? 'lokasi' : 'stratum', p.v) };
    }));
    rekapRows.forEach(function (x) {
      var cnt = function (rng, crit) { return x.pr ? 'COUNTIFS(' + x.pr + ',' + q(YES) + ',' + rng + ',' + crit + ')' : 'COUNTIF(' + rng + ',' + crit + ')'; };
      var E_ = '$E$4:$E$' + kEnd, F_ = '$F$4:$F$' + kEnd, G_ = '$G$4:$G$' + kEnd;
      wsK.getCell('A' + kr).value = t(x.v); wsK.getCell('B' + kr).value = KIND[x.kind];
      wsK.getCell('C' + kr).value = F(x.pr ? 'COUNTIF(' + x.pr + ',' + q(YES) + ')' : 'COUNTA($B$4:$B$' + kEnd + ')', x.F_.total);
      wsK.getCell('D' + kr).value = F(cnt(E_, '"CR"'), x.F_.CR);
      wsK.getCell('E' + kr).value = F(cnt(E_, '"EN"'), x.F_.EN);
      wsK.getCell('F' + kr).value = F(cnt(E_, '"VU"'), x.F_.VU);
      wsK.getCell('G' + kr).value = F(cnt(F_, '"App. I"'), x.F_.AppI);
      wsK.getCell('H' + kr).value = F(cnt(F_, '"App. II"'), x.F_.AppII);
      wsK.getCell('I' + kr).value = F(cnt(G_, '"P"'), x.F_.P106);
      for (var i = 1; i <= 9; i++) wsK.getCell(kr, i).border = BORDER;
      REKAP.push({ row: kr, x: x });
      kr++;
    });
    note(wsK, 'A' + kr, X('Baris "Semua data" menghitung spesies unik di seluruh data, bukan penjumlahan baris lokasi/stratum.', 'The "All data" row counts unique species across the whole dataset, not the sum of the site/stratum rows.')); kr++;
    note(wsK, 'A' + (kr + 1), X('Warna sel IUCN mengikuti palet resmi IUCN Red List (EX, EW, CR, EN, VU, NT, LC, DD, NE). Logo IUCN tidak disertakan karena merupakan merek dagang terdaftar.',
      'IUCN cell colours follow the official IUCN Red List palette (EX, EW, CR, EN, VU, NT, LC, DD, NE). The IUCN logo is not included because it is a registered trademark.'));
    [5, 30, 18, 22, 7, 9, 11, 8, 12].forEach(function (w, i) { wsK.getColumn(i + 1).width = w; });
    presence.forEach(function (p, j) { wsK.getColumn(10 + j).width = 15; });
    wsK.getColumn(10 + presence.length).width = 34;

    // ---------- dev-03: Temuan_Lokasi — satu tabel kecil per lokasi, siap disalin ke laporan ----------
    var wsT = wb.addWorksheet(SN.tl, { properties: { tabColor: { argb: COL.teal } } });
    titleRow(wsT, 'A1', lang === 'en' ? 'PLANT FINDINGS SUMMARY PER SITE (report-ready tables; values link to ' + SN.k + ')' : 'RINGKASAN TEMUAN TUMBUHAN PER LOKASI (tabel siap-laporan; nilai merujuk ke Spesies_Konservasi)', 'G1');
    note(wsT, 'A2', lang === 'en' ? 'Select a table (caption row excluded), copy, and paste into Word.' : 'Blok tabel (tanpa baris judul), salin, lalu tempel ke Word. Bahasa mengikuti pilihan di aplikasi saat ekspor.');
    var tr0 = 4;
    REKAP.filter(function (r) { return r.x.kind !== 'Stratum'; }).forEach(function (r) {
      var place = r.x.kind === 'Semua' ? null : r.x.v;
      wsT.mergeCells('A' + tr0 + ':G' + tr0);
      var cap = wsT.getCell('A' + tr0); cap.value = N.findingsCaption(place, lang); cap.alignment = { horizontal: 'center' }; cap.font = { bold: true, color: { argb: COL.tealDark } };
      FC.forEach(function (h_, i) { var c = wsT.getCell(tr0 + 1, i + 1); c.value = h_; c.font = { bold: true, color: { argb: COL.white } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COL.black } }; c.alignment = { horizontal: 'left', vertical: 'top', wrapText: true }; c.border = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } }; });
      ['C', 'D', 'E', 'F', 'G', 'H', 'I'].forEach(function (col, i) {
        var c = wsT.getCell(tr0 + 2, i + 1); c.value = F(SN.k + '!' + col + r.row, r.x.F_[N.FIND_KEYS[i]]); c.font = { bold: true }; c.alignment = { horizontal: 'left' };
        c.border = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } };
      });
      wsT.mergeCells('A' + (tr0 + 3) + ':G' + (tr0 + 3));
      var nt = wsT.getCell('A' + (tr0 + 3)); nt.value = N.findingsText(r.x.F_, lang); nt.alignment = { wrapText: true, vertical: 'top' }; nt.font = { size: 9, color: { argb: 'FF555555' } };
      wsT.getRow(tr0 + 3).height = 42;
      tr0 += 6;
    });
    [16, 12, 12, 12, 12, 12, 14].forEach(function (w, i) { wsT.getColumn(i + 1).width = w; });

    // ---------- Struktur tegakan (N/ha, koreksi plot bersarang) & famili ----------
    var wsSt = wb.addWorksheet(SN.st);
    titleRow(wsSt, 'A1', X('STRUKTUR TEGAKAN (N/ha PER KELAS DIAMETER, DIKOREKSI LUAS PLOT BERSARANG) & KOMPOSISI FAMILI', 'STAND STRUCTURE (N/ha PER DIAMETER CLASS, CORRECTED FOR NESTED PLOT AREA) & FAMILY COMPOSITION'), 'J1');
    note(wsSt, 'A2', EN ? 'N/ha = n_sapling/sapling sample area + n_pole/pole sample area + n_tree/tree sample area (areas from ' + PAR + 'F:H). Raw counts are not comparable between classes because the plot area differs per growth level.'
      : 'N/ha = n_pancang/luas sampel pancang + n_tiang/luas sampel tiang + n_pohon/luas sampel pohon (luas dari Parameter!F:H). Hitungan mentah antar kelas tidak sebanding karena luas plot tiap tingkat berbeda.');
    var st = 4, BLK = {};
    var SLV = ['Pancang', 'Tiang', 'Pohon'], AREA_COL = { Pancang: 'F', Tiang: 'G', Pohon: 'H' };
    R.results.forEach(function (g) {
      var gr = GR[g.group.code], DR_ = dimRange(g), crit_ = PAR + '$C$' + gr;
      section(wsSt, 'A' + st, g.group.code + ' · ' + t(g.group.name) + X(': sebaran kelas diameter (individu hidup ber-DBH)', ': diameter class distribution (live individuals with DBH)'), 'J' + st); st++;
      heads(wsSt, st, EN ? ['DBH class [cm]', 'Lower bound', 'Upper bound', 'n Sapling', 'n Pole', 'n Tree', 'n recorded', ['N/ha (nested-plot corrected)', 'nha'], ['BA [m²/ha]', 'ba'], '% N/ha']
        : ['Kelas DBH [cm]', 'Batas bawah', 'Batas atas', 'n Pancang', 'n Tiang', 'n Pohon', 'n tercatat', ['N/ha (koreksi plot bersarang)', 'nha'], ['LBDS [m²/ha]', 'ba'], '% N/ha']);
      wsSt.getRow(st).height = 32; st++;
      var s0 = st, s1 = st + g.diam.length - 1;
      g.diam.forEach(function (d, i) {
        var rr = st++;
        wsSt.getCell('A' + rr).value = d.label; wsSt.getCell('B' + rr).value = d.lo; wsSt.getCell('C' + rr).value = d.hi === Infinity ? '' : d.hi;
        var dbhCrit = (i === 0 ? RAW.dbh + ',">0",' + RAW.dbh + ',"<"&$C' + rr : RAW.dbh + ',">="&$B' + rr + (d.hi === Infinity ? '' : ',' + RAW.dbh + ',"<"&$C' + rr));
        var base = DR_ + ',' + crit_ + ',' + RAW.inc + ',' + q(YES) + ',' + dbhCrit;
        SLV.forEach(function (Lv, k) { wsSt.getCell(L(3 + k) + rr).value = F('COUNTIFS(' + base + ',' + RAW.lvl + ',' + q(LV[Lv]) + ')', d.nByLevel[Lv]); });
        wsSt.getCell('G' + rr).value = F('SUM(D' + rr + ':F' + rr + ')', d.n);
        wsSt.getCell('H' + rr).value = F(SLV.map(function (Lv, k) { var a = PAR + '$' + AREA_COL[Lv] + '$' + gr; return 'IF(' + a + '>0,' + L(3 + k) + rr + '/' + a + ',0)'; }).join('+'), d.nha);
        wsSt.getCell('I' + rr).value = F(SLV.map(function (Lv) { var a = PAR + '$' + AREA_COL[Lv] + '$' + gr; return 'IF(' + a + '>0,SUMIFS(' + RAW.lbds + ',' + base + ',' + RAW.lvl + ',' + q(LV[Lv]) + ')/' + a + ',0)'; }).join('+'), d.ba);
        wsSt.getCell('J' + rr).value = F('IF(SUM($H$' + s0 + ':$H$' + s1 + ')>0,H' + rr + '/SUM($H$' + s0 + ':$H$' + s1 + ')*100,0)', g.diamTot.nha ? d.nha / g.diamTot.nha * 100 : 0);
        wsSt.getCell('H' + rr).numFmt = '0.0'; wsSt.getCell('I' + rr).numFmt = '0.000'; wsSt.getCell('J' + rr).numFmt = '0.0';
        for (var k = 1; k <= 10; k++) wsSt.getCell(rr, k).border = BORDER;
      });
      var tr = st++;
      wsSt.getCell('A' + tr).value = 'TOTAL';
      [['D', g.diam.reduce(function (a, d) { return a + d.nByLevel.Pancang; }, 0)], ['E', g.diam.reduce(function (a, d) { return a + d.nByLevel.Tiang; }, 0)], ['F', g.diam.reduce(function (a, d) { return a + d.nByLevel.Pohon; }, 0)],
        ['G', g.diamTot.n], ['H', g.diamTot.nha], ['I', g.diamTot.ba]].forEach(function (x) { wsSt.getCell(x[0] + tr).value = F('SUM(' + x[0] + s0 + ':' + x[0] + s1 + ')', x[1]); });
      wsSt.getCell('H' + tr).numFmt = '0.0'; wsSt.getCell('I' + tr).numFmt = '0.000';
      for (var k = 1; k <= 10; k++) { var c = wsSt.getCell(tr, k); c.font = { bold: true }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COL.tealSoft } }; c.border = BORDER; }
      BLK[g.group.code] = { s0: s0, s1: s1, tot: tr };
      st++;
      section(wsSt, 'A' + st, t(g.group.name) + X(': 10 famili teratas (nilai dari aplikasi; famili per spesies)', ': top 10 families (values from the app; family per species)'), 'F' + st); st++;
      heads(wsSt, st, EN ? ['Family', 'Number of individuals', 'Number of species', 'Total BA [m²]'] : ['Famili', 'Jumlah individu', 'Jumlah spesies', 'Total LBDS [m²]']);
      st++;
      g.families.slice(0, 10).forEach(function (fm) {
        wsSt.getCell('A' + st).value = t(fm.family); wsSt.getCell('B' + st).value = fm.ni; wsSt.getCell('C' + st).value = fm.S; wsSt.getCell('D' + st).value = fm.lbds; wsSt.getCell('D' + st).numFmt = '0.0000';
        for (var k = 1; k <= 4; k++) wsSt.getCell(st, k).border = BORDER;
        st++;
      });
      st += 2;
    });
    // Matriks perbandingan N/ha (kanan), merujuk blok di atas
    var mc0 = 12, mr = 4, classes = R.results[0].diam.map(function (d) { return d.label; });
    section(wsSt, L(mc0 - 1) + mr, X('PERBANDINGAN N/ha ANTAR KELOMPOK (lokasi & stratum)', 'N/ha COMPARISON BETWEEN GROUPS (sites & strata)'), L(mc0 + classes.length + 3) + mr); mr++;
    heads(wsSt, mr, [X('Kelompok', 'Group'), X('Dimensi', 'Dimension')].concat(classes.map(function (c) { return [c + ' cm', 'nha']; })).concat([['Total N/ha', 'nha'], [X('LBDS [m²/ha]', 'BA [m²/ha]'), 'ba'], [X('J terbalik?', 'Reverse J?'), 'rj']]), mc0);
    wsSt.getRow(mr).height = 30; mr++;
    R.results.forEach(function (g) {
      var b = BLK[g.group.code], cc = mc0;
      wsSt.getCell(mr, cc++).value = t(g.group.name); wsSt.getCell(mr, cc++).value = DIM_LABEL[g.group.dim];
      var refs = [];
      g.diam.forEach(function (d, i) { var c = wsSt.getCell(mr, cc++); refs.push(L(c.col - 1) + mr); c.value = F('H' + (b.s0 + i), d.nha); c.numFmt = '0.0'; });
      var ct = wsSt.getCell(mr, cc++); ct.value = F('H' + b.tot, g.diamTot.nha); ct.numFmt = '0.0'; ct.font = { bold: true };
      var cb = wsSt.getCell(mr, cc++); cb.value = F('I' + b.tot, g.diamTot.ba); cb.numFmt = '0.00';
      var rj = g.diamTot.n > 0 && g.diam.every(function (x, i) { return i === 0 || x.nha <= g.diam[i - 1].nha + 1e-9; });
      var conds = refs.slice(1).map(function (r_, i) { return r_ + '<=' + refs[i] + '+0.000000001'; }).join(',');
      wsSt.getCell(mr, cc++).value = F('IF(G' + b.tot + '=0,"–",IF(AND(' + conds + '),' + q(YES) + ',' + q(NO) + '))', g.diamTot.n ? (rj ? YES : NO) : '–');
      for (var k = mc0; k < cc; k++) wsSt.getCell(mr, k).border = BORDER;
      mr++;
    });
    mr += 1;
    ['str_ALL', 'str_lokasi', 'str_stratum'].forEach(function (k) { if (addImg(wsSt, k, { col: mc0 - 1, row: mr }, 0.7)) mr += 18; });
    [22, 11, 11, 10, 10, 10, 11, 16, 13, 9, 3].forEach(function (w, i) { wsSt.getColumn(i + 1).width = w; });
    wsSt.getColumn(mc0).width = 26; wsSt.getColumn(mc0 + 1).width = 10;

    // ---------- QA/QC ----------
    var wsQ = wb.addWorksheet('QAQC');
    titleRow(wsQ, 'A1', X('AUDIT DATA (QA/QC)', 'DATA AUDIT (QA/QC)'), 'F1');
    var qa = [[X('Total baris raw_data', 'Total raw_data rows'), 'COUNTA(raw_data!$A$2:$A$' + last + ')', R.totals.rows],
      [X('Baris hidup (Include_INP = Ya)', 'Live rows (Include_IVI = Yes)'), 'COUNTIF(' + RAW.inc + ',' + q(YES) + ')', R.totals.alive],
      [X('Baris mati (dikeluarkan)', 'Dead rows (excluded)'), 'COUNTIF(' + RAW.status + ',' + q(ST_DEAD) + ')', R.totals.dead],
      [X('Baris penanda plot kosong', 'Empty-plot marker rows'), 'COUNTIF(' + RAW.status + ',' + q(ST_EMPTY) + ')', R.totals.empty],
      [X('Jumlah plot unik', 'Number of unique plots'), 'SUM(' + RAW.fPlot + ')', R.totals.plots]];
    LEVELS.forEach(function (Lv) { qa.push([EN ? 'Live ' + LV[Lv].toLowerCase() + ' individuals' : 'Individu hidup tingkat ' + Lv, 'COUNTIFS(' + RAW.lvl + ',' + q(LV[Lv]) + ',' + RAW.inc + ',' + q(YES) + ')', R.records.filter(function (r) { return r.include && r.level === Lv; }).length]); });
    strList.forEach(function (s) { qa.push([X('Plot berstratum ', 'Plots in stratum ') + t(s), 'SUMIFS(' + RAW.fPlot + ',' + RAW.str + ',' + q(t(s)) + ')', R.plots.filter(function (p) { return p.stratum === s; }).length]); });
    qa.forEach(function (d, i) { label(wsQ.getCell('A' + (3 + i)), d[0]); val(wsQ.getCell('B' + (3 + i)), F(d[1], d[2]), '0'); });
    var qr = 4 + qa.length;
    section(wsQ, 'A' + qr, X('Daftar temuan validasi (baris = nomor baris pada CSV input)', 'Validation findings (row = row number in the input CSV)'), 'F' + qr); qr++;
    heads(wsQ, qr, EN ? ['Severity', 'Code', 'CSV row', 'Description'] : ['Tingkat', 'Kode', 'Baris CSV', 'Keterangan']); qr++;
    if (!R.issues.length) { wsQ.getCell('A' + qr).value = X('Tidak ada temuan.', 'No findings.'); }
    R.issues.forEach(function (it) {
      wsQ.getCell('A' + qr).value = it.level; wsQ.getCell('B' + qr).value = it.code; wsQ.getCell('C' + qr).value = it.row; wsQ.getCell('D' + qr).value = it.msg;
      if (it.level === 'error') wsQ.getCell('A' + qr).font = { bold: true, color: { argb: 'FF9C0006' } };
      else if (it.level === 'warning') wsQ.getCell('A' + qr).font = { bold: true, color: { argb: 'FF9C5700' } };
      qr++;
    });
    [38, 22, 12, 120].forEach(function (w, i) { wsQ.getColumn(i + 1).width = w; });

    // ---------- Ringkasan ----------
    titleRow(wsSum, 'A1', X('EBONI · RINGKASAN ANALISIS VEGETASI: INP, KEANEKARAGAMAN (H\'), KEKAYAAN (Dmg), KEMERATAAN (E)', 'EBONI · VEGETATION ANALYSIS SUMMARY: IVI, DIVERSITY (H\'), RICHNESS (Dmg), EVENNESS (E)'), 'N1');
    wsSum.mergeCells('A2:N2');
    var pl = function (n, one, many) { return n + ' ' + (n === 1 ? one : many); };
    wsSum.getCell('A2').value = EN
      ? (opt.fileName ? 'Source: ' + opt.fileName + ' · ' : '') + pl(R.totals.rows, 'row', 'rows') + ' · ' + pl(R.totals.plots, 'plot', 'plots') + ' · ' + pl(R.totals.lokasi, 'site', 'sites') + ' · ' + pl(R.totals.strata, 'stratum', 'strata') + ' · ' + R.totals.species + ' species · ' + pl(R.totals.families, 'family', 'families') + ' · every numeric cell = a formula traceable to raw_data'
      : (opt.fileName ? 'Sumber: ' + opt.fileName + ' · ' : '') + R.totals.rows + ' baris · ' + R.totals.plots + ' plot · ' + R.totals.lokasi + ' lokasi · ' + R.totals.strata + ' stratum · ' + R.totals.species + ' spesies · ' + R.totals.families + ' famili · semua sel angka = rumus yang dapat ditelusuri ke raw_data';
    wsSum.getCell('A2').font = { italic: true, size: 9, color: { argb: 'FF666666' } };
    var sh = EN
      ? ['Growth Level', ['Species Richness (S)', 'S'], ['Total Live Individuals (N)', 'N'], ['Total Density [ind/ha]', 'K'], ['Total Dominance [m²/ha]', 'D'], ["Diversity Index (H')", 'H'], "H' Category", ['Evenness Index (E)', 'E'], 'E Category', ['Margalef Richness (Dmg)', 'Dmg'], 'Dmg Category', 'Dominant Species (IVI #1)', ['IVI #1 [%]', 'INP1'], ['Occupied plots', 'filled']]
      : ['Tingkat Vegetasi', ['Kekayaan Jenis (S)', 'S'], ['Total Individu Hidup (N)', 'N'], ['Kerapatan Total [ind/ha]', 'K'], ['Dominansi Total [m²/ha]', 'D'], ["Indeks Keanekaragaman (H')", 'H'], "Kategori H'", ['Indeks Kemerataan (E)', 'E'], 'Kategori E', ['Kekayaan Margalef (Dmg)', 'Dmg'], 'Kategori Dmg', 'Spesies Dominan (INP #1)', ['INP #1 [%]', 'INP1'], ['Plot terisi', 'filled']];
    var srow = 4;
    var SUMROW = {};
    R.results.forEach(function (g, gi) {
      var ctx = g.group.dim === 'stratum' ? 'stratum; ' + g.lokasi.map(t).join(', ') : g.strata.map(t).join(', ');
      section(wsSum, 'A' + srow, (gi + 1) + '. [' + DIM_LABEL[g.group.dim].toUpperCase() + '] ' + t(g.group.name).toUpperCase() + ' (' + g.nPlot + (EN && g.nPlot !== 1 ? ' plots; ' : ' plot; ') + ctx + ')', 'N' + srow);
      srow++;
      heads(wsSum, srow, sh);
      wsSum.getRow(srow).height = 42; srow++;
      SUMROW[g.group.code] = srow;
      LEVELS.forEach(function (Lv) {
        var l = g.levels[Lv], S_ = SHEET[g.group.code][Lv], ref = sheetRef(S_.name) + '!';
        var vals = [LV[Lv], F(ref + 'F5', l.S), F(ref + 'F6', l.N), F(ref + 'F7', l.Ktot), l.useDR ? F(ref + 'L6', l.S ? l.Dtot : 'N/A') : 'N/A',
          F(ref + 'I3', l.H), F(ref + 'I4', t(l.Hcat)), F(ref + 'I5', l.E), F(ref + 'I6', t(l.Ecat)), F(ref + 'I7', l.Dmg), F(ref + 'I8', t(l.Dmgcat)),
          F(ref + 'L3', l.dominant), F(ref + 'L4', l.maxINP), F(ref + 'F4', l.filledPlots)];
        vals.forEach(function (v, i) { var c = wsSum.getCell(srow, i + 1); c.value = v; c.border = BORDER; });
        wsSum.getCell(srow, 1).font = { bold: true }; wsSum.getCell(srow, 12).font = { italic: true };
        ['D', 'E', 'M'].forEach(function (c) { wsSum.getCell(c + srow).numFmt = '0.00'; });
        ['F', 'H', 'J'].forEach(function (c) { wsSum.getCell(c + srow).numFmt = '0.000'; });
        srow++;
      });
      var mc = MS[g.group.code].ALL_LEVELS, o = g.overall, mref = MSX;
      var cv = [X('Komunitas (semua tingkat)', 'Community (all levels)'), F(mref + mc + MSR.S, o.S), F(mref + mc + MSR.N, o.N), '', '', F(mref + mc + MSR.H, o.H), F(CAT_H('F' + srow), t(o.Hcat)),
        F(mref + mc + MSR.E, o.E), F(CAT_E('H' + srow), t(o.Ecat)), F(mref + mc + MSR.D, o.Dmg), F(CAT_D('J' + srow), t(o.Dmgcat)), '', '', F(PAR + 'D' + GR[g.group.code], g.nPlot)];
      cv.forEach(function (v, i) { var c = wsSum.getCell(srow, i + 1); c.value = v; c.border = BORDER; c.font = { bold: true }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COL.tealSoft } }; });
      ['F', 'H', 'J'].forEach(function (c) { wsSum.getCell(c + srow).numFmt = '0.000'; });
      srow++;
      wsSum.mergeCells('A' + srow + ':N' + (srow + 2));
      var nc = wsSum.getCell('A' + srow); nc.value = N.plain(N.summary(g, lang)); nc.alignment = { wrapText: true, vertical: 'top' }; nc.font = { size: 10 };
      srow += 4;
    });
    // Tabel perbandingan per dimensi (dasar grafik)
    var dimsUsed = ['stratum', 'lokasi'].filter(function (d) { return R.results.filter(function (g) { return g.group.dim === d; }).length > 1; });
    var DIM_PL = { stratum: 'strata', lokasi: 'sites' };
    dimsUsed.forEach(function (dim) {
      var real = R.results.filter(function (g) { return g.group.dim === dim; });
      section(wsSum, 'A' + srow, EN ? 'COMPARISON BETWEEN ' + DIM_PL[dim].toUpperCase() + ' (chart basis)' : 'PERBANDINGAN ANTAR ' + dim.toUpperCase() + ' (dasar grafik)', 'N' + srow); srow++;
      var heads2 = [X('Tingkat', 'Level')];
      ['H\'', 'E', 'S'].forEach(function (k) { real.forEach(function (g) { heads2.push([k + ' ' + t(g.group.name), k === "H'" ? 'H' : k]); }); });
      heads(wsSum, srow, heads2);
      wsSum.getRow(srow).height = 54; srow++;
      LEVELS.forEach(function (Lv, li) {
        wsSum.getCell(srow, 1).value = LV[Lv]; wsSum.getCell(srow, 1).font = { bold: true };
        var ci = 2;
        [['F', 'H'], ['H', 'E'], ['B', 'S']].forEach(function (pair) {
          real.forEach(function (g) {
            var c = wsSum.getCell(srow, ci++); c.value = F(pair[0] + (SUMROW[g.group.code] + li), g.levels[Lv][pair[1]]); c.numFmt = pair[1] === 'S' ? '0' : '0.000'; c.border = BORDER;
          });
        });
        srow++;
      });
      srow++;
      var imgRow = srow, placed = 0;
      ['H', 'E', 'Dmg', 'S'].forEach(function (k) { if (addImg(wsSum, 'sum_' + dim + '_' + k, { col: (placed % 2) * 7, row: imgRow + Math.floor(placed / 2) * 18 }, 0.8)) placed++; });
      srow += Math.ceil(placed / 2) * 18 + 1;
    });
    if (!dimsUsed.length) { var placed0 = 0; ['H', 'E', 'Dmg', 'S'].forEach(function (k) { if (addImg(wsSum, 'sum_all_' + k, { col: (placed0 % 2) * 7, row: srow + Math.floor(placed0 / 2) * 18 }, 0.8)) placed0++; }); }
    [24, 11, 12, 13, 13, 13, 11, 12, 16, 12, 11, 28, 10, 9].forEach(function (w, i) { wsSum.getColumn(i + 1).width = w; });

    // ---------- Narasi ----------
    titleRow(wsNar, 'A1', X('NARASI OTOMATIS (2–3 kalimat per analisis)', 'AUTOMATIC NARRATIVE (2–3 sentences per analysis)'), 'C1');
    heads(wsNar, 3, EN ? ['Group', 'Analysis', 'Narrative'] : ['Kelompok', 'Analisis', 'Narasi']);
    var nrw = 4;
    function addN(g, a, t) { if (!t) return; wsNar.getCell('A' + nrw).value = g; wsNar.getCell('B' + nrw).value = a; var c = wsNar.getCell('C' + nrw); c.value = N.plain(t); c.alignment = { wrapText: true, vertical: 'top' }; wsNar.getRow(nrw).height = Math.max(30, Math.ceil(c.value.length / 130) * 15); nrw++; }
    R.results.forEach(function (g) {
      var gname = '[' + DIM_LABEL[g.group.dim] + '] ' + t(g.group.name);
      addN(gname, X('Ringkasan', 'Summary'), N.summary(g, lang));
      LEVELS.forEach(function (Lv) { addN(gname, X('INP ', 'IVI ') + LV[Lv], N.inp(g, Lv, lang)); });
      addN(gname, "Shannon-Wiener (H')", N.shannon(g, lang));
      addN(gname, 'Margalef (Dmg)', N.margalef(g, lang));
      addN(gname, 'Pielou (E)', N.pielou(g, lang));
      addN(gname, X('Struktur tegakan (N/ha)', 'Stand structure (N/ha)'), N.structure(g, lang));
      addN(gname, X('Komposisi famili', 'Family composition'), N.families(g, lang));
      addN(gname, X('Konservasi (RTE)', 'Conservation (RTE)'), N.conservation(R, g.group.field, g.group.criteria, lang));
    });
    addN(X('Antar stratum', 'Between strata'), 'Sørensen & Morisita-Horn', N.sorensenStrata(R, lang));
    addN(X('Stratum sama, beda lokasi', 'Same stratum, different sites'), X('Uji gabung INP', 'IVI pooling test'), N.withinStratum(R, lang));
    addN(X('Antar lokasi', 'Between sites'), X('Sørensen antar lokasi', 'Sørensen between sites'), N.sorensenGroups(R, lang));
    dimsUsed.forEach(function (dim) { addN(EN ? 'Between ' + DIM_PL[dim] : 'Antar ' + dim, X('Struktur tegakan', 'Stand structure'), N.structureCompare(R.results.filter(function (g) { return g.group.dim === dim; }), dim, lang)); });
    wsNar.getColumn(1).width = 30; wsNar.getColumn(2).width = 24; wsNar.getColumn(3).width = 140;

    // ---------- README ----------
    titleRow(wsReadme, 'A1', 'EBONI — Every Branch Of Nature, Indexed · ' + APP.version, 'D1');
    var linesEn = !EN ? null : [
      ['Created', new Date().toLocaleString('en-US')],
      ['Input file', opt.fileName || '-'],
      ['Contents', 'Automatic vegetation analysis of an inventory CSV: IVI (RD, RF, RDo), Shannon-Wiener (H\'), Margalef (Dmg), Pielou (E) for all data, per site and per stratum; Sørensen & Morisita-Horn between strata; stand structure N/ha; conservation status.'],
      ['Required CSV columns', E.REQUIRED.join(', ') + '  (optional: ' + E.OPTIONAL.join(', ') + ')'],
      ['', ''],
      ['HOW TO TRACE', ''],
      ['1. raw_data', 'Input data (A–J, D = standard stratum) + formula helper columns (K–U): Status_Data, Include_IVI, Species_Clean, Growth_Level, BA_m2, unique-plot keys/flags. W = original stratum from the CSV, X = land cover (optional). Derived values and standard strata are shown in English; criteria in all sheets use the same English values.'],
      ['2. ' + SN.par, 'YELLOW cells = editable inputs (plot radius/side, DBH/height thresholds, group criteria, pooling thresholds G10:G12). All sheets recalculate.'],
      ['3. <Code>_<Level>', 'ALL = all data, L1.. = per site, S1.. = per stratum (e.g. S2_Tree). ni = COUNTIFS(raw_data), plots = SUMIFS(Flag_Unique_Plot_Sp), BA = SUMIFS(BA_m2). D = ni/area, RD = D/ΣD×100, F = plots/N_plot, RF = F/ΣF×100, Do = BA/area, RDo = Do/ΣDo×100, IVI = RD+RF(+RDo).'],
      ['4b. ' + SN.tl, 'Report-ready summary tables of plant findings per site (Number of Species, CR, EN, VU, App I, App II, P.106/2018); values are formulas linked to the summary in ' + SN.k + '.'],
      ['4. ' + SN.ms, 'Number of individuals per species × group × level (row 2 = site criterion, row 3 = stratum criterion). "CODE@site" columns = stratum × site cells for the pooling test.'],
      ['5. Sorensen', 'A. Between strata (decision: separate, a priori) · B. Same stratum, different sites (formula-driven decision) · C. Between sites (informative). IS & Morisita-Horn per level.'],
      ['6. Sorensen_Plot / ' + SN.mp, 'IS between plots and indices per plot.'],
      ['7. ' + SN.st, 'Diameter classes: n per level → N/ha = Σ n/sample area of the level. Right: N/ha comparison between groups.'],
      ['8. ' + SN.sum + ' / ' + SN.nar, 'Summary tables referencing the IVI sheets + automatic 2–3 sentence narrative per analysis.'],
      ['', ''],
      ['FORMULAS', ''],
      ['Plot area', 'Circle π r², square s × s, or direct area (m²) → /10,000 (ha); sample area = area of 1 plot × N_plot. Design of this dataset: ' + SH.name],
      ['Basal area (BA)', 'π/4 × (DBH/100)²  [m²]'],
      ["Shannon-Wiener", "H' = −Σ pi ln pi ; pi = ni/N  (Shannon & Weaver 1949; Magurran 2004)"],
      ['Margalef', 'Dmg = (S − 1) / ln N  (Margalef 1958)'],
      ['Pielou', "E = H' / ln S  (Pielou 1966)"],
      ['Sørensen', 'IS = 2c / (a + b) × 100%  (Sørensen 1948)'],
      ['Morisita-Horn', 'C_MH = 2 Σ aᵢbᵢ / [(dₐ + d_b) Nₐ N_b], d = Σnᵢ²/N²  (Morisita 1959; Horn 1966)'],
      ['IVI', 'IVI = RD + RF + RDo (poles/trees, max. 300%); RD + RF (seedlings/saplings, max. 200%)  (Curtis & McIntosh 1951; Soerianegara & Indrawan 2005)'],
      ['Stand structure', 'N/ha per class = Σ_level n_class,level / sample area of the level (nested-plot correction)'],
      ['', ''],
      ['CATEGORIES', "H': <1 Low · 1–3 Moderate · >3 High | E: ≤0.30 Low · ≤0.60 Moderate · >0.60 High | Dmg: <2.5 Low · 2.5–4 Moderate · >4 High | IS: <25 Very low · <50 Low - moderate · <75 High · ≥75 Very high"],
      ['IVI DECISION', 'Different strata (ecosystem types): always separate. Same stratum, different sites: pool if IS ≥ ' + R.pooling.IS + '%, Morisita-Horn ≥ ' + E.fmt(R.pooling.MH, 1, 'en') + ', each site ≥ ' + R.pooling.minPlots + ' plots.'],
      ['DATA RULES', 'Dead = status/local name column contains "mati"/"dead" or scientific name starts with "mati"/"pohon mati". Empty plot = blank scientific name & DBH = height = 0 (the plot still counts in N_plot). Other blank scientific names = "Indet.". One plot = one stratum.'],
      ['', ''],
      ['Note', 'The file is saved in "recalculate on open" mode. If a Protected View message appears, click Enable Editing so the formulas are recalculated. Hover over column headers with a red triangle to read their definition notes.']
    ];
    var lines = linesEn || [
      ['Dibuat', new Date().toLocaleString('id-ID')],
      ['File input', opt.fileName || '-'],
      ['Isi', 'Analisis vegetasi otomatis dari CSV inventarisasi: INP (KR, FR, DR), Shannon-Wiener (H\'), Margalef (Dmg), Pielou (E) untuk semua data, per lokasi, dan per stratum; Sørensen & Morisita-Horn antar stratum; struktur tegakan N/ha; status konservasi.'],
      ['Kolom wajib CSV', E.REQUIRED.join(', ') + '  (opsional: ' + E.OPTIONAL.join(', ') + ')'],
      ['', ''],
      ['CARA MENELUSURI (TRACING)', ''],
      ['1. raw_data', 'Data input (A–J, D = stratum baku) + kolom bantu berumus (K–U): Status_Data, Include_INP, Species_Clean, Tingkat_Vegetasi, LBDS_m2, Key/Flag plot unik. W = stratum asli dari CSV, X = tutupan lahan (opsional).'],
      ['2. Parameter', 'Sel KUNING = input yang bisa diubah (jari-jari plot, ambang DBH/tinggi, kriteria kelompok, ambang uji gabung G10:G12). Semua sheet ikut terhitung ulang.'],
      ['3. <Kode>_<Tingkat>', 'ALL = semua data, L1.. = per lokasi, S1.. = per stratum (mis. S2_Pohon). ni = COUNTIFS(raw_data), plot = SUMIFS(Flag_Plot_Sp_Unik), LBDS = SUMIFS(LBDS_m2). K = ni/Luas, KR = K/ΣK×100, F = plot/N_plot, FR = F/ΣF×100, D = LBDS/Luas, DR = D/ΣD×100, INP = KR+FR(+DR).'],
      ['4b. Temuan_Lokasi', 'Tabel ringkasan temuan tumbuhan per lokasi (Jumlah Spesies, CR, EN, VU, App I, App II, P.106/2018) yang siap disalin ke laporan; nilainya rumus ke rekap di Spesies_Konservasi.'],
      ['4. Matriks_Spesies', 'Jumlah individu per spesies × kelompok × tingkat (baris 2 = kriteria lokasi, baris 3 = kriteria stratum). Kolom "KODE@lokasi" = sel stratum × lokasi untuk uji gabung.'],
      ['5. Sorensen', 'A. Antar stratum (keputusan: pisahkan, a priori) · B. Stratum sama beda lokasi (keputusan berumus) · C. Antar lokasi (informatif). IS & Morisita-Horn per tingkat.'],
      ['6. Sorensen_Plot / Matriks_Plot', 'IS antar plot dan indeks per plot.'],
      ['7. Struktur_Famili', 'Kelas diameter: n per tingkat → N/ha = Σ n/luas sampel tingkat. Kanan: perbandingan N/ha antar kelompok.'],
      ['8. Ringkasan / Narasi', 'Tabel ringkas yang merujuk sheet INP + narasi otomatis 2–3 kalimat per analisis.'],
      ['', ''],
      ['RUMUS', ''],
      ['Luas plot', 'Lingkaran π r², persegi s × s, atau luas langsung (m²) → /10.000 (ha); Luas sampel = luas 1 plot × N_plot. Desain data ini: ' + SH.name],
      ['LBDS', 'π/4 × (DBH/100)²  [m²]'],
      ["Shannon-Wiener", "H' = −Σ pi ln pi ; pi = ni/N  (Shannon & Weaver 1949; Magurran 2004)"],
      ['Margalef', 'Dmg = (S − 1) / ln N  (Margalef 1958)'],
      ['Pielou', "E = H' / ln S  (Pielou 1966)"],
      ['Sørensen', 'IS = 2c / (a + b) × 100%  (Sørensen 1948)'],
      ['Morisita-Horn', 'C_MH = 2 Σ aᵢbᵢ / [(dₐ + d_b) Nₐ N_b], d = Σnᵢ²/N²  (Morisita 1959; Horn 1966)'],
      ['INP', 'INP = KR + FR + DR (tiang/pohon, maks. 300%); KR + FR (semai/pancang, maks. 200%)  (Curtis & McIntosh 1951; Soerianegara & Indrawan 2005)'],
      ['Struktur tegakan', 'N/ha kelas = Σ_tingkat n_kelas,tingkat / luas sampel tingkat (koreksi plot bersarang)'],
      ['', ''],
      ['KATEGORI', "H': <1 Rendah · 1–3 Sedang · >3 Tinggi | E: ≤0,30 Rendah · ≤0,60 Sedang · >0,60 Tinggi | Dmg: <2,5 Rendah · 2,5–4 Sedang · >4 Tinggi | IS: <25 Sangat Rendah · <50 Rendah-Sedang · <75 Tinggi · ≥75 Sangat Tinggi"],
      ['KEPUTUSAN INP', 'Beda stratum (tipe ekosistem): selalu dipisah. Stratum sama, beda lokasi: gabung bila IS ≥ ' + R.pooling.IS + '%, Morisita-Horn ≥ ' + R.pooling.MH + ', tiap lokasi ≥ ' + R.pooling.minPlots + ' plot.'],
      ['ATURAN DATA', 'Mati = kolom status/nama lokal mengandung "mati"/"dead" atau nama ilmiah diawali "mati"/"pohon mati". Plot kosong = nama ilmiah kosong & DBH = tinggi = 0 (plot tetap dihitung di N_plot). Nama ilmiah kosong lainnya = "Indet.". Satu plot = satu stratum.'],
      ['', ''],
      ['Catatan', 'File dibuat dengan mode "hitung ulang saat dibuka". Jika muncul pesan perlindungan (Protected View), klik Enable Editing agar rumus dihitung ulang. Arahkan kursor ke judul kolom bersegitiga merah untuk membaca catatan definisinya.']
    ];
    lines.forEach(function (l, i) {
      var a = wsReadme.getCell('A' + (3 + i)), b = wsReadme.getCell('B' + (3 + i));
      a.value = l[0]; b.value = l[1]; b.alignment = { wrapText: true, vertical: 'top' }; a.alignment = { vertical: 'top' };
      if (/^[A-Z ()]+$/.test(l[0]) && l[0]) a.font = { bold: true, color: { argb: COL.tealDark } }; else a.font = { bold: true };
    });
    wsReadme.getColumn(1).width = 30; wsReadme.getColumn(2).width = 130;
    var legendRow = 3 + lines.length + 1;
    label(wsReadme.getCell('A' + legendRow), X('Legenda warna', 'Colour legend'));
    inputCell(wsReadme.getCell('B' + legendRow), X('Kuning = sel input yang boleh diubah', 'Yellow = editable input cells'));
    hdr(wsReadme.getCell('B' + (legendRow + 1))); wsReadme.getCell('B' + (legendRow + 1)).value = X('Hitam = judul kolom data · Hijau evergreen = judul & kolom bantu berumus di raw_data', 'Black = data column headers · Evergreen = titles & formula helper columns in raw_data');
    wsReadme.getCell('B' + (legendRow + 2)).value = X('Teks merah di raw_data = baris yang dikeluarkan dari analisis (mati / plot kosong) · Hijau muda di raw_data!D = stratum yang dibakukan dari nilai CSV',
      'Red text in raw_data = rows excluded from the analysis (dead / empty plot) · Light green in raw_data!D = stratum standardised from the CSV value');
    wsReadme.getCell('B' + (legendRow + 2)).font = { color: { argb: 'FF9C0006' } };
    if (images.logo) {
      var lid = wb.addImage({ base64: images.logo.dataUrl, extension: 'png' });
      wsReadme.addImage(lid, { tl: { col: 2.2, row: 1 }, ext: { width: 110, height: 110 } });
    }
    return wb;
  }

  return { build: build, APP: APP };
});
