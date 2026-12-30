/*!
 * EBONI — Every Branch Of Nature, Indexed
 * engine.js : mesin perhitungan analisis vegetasi (v0.0 dev-07)
 *
 * Semua aturan di file ini DICERMINKAN 1:1 oleh rumus Excel di export.js,
 * sehingga angka di dashboard = angka hasil rekalkulasi di file XLSX.
 * Berjalan di browser (window.EBONI_ENGINE) maupun Node (module.exports).
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./i18n.js'));
  else root.EBONI_ENGINE = factory(root.EBONI_I18N);
})(typeof self !== 'undefined' ? self : this, function (I18N) {
  'use strict';
  // dev-07: bahasa global. lang opsional ('id' | 'en'); bila kosong memakai bahasa antarmuka saat ini (I18N.lang).
  function LG(lang) { return (lang || (I18N && I18N.lang)) === 'en' ? 'en' : 'id'; }
  function T(lang, id, en) { return LG(lang) === 'en' ? en : id; }

  var LEVELS = ['Semai', 'Pancang', 'Tiang', 'Pohon'];
  var LEVEL_USES_DR = { Semai: false, Pancang: false, Tiang: true, Pohon: true };

  // dev-04: bentuk plot bersarang bisa dipilih. plotSize berarti jari-jari r [m] (lingkaran),
  // sisi s [m] (persegi), atau luas langsung [m²] (mis. persegi panjang p × l).
  var PLOT_SHAPES = {
    circle: { label: 'Lingkaran', name: 'lingkaran bersarang', sym: 'r', unit: 'm', sizeLabel: 'Jari-jari r', formula: 'π × r²' },
    square: { label: 'Persegi', name: 'persegi bersarang', sym: 's', unit: 'm', sizeLabel: 'Sisi s', formula: 's × s' },
    area: { label: 'Luas (m²)', name: 'bersarang dengan luas ditentukan', sym: 'A', unit: 'm²', sizeLabel: 'Luas A', formula: 'A' }
  };
  // dev-07: padanan Inggris untuk teks PLOT_SHAPES (label, name, sizeLabel). Pakai plotShape(shape, lang).
  var PLOT_SHAPES_EN = {
    circle: { label: 'Circle', name: 'nested circular', sizeLabel: 'Radius r' },
    square: { label: 'Square', name: 'nested square', sizeLabel: 'Side s' },
    area: { label: 'Area (m²)', name: 'nested with specified area', sizeLabel: 'Area A' }
  };
  function plotShape(shape, lang) {
    var b = PLOT_SHAPES[shape]; if (!b) return b;
    var o = {}; Object.keys(b).forEach(function (k) { o[k] = b[k]; });
    if (LG(lang) === 'en') { var e = PLOT_SHAPES_EN[shape]; Object.keys(e).forEach(function (k) { o[k] = e[k]; }); }
    return o;
  }
  var PLOT_PRESETS = {
    circle: { Semai: 1.13, Pancang: 2.82, Tiang: 5.64, Pohon: 11.29 },
    square: { Semai: 2, Pancang: 5, Tiang: 10, Pohon: 20 },
    area: { Semai: 4, Pancang: 25, Tiang: 100, Pohon: 400 }
  };
  var DEFAULT_PARAMS = {
    plotShape: 'circle',
    plotSize: { Semai: 1.13, Pancang: 2.82, Tiang: 5.64, Pohon: 11.29 },
    semaiMaxHeight: 1.5, // m  : DBH kosong & tinggi < 1,5 m -> Semai ; >= 1,5 m -> Pancang
    pancangMinDbh: 2,    // cm : 0 < DBH < 2 -> Semai ; 2 <= DBH < 10 -> Pancang (dev-04)
    tiangMinDbh: 10,     // cm : 10 <= DBH < 20 -> Tiang
    pohonMinDbh: 20,     // cm : DBH >= 20 -> Pohon
    dbhWarn: 95,         // cm : DBH ekstrem -> cek kemungkinan keliling (CBH)
    heightWarn: 60       // m
  };

  // ---------- Kolom ----------
  // dev-02: 7 kolom wajib (urutan sesuai template). Header "family" tetap diterima sebagai alias "famili".
  var REQUIRED = ['plot_id', 'lokasi', 'stratum', 'nama_ilmiah', 'famili', 'dbh_cm', 'height_m'];
  var OPTIONAL = ['nama_lokal', 'status', 'tutupan_lahan', 'tingkat', 'iucn', 'cites', 'p106'];
  var ALIASES = {
    plot_id: ['plot_id', 'plot', 'plotid', 'id_plot', 'no_plot', 'kode_plot', 'nomor_plot'],
    lokasi: ['lokasi', 'location', 'site', 'lokasi_plot', 'kelompok', 'group', 'kelompok_lanskap', 'lanskap', 'desa'],
    stratum: ['stratum', 'strata', 'tipe_ekosistem', 'ekosistem', 'kelas_stratum', 'stratum_vegetasi', 'tipe_vegetasi'],
    nama_ilmiah: ['nama_ilmiah', 'scientific_name', 'nama_latin', 'species', 'spesies', 'species_name', 'nama_jenis', 'jenis_ilmiah'],
    famili: ['famili', 'family', 'suku', 'family_name', 'familia'],
    dbh_cm: ['dbh_cm', 'dbh', 'diameter_cm', 'diameter', 'dbh_centimeter'],
    height_m: ['height_m', 'tinggi_m', 'height', 'tinggi', 'tinggi_total_m', 'total_height_m', 'tinggi_total'],
    nama_lokal: ['nama_lokal', 'local_name', 'common_name', 'vernacular_name', 'nama_daerah', 'nama_lokal_daerah', 'nama_umum'],
    status: ['status', 'status_hidup', 'kondisi', 'status_pohon_hidup_mati', 'hidup_mati'],
    tingkat: ['tingkat', 'vegetation_level', 'tingkat_vegetasi', 'tingkat_pertumbuhan', 'growth_stage', 'growth_level', 'fase_pertumbuhan', 'level_vegetasi'],
    // dev-05: status konservasi boleh dibawa di data sendiri (dipakai bila tidak ada pustaka, dan mengalahkan pustaka bila terisi)
    iucn: ['iucn', 'status_iucn', 'iucn_status', 'iucn_category', 'kategori_iucn', 'iucn_red_list', 'redlist', 'red_list', 'iucn_2024', 'iucn_2025'],
    cites: ['cites', 'status_cites', 'cites_appendix', 'cites_listing', 'apendiks_cites', 'appendix_cites', 'lampiran_cites'],
    p106: ['p106', 'p_106', 'p106_2018', 'p_106_2018', 'p_106_menlhk_setjen_kum_1_12_2018', 'status_p106', 'status_perlindungan', 'dilindungi', 'protected', 'permen_lhk_p106'],
    tutupan_lahan: ['tutupan_lahan', 'tutupan', 'land_cover', 'penutupan_lahan', 'tipe_hutan', 'keterangan_tutupan']
  };

  // ---------- Stratum baku (dev-02) ----------
  // forest: true = ekosistem hutan (INP 4 tingkat bermakna penuh). Urutan = urutan tampil.
  var STRATA = [
    { name: 'Hutan Lahan Kering', code: 'HLK', forest: true },
    { name: 'Hutan Rawa', code: 'HR', forest: true },
    { name: 'Hutan Mangrove', code: 'HM', forest: true },
    { name: 'Semak/Belukar', code: 'SB', forest: false },
    { name: 'Semak/Belukar Rawa', code: 'SBR', forest: false },
    { name: 'Perkebunan Campuran', code: 'PC', forest: false },
    { name: 'Lahan Terbuka', code: 'LT', forest: false }
  ];
  var STRATUM_ALIAS_HELP = 'Mis. "Hutan Rawa Sekunder" → Hutan Rawa, "HLKS" → Hutan Lahan Kering, "Belukar Rawa" → Semak/Belukar Rawa, "Karet Campuran" → Perkebunan Campuran.';
  var STRATUM_ALIAS_HELP_EN = 'E.g. "Hutan Rawa Sekunder" → Swamp Forest (Hutan Rawa), "HLKS" → Dryland Forest (Hutan Lahan Kering), "Belukar Rawa" → Swamp Shrubland (Semak/Belukar Rawa), "Karet Campuran" → Mixed Plantation (Perkebunan Campuran).';
  function stratumAliasHelp(lang) { return T(lang, STRATUM_ALIAS_HELP, STRATUM_ALIAS_HELP_EN); }
  // Mengembalikan { name, how: 'baku' | 'alias' | 'tidak_baku' | 'kosong' }
  function normStratum(v) {
    var raw = String(v == null ? '' : v).trim();
    if (raw === '') return { name: '(Tanpa Stratum)', how: 'kosong' };
    var t = raw.toLowerCase().replace(/[\/\-_,.]+/g, ' ').replace(/\s+/g, ' ').trim();
    for (var i = 0; i < STRATA.length; i++) {
      if (t === STRATA[i].name.toLowerCase().replace(/\//g, ' ') || t === STRATA[i].code.toLowerCase()) return { name: STRATA[i].name, how: 'baku' };
    }
    var rules = [
      // Urutan penting: aturan yang lebih spesifik di atas.
      [/mangrove|bakau|nipah|nypa/, 'Hutan Mangrove'],
      [/(semak|belukar|shrub|bush).*(rawa|swamp|gambut)|(rawa|swamp|gambut).*(semak|belukar|shrub)|^sbr$/, 'Semak/Belukar Rawa'],
      [/semak|belukar|shrub|bush/, 'Semak/Belukar'],
      [/perkebunan|kebun|karet|agroforest|campuran|tembawang|pertanian|^pk$/, 'Perkebunan Campuran'],
      [/rawa|swamp|gambut|peat|^hrp?s?$|^hrg$/, 'Hutan Rawa'],
      [/lahan kering|dataran rendah|pegunungan|dryland|upland|dipterocarp|kerangas|heath|^hlk[ps]?$|^hdk[ps]?$/, 'Hutan Lahan Kering'],
      [/terbuka|open land|tanah kosong|bekas tebang|savana|padang/, 'Lahan Terbuka']
    ];
    for (var j = 0; j < rules.length; j++) if (rules[j][0].test(t)) return { name: rules[j][1], how: 'alias' };
    return { name: raw, how: 'tidak_baku' };
  }
  function stratumIndex(name) {
    for (var i = 0; i < STRATA.length; i++) if (STRATA[i].name === name) return i;
    return STRATA.length;
  }
  function stratumInfo(name) {
    for (var i = 0; i < STRATA.length; i++) if (STRATA[i].name === name) return STRATA[i];
    return { name: name, code: 'X', forest: false, nonStandard: true };
  }

  function normHeader(s) {
    return String(s == null ? '' : s).replace(/^﻿/, '').trim().toLowerCase()
      .replace(/[\s\-\.\/]+/g, '_').replace(/[()\[\]]/g, '').replace(/_+/g, '_').replace(/^_|_$/g, '');
  }

  function mapHeaders(headers) {
    var map = {}, used = {};
    var normed = headers.map(normHeader);
    Object.keys(ALIASES).forEach(function (key) {
      var al = ALIASES[key];
      for (var i = 0; i < normed.length; i++) {
        if (used[i]) continue;
        if (al.indexOf(normed[i]) >= 0) { map[key] = i; used[i] = true; break; }
      }
    });
    var missing = REQUIRED.filter(function (k) { return map[k] === undefined; });
    return { map: map, missing: missing, headers: headers };
  }

  // ---------- CSV ----------
  function detectDelimiter(text) {
    var line = '', inQ = false;
    for (var i = 0; i < text.length; i++) {
      var ch = text[i];
      if (ch === '"') inQ = !inQ;
      if (!inQ && (ch === '\n' || ch === '\r')) break;
      line += ch;
    }
    var best = ',', bestN = -1;
    [',', ';', '\t', '|'].forEach(function (d) {
      var n = 0, q = false;
      for (var j = 0; j < line.length; j++) { if (line[j] === '"') q = !q; else if (!q && line[j] === d) n++; }
      if (n > bestN) { bestN = n; best = d; }
    });
    return best;
  }

  function parseCSV(text) {
    text = String(text || '').replace(/^﻿/, '');
    var delim = detectDelimiter(text);
    var rows = [], row = [], field = '', inQ = false, i = 0, n = text.length;
    while (i < n) {
      var ch = text[i];
      if (inQ) {
        if (ch === '"') {
          if (text[i + 1] === '"') { field += '"'; i += 2; continue; }
          inQ = false; i++; continue;
        }
        field += ch; i++; continue;
      }
      if (ch === '"') { inQ = true; i++; continue; }
      if (ch === delim) { row.push(field); field = ''; i++; continue; }
      if (ch === '\r') { i++; continue; }
      if (ch === '\n') { row.push(field); rows.push(row); row = []; field = ''; i++; continue; }
      field += ch; i++;
    }
    if (field !== '' || row.length) { row.push(field); rows.push(row); }
    rows = rows.filter(function (r) { return r.some(function (c) { return String(c).trim() !== ''; }); });
    return { delimiter: delim, header: rows[0] || [], rows: rows.slice(1) };
  }

  // Teks bersih: NBSP/tab -> spasi, spasi ganda dirapatkan (setara TRIM Excel).
  // Karakter wildcard COUNTIFS (* ? ~) dibuang agar kriteria Excel = pencocokan persis.
  function cleanText(v) {
    return String(v == null ? '' : v).replace(/[ \t\r\n]/g, ' ').replace(/[*?~]/g, '').replace(/ +/g, ' ').trim()
      .replace(/^[=<>]+/, '');
  }

  function parseNum(v) {
    if (v == null) return NaN;
    if (typeof v === 'number') return v;
    var s = String(v).trim().replace(/\s/g, '');
    if (s === '') return NaN;
    if (s.indexOf(',') >= 0 && s.indexOf('.') >= 0) {
      if (s.lastIndexOf(',') > s.lastIndexOf('.')) s = s.replace(/\./g, '').replace(',', '.');
      else s = s.replace(/,/g, '');
    } else if (s.indexOf(',') >= 0) s = s.replace(',', '.');
    if (!/^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(s)) return NaN;
    return parseFloat(s);
  }

  // ---------- Aturan baris (cermin rumus Excel) ----------
  function isNameBlank(t) {
    var u = t.toUpperCase();
    return t === '' || t === '0' || t === '-' || u === 'NA' || u === 'N/A' || u === '#N/A';
  }
  function hasCI(hay, needle) { return String(hay).toLowerCase().indexOf(needle) >= 0; }

  function classifyStatus(r) {
    var nm = r.nama_ilmiah.toLowerCase();
    var dead = hasCI(r.status, 'mati') || hasCI(r.status, 'dead') || hasCI(r.nama_lokal, 'mati') ||
      nm.slice(0, 4) === 'mati' || nm.slice(0, 4) === 'dead' || nm.slice(0, 10) === 'pohon mati' || nm.slice(0, 11) === 'anakan mati';
    if (dead) return 'Mati';
    var d = isFinite(r.dbh) ? r.dbh : 0, h = isFinite(r.height) ? r.height : 0;
    if (isNameBlank(r.nama_ilmiah) && d <= 0 && h <= 0) return 'Plot Kosong';
    return 'Hidup';
  }

  // dev-05: pembakuan nilai status konservasi dari teks bebas
  var IUCN_WORDS = { 'extinct': 'EX', 'punah': 'EX', 'extinct in the wild': 'EW', 'punah di alam': 'EW', 'critically endangered': 'CR', 'kritis': 'CR', 'endangered': 'EN', 'genting': 'EN',
    'vulnerable': 'VU', 'rentan': 'VU', 'near threatened': 'NT', 'hampir terancam': 'NT', 'least concern': 'LC', 'risiko rendah': 'LC', 'data deficient': 'DD', 'kurang data': 'DD', 'not evaluated': 'NE', 'belum dievaluasi': 'NE' };
  function normIUCN(v) {
    var t = String(v || '').trim(); if (!t) return '';
    var u = t.toUpperCase().replace(/[^A-Z]/g, '');
    if (/^(EX|EW|CR|EN|VU|NT|LC|DD|NE)$/.test(u)) return u;
    if (/^(LRCD|LRNT)$/.test(u)) return 'NT'; if (u === 'LRLC') return 'LC';
    var w = t.toLowerCase().replace(/\s*\(.*\)\s*/g, '').replace(/[_\-]+/g, ' ').replace(/\s+/g, ' ').trim();
    return IUCN_WORDS[w] || '';
  }
  function normP106(v) {
    var t = String(v || '').trim().toLowerCase(); if (!t || t === '-' || t === 'na' || t === 'n/a') return '';
    if (/^(p|ya|y|yes|true|1|dilindungi|protected|lindung)$/.test(t)) return 'P';
    if (/^(np|tidak|t|no|n|false|0|tidak dilindungi|not protected|tdl)$/.test(t)) return 'NP';
    return '';
  }
  function normCites(v) { var a = citesApp(v); return a ? 'App.' + a : (String(v || '').trim() ? 'NA' : ''); }

  function speciesClean(r) {
    if (isNameBlank(r.nama_ilmiah)) return r.nama_lokal === '' ? 'Indet.' : 'Indet. (' + r.nama_lokal + ')';
    return r.nama_ilmiah;
  }

  // dev-04: Semai 0 < DBH < pancangMinDbh; Pancang pancangMinDbh <= DBH < tiangMinDbh; Tiang < pohonMinDbh; Pohon >= pohonMinDbh.
  // DBH kosong/0 (semai tidak diukur diameternya) tetap memakai batas tinggi.
  function levelOf(r, P) {
    if (!r.include) return '-';
    var d = isFinite(r.dbh) ? r.dbh : 0, h = isFinite(r.height) ? r.height : 0;
    if (d <= 0) return h >= P.semaiMaxHeight ? 'Pancang' : 'Semai';
    if (d < P.pancangMinDbh) return 'Semai';
    if (d < P.tiangMinDbh) return 'Pancang';
    if (d < P.pohonMinDbh) return 'Tiang';
    return 'Pohon';
  }

  function mergeParams(p) {
    p = p || {};
    var out = JSON.parse(JSON.stringify(DEFAULT_PARAMS));
    if (PLOT_SHAPES[p.plotShape]) { out.plotShape = p.plotShape; out.plotSize = JSON.parse(JSON.stringify(PLOT_PRESETS[p.plotShape])); }
    var size = p.plotSize || (p.radius && !p.plotSize ? p.radius : null); // 'radius' = parameter lama (dev-01..03), berarti lingkaran
    if (p.radius && !p.plotSize && !p.plotShape) out.plotShape = 'circle';
    if (size) Object.keys(size).forEach(function (l) { if (isFinite(size[l]) && size[l] > 0) out.plotSize[l] = +size[l]; });
    Object.keys(p).forEach(function (k) {
      if (k === 'radius' || k === 'plotSize' || k === 'plotShape') return;
      if (isFinite(p[k])) out[k] = +p[k];
    });
    return out;
  }
  // Luas satu sub-plot [m²] untuk satu tingkat
  function plotArea(P, L) {
    var v = P.plotSize[L];
    return P.plotShape === 'square' ? v * v : (P.plotShape === 'area' ? v : Math.PI * v * v);
  }
  // Teks ukuran plot, mis. "r = 1,13 m (4,0 m²)", "10 × 10 m (100 m²)", "400 m²"
  function plotDesc(P, L, dec, lang) {
    var v = P.plotSize[L], a = fmt(plotArea(P, L), dec == null ? 1 : dec, lang);
    if (P.plotShape === 'square') return fmt(v, v % 1 ? 2 : 0, lang) + ' × ' + fmt(v, v % 1 ? 2 : 0, lang) + ' m (' + a + ' m²)';
    if (P.plotShape === 'area') return a + ' m²';
    return 'r = ' + fmt(v, 2, lang) + ' m (' + a + ' m²)';
  }
  // Pemeriksaan parameter sebelum dihitung: error = tidak bisa dihitung, warning = dihitung tetapi perlu dicek.
  function checkParams(p, lang) {
    var P = mergeParams(p), out = [], raw = p || {}, en = LG(lang) === 'en';
    var size = raw.plotSize || {};
    var lv = function (L) { return en ? I18N.term(L, 'en') : L; };
    LEVELS.forEach(function (L) { if (size[L] != null && !(isFinite(size[L]) && size[L] > 0)) out.push({ level: 'error', msg: en ? lv(L) + ' plot size must be a number greater than 0.' : 'Ukuran plot ' + L + ' harus angka lebih dari 0.' }); });
    ['pancangMinDbh', 'tiangMinDbh', 'pohonMinDbh', 'semaiMaxHeight'].forEach(function (k) { if (raw[k] != null && !(isFinite(raw[k]) && raw[k] > 0)) out.push({ level: 'error', msg: en ? 'Threshold ' + k + ' must be a number greater than 0.' : 'Ambang ' + k + ' harus angka lebih dari 0.' }); });
    if (!(P.pancangMinDbh < P.tiangMinDbh && P.tiangMinDbh < P.pohonMinDbh)) out.push({ level: 'error', msg: en
      ? 'DBH thresholds must be in ascending order (sapling limit < pole limit < tree limit). Current values: sapling ' + fmt(P.pancangMinDbh, 1, lang) + ' cm, pole ' + fmt(P.tiangMinDbh, 1, lang) + ' cm, tree ' + fmt(P.pohonMinDbh, 1, lang) + ' cm.'
      : 'Ambang DBH harus berurutan naik (batas pancang < batas tiang < batas pohon). Sekarang: pancang ' + fmt(P.pancangMinDbh, 1, lang) + ' cm, tiang ' + fmt(P.tiangMinDbh, 1, lang) + ' cm, pohon ' + fmt(P.pohonMinDbh, 1, lang) + ' cm.' });
    for (var i = 1; i < LEVELS.length; i++) if (plotArea(P, LEVELS[i]) < plotArea(P, LEVELS[i - 1])) out.push({ level: 'warning', msg: en
      ? 'The ' + lv(LEVELS[i]).toLowerCase() + ' plot (' + fmt(plotArea(P, LEVELS[i]), 1, lang) + ' m²) is smaller than the ' + lv(LEVELS[i - 1]).toLowerCase() + ' plot (' + fmt(plotArea(P, LEVELS[i - 1]), 1, lang) + ' m²). In a nested plot design, plots for larger growth levels are usually larger.'
      : 'Plot ' + LEVELS[i] + ' (' + fmt(plotArea(P, LEVELS[i]), 1, lang) + ' m²) lebih kecil dari plot ' + LEVELS[i - 1] + ' (' + fmt(plotArea(P, LEVELS[i - 1]), 1, lang) + ' m²). Pada plot bersarang, plot tingkat yang lebih besar biasanya lebih luas.' });
    return out;
  }
  // Kriteria tingkat sebagai teks (dipakai dashboard, DOCX, XLSX)
  function levelCriteria(P, L, short, lang) {
    var d = function (x) { return fmt(x, x % 1 ? 1 : 0, lang); }, h = fmt(P.semaiMaxHeight, 1, lang);
    var c = {
      Semai: '0 < DBH < ' + d(P.pancangMinDbh) + ' cm' + (short ? '' : T(lang, ' (atau DBH kosong & tinggi < ', ' (or blank DBH & height < ') + h + ' m)'),
      Pancang: d(P.pancangMinDbh) + ' ≤ DBH < ' + d(P.tiangMinDbh) + ' cm' + (short ? '' : T(lang, ' (atau DBH kosong & tinggi ≥ ', ' (or blank DBH & height ≥ ') + h + ' m)'),
      Tiang: d(P.tiangMinDbh) + ' ≤ DBH < ' + d(P.pohonMinDbh) + ' cm',
      Pohon: 'DBH ≥ ' + d(P.pohonMinDbh) + ' cm'
    };
    return c[L];
  }
  // Nilai kolom "tingkat" di data (opsional) -> nama tingkat baku
  function normLevel(v) {
    var t = String(v || '').toLowerCase().trim();
    if (!t) return '';
    if (/^(semai|seedlings?|anakan)$/.test(t)) return 'Semai';
    if (/^(pancang|saplings?)$/.test(t)) return 'Pancang';
    if (/^(tiang|poles?)$/.test(t)) return 'Tiang';
    if (/^(pohon|trees?)$/.test(t)) return 'Pohon';
    return '?';
  }

  // ---------- Persiapan data ----------
  function prepare(parsed, params, lang) {
    var P = mergeParams(params), en = LG(lang) === 'en';
    var tr = function (id, e) { return en ? e : id; }, fm = function (x, d) { return fmt(x, d, lang); };
    var lv = function (L) { return en ? I18N.term(L, 'en') : L; };
    var hm = mapHeaders(parsed.header);
    if (hm.missing.length) return { ok: false, missing: hm.missing, headerMap: hm };
    var M = hm.map, hasLokasi = true;
    var records = [], issues = [];
    function issue(level, code, row, msg) { issues.push({ level: level, code: code, row: row, msg: msg }); }
    function get(cells, key) { return M[key] === undefined ? '' : cleanText(cells[M[key]]); }
    // Ejaan kanonik (huruf besar/kecil) untuk lokasi & plot: COUNTIFS Excel tidak peka huruf,
    // jadi "HD A" dan "hd a" diperlakukan sebagai satu lokasi di JS maupun Excel.
    var canonLok = {}, canonPlot = {}, canonStr = {};
    var plotStratum = {}, aliasSeen = {}, unknownSeen = {}, mixedSeen = {};
    var lvlChecked = 0, lvlDiff = [];
    function lineList(a) { return a.length > 6 ? a.slice(0, 6).join(', ') + ', … (' + a.length + tr(' baris)', ' rows)') : a.join(', '); }
    function canon(map, key, val) { var k = key.toLowerCase(); if (!(k in map)) map[k] = val; return map[k]; }

    parsed.rows.forEach(function (cells, idx) {
      var line = idx + 2;
      var r = {
        line: line,
        lokasi: get(cells, 'lokasi') || '(Tanpa Lokasi)',
        plot_id: get(cells, 'plot_id'),
        stratumInput: get(cells, 'stratum'),
        tutupan_lahan: get(cells, 'tutupan_lahan'),
        family: get(cells, 'famili'),
        nama_ilmiah: get(cells, 'nama_ilmiah'),
        nama_lokal: get(cells, 'nama_lokal'),
        status: get(cells, 'status'),
        levelData: get(cells, 'tingkat'),
        iucnData: normIUCN(get(cells, 'iucn')), citesData: M.cites === undefined ? '' : normCites(get(cells, 'cites')), p106Data: normP106(get(cells, 'p106')),
        dbhRaw: M.dbh_cm === undefined ? '' : String(cells[M.dbh_cm] == null ? '' : cells[M.dbh_cm]).trim(),
        heightRaw: M.height_m === undefined ? '' : String(cells[M.height_m] == null ? '' : cells[M.height_m]).trim()
      };
      if (r.plot_id === '') { issue('error', 'PLOT_KOSONG', line, tr('plot_id kosong. Baris tidak ikut dihitung.', 'plot_id is blank. The row is excluded from the analysis.')); return; }
      r.lokasi = canon(canonLok, r.lokasi, r.lokasi);
      r.plot_id = canon(canonPlot, r.lokasi + '|' + r.plot_id, r.plot_id);
      // Stratum: dinormalkan ke daftar baku; satu plot = satu stratum (stratum baris pertama plot).
      var ns = normStratum(r.stratumInput), pk = r.lokasi + '|' + r.plot_id;
      if (ns.how === 'alias') (aliasSeen[r.stratumInput + ' → ' + ns.name] = aliasSeen[r.stratumInput + ' → ' + ns.name] || []).push(line);
      if (ns.how === 'tidak_baku') (unknownSeen[ns.name] = unknownSeen[ns.name] || []).push(line);
      if (ns.how === 'kosong') issue('warning', 'STRATUM_KOSONG', line, tr('Stratum kosong. Baris dicatat sebagai "(Tanpa Stratum)".', 'Stratum is blank. The row is recorded as "(No stratum)".'));
      ns.name = canon(canonStr, ns.name, ns.name);
      if (!(pk in plotStratum)) plotStratum[pk] = ns.name;
      else if (plotStratum[pk] !== ns.name) {
        (mixedSeen[pk] = mixedSeen[pk] || { first: plotStratum[pk], other: {}, lines: [] }).other[ns.name] = 1;
        mixedSeen[pk].lines.push(line);
      }
      r.stratumRow = ns.name;
      r.stratum = plotStratum[pk];
      r.dbh = parseNum(r.dbhRaw); r.height = parseNum(r.heightRaw);
      if (r.dbhRaw !== '' && !isFinite(r.dbh)) issue('warning', 'DBH_TEKS', line, 'dbh_cm "' + r.dbhRaw + tr('" bukan angka, dianggap kosong.', '" is not a number; treated as blank.'));
      if (r.heightRaw !== '' && !isFinite(r.height)) issue('warning', 'H_TEKS', line, 'height_m "' + r.heightRaw + tr('" bukan angka, dianggap kosong.', '" is not a number; treated as blank.'));
      if (isFinite(r.dbh) && r.dbh < 0) { issue('warning', 'DBH_NEG', line, tr('dbh_cm negatif (', 'dbh_cm is negative (') + r.dbh + tr('), dianggap kosong.', '); treated as blank.')); r.dbh = NaN; }
      if (isFinite(r.height) && r.height < 0) { issue('warning', 'H_NEG', line, tr('height_m negatif, dianggap kosong.', 'height_m is negative; treated as blank.')); r.height = NaN; }
      r.statusData = classifyStatus(r);
      r.include = r.statusData === 'Hidup';
      r.species = speciesClean(r);
      r.speciesKey = r.species.toLowerCase();
      r.level = levelOf(r, P);
      if (M.tingkat !== undefined && r.include && r.levelData !== '') {
        var ld = normLevel(r.levelData); lvlChecked++;
        if (ld !== r.level) lvlDiff.push({ line: line, data: r.levelData, eboni: r.level, dbh: r.dbh, h: r.height });
      }
      r.lbds = (r.include && isFinite(r.dbh) && r.dbh > 0) ? Math.PI * Math.pow(r.dbh / 100, 2) / 4 : 0;
      r.plotKey = r.lokasi + '|' + r.plot_id;
      if (r.include && isFinite(r.dbh) && r.dbh > P.dbhWarn) issue('warning', 'DBH_EKSTREM', line, 'DBH ' + fm(r.dbh, 1) + ' cm (' + r.species + ', plot ' + r.plot_id + ') > ' + P.dbhWarn + tr(' cm. Pastikan bukan keliling (CBH).', ' cm. Make sure this is not a circumference (CBH).'));
      if (r.include && isFinite(r.height) && r.height > P.heightWarn) issue('warning', 'H_EKSTREM', line, tr('Tinggi ', 'Height ') + r.height + ' m > ' + P.heightWarn + ' m (' + r.species + ').');
      if (r.include && isNameBlank(r.nama_ilmiah)) issue('info', 'INDET', line, tr('Nama ilmiah kosong. Dicatat sebagai "', 'Scientific name is blank. Recorded as "') + r.species + '".');
      if (r.include && r.family === '' && !isNameBlank(r.nama_ilmiah)) issue('info', 'FAMILY_KOSONG', line, tr('Family kosong untuk ', 'Family is blank for ') + r.species + '.');
      records.push(r);
    });

    // Ringkasan isu stratum (satu isu per nilai, bukan per baris)
    Object.keys(aliasSeen).forEach(function (k) {
      issue('info', 'STRATUM_ALIAS', aliasSeen[k][0], en
        ? 'Stratum "' + k.split(' → ')[0] + '" was standardised to "' + I18N.term(k.split(' → ')[1], 'en') + '" (' + aliasSeen[k].length + (aliasSeen[k].length === 1 ? ' row; row ' : ' rows; rows ') + lineList(aliasSeen[k]) + ').'
        : 'Stratum "' + k.replace(' → ', '" dibakukan menjadi "') + '" (' + aliasSeen[k].length + ' baris; baris ' + lineList(aliasSeen[k]) + ').');
    });
    Object.keys(unknownSeen).forEach(function (k) {
      issue('warning', 'STRATUM_TIDAK_BAKU', unknownSeen[k][0], en
        ? 'Stratum "' + k + '" is not in the standard list (' + STRATA.map(function (s) { return I18N.term(s.name, 'en'); }).join('; ') + '). It is still analysed as a separate stratum (' + unknownSeen[k].length + (unknownSeen[k].length === 1 ? ' row).' : ' rows).')
        : 'Stratum "' + k + '" tidak ada di daftar baku (' + STRATA.map(function (s) { return s.name; }).join('; ') + '). Tetap dianalisis sebagai stratum tersendiri (' + unknownSeen[k].length + ' baris).');
    });
    Object.keys(mixedSeen).forEach(function (pk) {
      var m = mixedSeen[pk], p = pk.split('|');
      issue('warning', 'STRATUM_PLOT_CAMPUR', m.lines[0], en
        ? 'Plot ' + p[1] + ' (' + I18N.term(p[0], 'en') + ') contains >1 stratum (' + [m.first].concat(Object.keys(m.other)).map(function (x) { return I18N.term(x, 'en'); }).join(', ') + '). Each plot may have only one stratum; "' + I18N.term(m.first, 'en') + '" (the stratum of its first row) is used for the whole plot. Differing rows: ' + lineList(m.lines) + '.'
        : 'Plot ' + p[1] + ' (' + p[0] + ') berisi >1 stratum (' + [m.first].concat(Object.keys(m.other)).join(', ') + '). Satu plot hanya boleh satu stratum; dipakai "' + m.first + '" (stratum baris pertama) untuk seluruh plot. Baris berbeda: ' + lineList(m.lines) + '.');
    });

    // dev-04: bandingkan kolom tingkat di data (bila ada) dengan tingkat menurut ambang DBH
    if (lvlChecked) {
      if (!lvlDiff.length) issue('info', 'TINGKAT_COCOK', null, en
        ? 'The growth-level column in the data ("' + parsed.header[M.tingkat] + '") matches the EBONI DBH-threshold levels 100% (' + lvlChecked + ' rows of live individuals).'
        : 'Kolom tingkat di data ("' + parsed.header[M.tingkat] + '") cocok 100% dengan tingkat menurut ambang DBH EBONI (' + lvlChecked + ' baris individu hidup).');
      else if (en) issue('warning', 'TINGKAT_BEDA', lvlDiff[0].line, lvlDiff.length + ' of ' + lvlChecked + ' rows have a different growth level in column "' + parsed.header[M.tingkat] + '" than the EBONI DBH thresholds. Examples: ' +
        lvlDiff.slice(0, 4).map(function (d) { return 'row ' + d.line + ' states "' + d.data + '", EBONI: ' + lv(d.eboni) + ' (DBH ' + (isFinite(d.dbh) && d.dbh > 0 ? fm(d.dbh, 2) + ' cm' : 'blank, height ' + (isFinite(d.h) ? fm(d.h, 2) + ' m' : '–')) + ')'; }).join('; ') +
        '. EBONI uses the DBH thresholds under Parameters; change the thresholds if the data column is correct.');
      else issue('warning', 'TINGKAT_BEDA', lvlDiff[0].line, lvlDiff.length + ' dari ' + lvlChecked + ' baris punya tingkat berbeda antara kolom "' + parsed.header[M.tingkat] + '" dan ambang DBH EBONI. Contoh: ' +
        lvlDiff.slice(0, 4).map(function (d) { return 'baris ' + d.line + ' tertulis "' + d.data + '", EBONI: ' + d.eboni + ' (DBH ' + (isFinite(d.dbh) && d.dbh > 0 ? fmt(d.dbh, 2) + ' cm' : 'kosong, tinggi ' + (isFinite(d.h) ? fmt(d.h, 2) + ' m' : '–')) + ')'; }).join('; ') +
        '. EBONI memakai ambang DBH di Parameter; ubah ambangnya bila kolom data yang benar.');
    }

    // Konsistensi family per spesies
    var famBy = {};
    records.forEach(function (r) {
      if (!r.include || r.family === '' || isNameBlank(r.nama_ilmiah)) return;
      (famBy[r.speciesKey] = famBy[r.speciesKey] || {})[r.family] = 1;
    });
    Object.keys(famBy).forEach(function (k) {
      var fs = Object.keys(famBy[k]);
      if (fs.length > 1) issue('warning', 'FAMILY_BEDA', null, tr('Spesies "', 'Species "') + k + tr('" tercatat di >1 family: ', '" is recorded under >1 family: ') + fs.join(', ') + '.');
    });

    return { ok: true, params: P, headerMap: hm, hasLokasi: hasLokasi, records: records, issues: issues, delimiter: parsed.delimiter, lang: LG(lang) };
  }

  // ---------- Statistik ----------
  function shannon(counts) {
    var N = counts.reduce(function (a, b) { return a + b; }, 0), H = 0;
    if (N <= 0) return 0;
    counts.forEach(function (n) { if (n > 0) { var p = n / N; H -= p * Math.log(p); } });
    return H;
  }
  function pielou(H, S) { return S > 1 ? H / Math.log(S) : 0; }
  function margalef(S, N) { return N > 1 ? (S - 1) / Math.log(N) : 0; }
  function sorensen(a, b, c) { return (a + b) > 0 ? 2 * c / (a + b) * 100 : 0; }

  // Kategori — mengikuti dokumen referensi (Analisis_Ekologi_Komunitas_Hutan-v2)
  function catH(H) { return H < 1 ? 'Rendah' : (H <= 3 ? 'Sedang' : 'Tinggi'); }
  function catE(E) { return E <= 0.3 ? 'Rendah (Tertekan)' : (E <= 0.6 ? 'Sedang (Labil)' : 'Tinggi (Stabil)'); }
  function catDmg(D) { return D < 2.5 ? 'Rendah' : (D <= 4 ? 'Sedang' : 'Tinggi'); }
  function catIS(IS) { return IS < 25 ? 'Sangat Rendah' : (IS < 50 ? 'Rendah - Sedang' : (IS < 75 ? 'Tinggi' : 'Sangat Tinggi')); }

  function rankCompetition(vals) { // setara RANK() Excel (urutan menurun)
    return vals.map(function (v) { return 1 + vals.filter(function (w) { return w > v + 1e-12; }).length; });
  }

  function modeOf(arr) {
    var c = {}, best = '', bn = 0;
    arr.forEach(function (v) { if (v === '') return; c[v] = (c[v] || 0) + 1; if (c[v] > bn) { bn = c[v]; best = v; } });
    return best;
  }

  // ---------- Kemiripan komunitas ----------
  // Morisita-Horn (berbasis kelimpahan): 0 = tidak ada kesamaan, 1 = identik. a, b = {kunciSpesies: jumlah individu}
  function morisitaHorn(a, b) {
    var Na = 0, Nb = 0, sa2 = 0, sb2 = 0, sab = 0;
    Object.keys(a).forEach(function (k) { Na += a[k]; sa2 += a[k] * a[k]; if (b[k]) sab += a[k] * b[k]; });
    Object.keys(b).forEach(function (k) { Nb += b[k]; sb2 += b[k] * b[k]; });
    if (Na <= 0 || Nb <= 0) return null;
    var da = sa2 / (Na * Na), db = sb2 / (Nb * Nb);
    return 2 * sab / ((da + db) * Na * Nb);
  }
  // Ambang keputusan gabung/pisah (lihat 03_notes_version: evaluasi best practice)
  var POOLING = { IS: 50, MH: 0.5, minPlots: 3 };

  // ---------- Analisis ----------
  function analyze(prep, library, lang) {
    var P = prep.params, recs = prep.records;
    lang = LG(lang || prep.lang);
    library = library || {};
    var lokasiList = uniq(recs.map(function (r) { return r.lokasi; })).sort(localeSort);
    var stratumList = uniq(recs.map(function (r) { return r.stratum; }))
      .sort(function (a, b) { return (stratumIndex(a) - stratumIndex(b)) || localeSort(a, b); });
    var allName = (lokasiList.length === 1 && stratumList.length === 1) ? lokasiList[0] + ' · ' + stratumList[0] : 'Semua Data';
    var groups = [{ id: 'ALL', code: 'ALL', dim: 'all', field: null, name: allName, criteria: '*' }];
    if (lokasiList.length > 1) lokasiList.forEach(function (l, i) { groups.push({ id: 'L' + (i + 1), code: 'L' + (i + 1), dim: 'lokasi', field: 'lokasi', name: l, criteria: l }); });
    if (stratumList.length > 1) stratumList.forEach(function (s, i) { groups.push({ id: 'S' + (i + 1), code: 'S' + (i + 1), dim: 'stratum', field: 'stratum', name: s, criteria: s, info: stratumInfo(s) }); });

    // Info spesies global (family & nama lokal dari kemunculan pertama, cermin INDEX/MATCH Excel)
    var spInfo = {}, spOrder = [];
    recs.forEach(function (r) {
      if (!r.include) return;
      var s = spInfo[r.speciesKey];
      if (!s) { s = spInfo[r.speciesKey] = { key: r.speciesKey, name: r.species, family: r.family, nama_lokal: r.nama_lokal, firstLine: r.line, families: [], locals: [] }; spOrder.push(r.speciesKey); }
      s.families.push(r.family); s.locals.push(r.nama_lokal);
      (s.iucnD = s.iucnD || []).push(r.iucnData || ''); (s.citesD = s.citesD || []).push(r.citesData || ''); (s.p106D = s.p106D || []).push(r.p106Data || '');
    });
    spOrder.forEach(function (k) {
      var s = spInfo[k], lib = library[k] || null;
      if (s.family === '') s.family = modeOf(s.families) || (lib && lib.family) || '';
      if (s.nama_lokal === '') s.nama_lokal = modeOf(s.locals) || '';
      s.lib = lib;
    });

    var bins = [[0, 10], [10, 20], [20, 30], [30, 40], [40, 50], [50, Infinity]];

    function computeGroup(g, gRecs) {
      var plotKeys = uniq(gRecs.map(function (r) { return r.plotKey; }));
      var nPlot = plotKeys.length;
      var alive = gRecs.filter(function (r) { return r.include; });
      var levels = {};
      LEVELS.forEach(function (L) {
        var lr = alive.filter(function (r) { return r.level === L; });
        var size_ = P.plotSize[L], pArea = plotArea(P, L), plotHa = pArea / 10000, area = plotHa * nPlot;
        var map = {}, order = [];
        lr.forEach(function (r) {
          var m = map[r.speciesKey];
          if (!m) { m = map[r.speciesKey] = { key: r.speciesKey, ni: 0, plots: {}, lbds: 0 }; order.push(r.speciesKey); }
          m.ni++; m.plots[r.plotKey] = 1; m.lbds += r.lbds;
        });
        var rows = order.map(function (k) {
          var m = map[k], info = spInfo[k];
          return { key: k, name: info.name, family: info.family, nama_lokal: info.nama_lokal, ni: m.ni, nPlotSp: Object.keys(m.plots).length, lbds: m.lbds };
        });
        var useDR = LEVEL_USES_DR[L];
        var Ksum = 0, Fsum = 0, Dsum = 0, N = 0;
        rows.forEach(function (x) {
          x.K = area > 0 ? x.ni / area : 0; x.F = nPlot > 0 ? x.nPlotSp / nPlot : 0; x.D = area > 0 ? x.lbds / area : 0;
          Ksum += x.K; Fsum += x.F; Dsum += x.D; N += x.ni;
        });
        rows.forEach(function (x) {
          x.KR = Ksum > 0 ? x.K / Ksum * 100 : 0;
          x.FR = Fsum > 0 ? x.F / Fsum * 100 : 0;
          x.DR = useDR ? (Dsum > 0 ? x.D / Dsum * 100 : 0) : null;
          x.INP = x.KR + x.FR + (useDR ? x.DR : 0);
          x.pi = N > 0 ? x.ni / N : 0;
          x.lnpi = x.pi > 0 ? Math.log(x.pi) : 0;
          x.hComp = x.pi > 0 ? -x.pi * x.lnpi : 0;
        });
        rows.sort(function (a, b) { return (b.INP - a.INP) || (b.ni - a.ni) || localeSort(a.name, b.name); });
        var ranks = rankCompetition(rows.map(function (x) { return x.INP; }));
        rows.forEach(function (x, i) { x.rank = ranks[i]; x.no = i + 1; });
        var S = rows.length;
        var H = rows.reduce(function (a, x) { return a + x.hComp; }, 0);
        var E = pielou(H, S), Dmg = margalef(S, N);
        var filled = uniq(lr.map(function (r) { return r.plotKey; })).length;
        levels[L] = {
          level: L, useDR: useDR, shape: P.plotShape, size: size_, radius: P.plotShape === 'circle' ? size_ : null, plotArea: pArea, plotHa: plotHa, area: area, nPlot: nPlot, filledPlots: filled,
          rows: rows, S: S, N: N, Ktot: Ksum, Ftot: Fsum, Dtot: useDR ? Dsum : null, LBDStot: rows.reduce(function (a, x) { return a + x.lbds; }, 0),
          H: H, Hcat: catH(H), E: E, Ecat: catE(E), Dmg: Dmg, Dmgcat: catDmg(Dmg),
          dominant: S ? rows[0].name : '-', maxINP: S ? rows[0].INP : 0, maxINPpossible: useDR ? 300 : 200,
          lowINP: rows.filter(function (x) { return x.INP < 5; }).length
        };
      });

      // Semua tingkat digabung (komunitas)
      var cnt = {};
      alive.forEach(function (r) { cnt[r.speciesKey] = (cnt[r.speciesKey] || 0) + 1; });
      var counts = Object.keys(cnt).map(function (k) { return cnt[k]; });
      var Sall = counts.length, Nall = alive.length, Hall = shannon(counts);
      var overall = { S: Sall, N: Nall, H: Hall, Hcat: catH(Hall), E: pielou(Hall, Sall), Dmg: margalef(Sall, Nall) };
      overall.Ecat = catE(overall.E); overall.Dmgcat = catDmg(overall.Dmg);
      overall.families = uniq(alive.map(function (r) { return spInfo[r.speciesKey].family || '(Tanpa family)'; })).length;
      overall.speciesSet = Object.keys(cnt);

      // Komposisi family (semua tingkat)
      var fam = {};
      alive.forEach(function (r) {
        var f = spInfo[r.speciesKey].family || '(Tanpa family)';
        var o = fam[f] = fam[f] || { family: f, ni: 0, sp: {}, lbds: 0 };
        o.ni++; o.sp[r.speciesKey] = 1; o.lbds += r.lbds;
      });
      var families = Object.keys(fam).map(function (f) { var o = fam[f]; return { family: f, ni: o.ni, S: Object.keys(o.sp).length, lbds: o.lbds }; })
        .sort(function (a, b) { return (b.ni - a.ni) || (b.S - a.S) || localeSort(a.family, b.family); });

      // Struktur tegakan per kelas diameter, dikoreksi luas plot bersarang:
      // tiap individu dibagi luas sampel tingkatnya (N/ha = Σ_tingkat n_kelas,tingkat / luas_tingkat).
      var diam = bins.map(function (b) {
        var o = { label: b[1] === Infinity ? '≥ ' + b[0] : b[0] + '–' + b[1], lo: b[0], hi: b[1], n: 0, nByLevel: {}, nha: 0, ba: 0 };
        LEVELS.forEach(function (L) { o.nByLevel[L] = 0; });
        alive.forEach(function (r) {
          if (r.level === 'Semai' || !(isFinite(r.dbh) && r.dbh > 0 && r.dbh >= b[0] && r.dbh < b[1])) return;
          o.n++; o.nByLevel[r.level]++;
        });
        LEVELS.forEach(function (L) {
          if (L === 'Semai') return;
          var A = levels[L].area;
          if (A > 0 && o.nByLevel[L]) {
            o.nha += o.nByLevel[L] / A;
            o.ba += alive.filter(function (r) { return r.level === L && isFinite(r.dbh) && r.dbh >= b[0] && r.dbh < b[1] && r.dbh > 0; })
              .reduce(function (s, r) { return s + r.lbds; }, 0) / A;
          }
        });
        return o;
      });
      var diamTot = { n: diam.reduce(function (a, d) { return a + d.n; }, 0), nha: diam.reduce(function (a, d) { return a + d.nha; }, 0), ba: diam.reduce(function (a, d) { return a + d.ba; }, 0) };

      var deadN = gRecs.filter(function (r) { return r.statusData === 'Mati'; }).length;
      var emptyN = gRecs.filter(function (r) { return r.statusData === 'Plot Kosong'; }).length;
      return { group: g, nPlot: nPlot, plotKeys: plotKeys, levels: levels, overall: overall, families: families, diam: diam, diamTot: diamTot,
        rowsTotal: gRecs.length, alive: alive.length, dead: deadN, empty: emptyN,
        strata: uniq(gRecs.map(function (r) { return r.stratum; })).sort(function (a, b) { return stratumIndex(a) - stratumIndex(b) || localeSort(a, b); }),
        lokasi: uniq(gRecs.map(function (r) { return r.lokasi; })).sort(localeSort),
        tutupan: uniq(gRecs.map(function (r) { return r.tutupan_lahan; }).filter(Boolean)) };
    }

    var results = groups.map(function (g) {
      return computeGroup(g, recs.filter(function (r) { return g.criteria === '*' || r[g.field] === g.criteria; }));
    });

    // ---- Perbandingan komunitas: Sørensen (kehadiran) + Morisita-Horn (kelimpahan) ----
    function comparePair(A, B, nameA, nameB) {
      var setB = {}; B.overall.speciesSet.forEach(function (k) { setB[k] = 1; });
      var c = A.overall.speciesSet.filter(function (k) { return setB[k]; }).length;
      var na = A.overall.S, nb = B.overall.S, IS = (na > 0 && nb > 0) ? sorensen(na, nb, c) : null; // kelompok kosong -> tidak dibandingkan
      var byLevel = {};
      LEVELS.forEach(function (L) {
        var la = A.levels[L], lb = B.levels[L], ma = {}, mb = {};
        la.rows.forEach(function (x) { ma[x.key] = x.ni; }); lb.rows.forEach(function (x) { mb[x.key] = x.ni; });
        var cc = la.rows.filter(function (x) { return mb[x.key]; }).length;
        byLevel[L] = { na: la.S, nb: lb.S, c: cc, IS: (la.S > 0 && lb.S > 0) ? sorensen(la.S, lb.S, cc) : null, MH: morisitaHorn(ma, mb) };
      });
      var prim = null;
      ['Pohon', 'Tiang', 'Pancang', 'Semai'].some(function (L) { if (byLevel[L].na > 0 && byLevel[L].nb > 0) { prim = L; return true; } return false; });
      return { a: nameA, b: nameB, plotsA: A.nPlot, plotsB: B.nPlot, na: na, nb: nb, c: c, IS: IS, cat: IS == null ? '–' : catIS(IS),
        byLevel: byLevel, primaryLevel: prim, primaryMH: prim ? byLevel[prim].MH : null };
    }
    function decide(p, sameType) {
      var mh = p.primaryMH;
      var similar = p.IS != null && p.IS >= POOLING.IS && mh != null && mh >= POOLING.MH;
      p.similar = similar; p.sameType = sameType;
      p.decision = decisionText(p, lang);
      return p;
    }
    function pairsOf(list, sameType) {
      var out = [];
      for (var a = 0; a < list.length; a++) for (var b = a + 1; b < list.length; b++) {
        var p = comparePair(list[a].res, list[b].res, list[a].name, list[b].name);
        out.push(sameType == null ? p : decide(p, sameType));
      }
      return out;
    }
    function resOf(dim) { return results.filter(function (r) { return r.group.dim === dim; }).map(function (r) { return { name: r.group.name, res: r }; }); }
    var stratumPairs = pairsOf(resOf('stratum'), false);
    var groupPairs = pairsOf(resOf('lokasi'), null); // antar lokasi (campuran stratum) — informatif saja
    // Dalam stratum yang sama, antar lokasi: inilah tempat uji "gabung atau pisah" yang sah.
    var withinStratum = stratumList.map(function (s) {
      var cells = lokasiList.map(function (l) {
        var rr = recs.filter(function (r) { return r.stratum === s && r.lokasi === l; });
        return rr.length ? { name: l, res: computeGroup({ id: 'C', code: 'C', dim: 'cell', name: s + ' · ' + l, criteria: null }, rr) } : null;
      }).filter(Boolean);
      return { stratum: s, info: stratumInfo(s), cells: cells.map(function (c) { return { lokasi: c.name, nPlot: c.res.nPlot, S: c.res.overall.S, N: c.res.overall.N, res: c.res }; }),
        pairs: cells.length > 1 ? pairsOf(cells, true) : [] };
    });

    // Per plot
    var plotMap = {}, plotOrder = [];
    recs.forEach(function (r) {
      var p = plotMap[r.plotKey];
      if (!p) { p = plotMap[r.plotKey] = { key: r.plotKey, lokasi: r.lokasi, plot_id: r.plot_id, stratum: r.stratum, tutupan: r.tutupan_lahan, cnt: {}, N: 0, lbds: 0, dead: 0 }; plotOrder.push(r.plotKey); }
      if (r.include) { p.cnt[r.speciesKey] = (p.cnt[r.speciesKey] || 0) + 1; p.N++; p.lbds += r.lbds; }
      if (r.statusData === 'Mati') p.dead++;
    });
    var plots = plotOrder.map(function (k) {
      var p = plotMap[k], counts = Object.keys(p.cnt).map(function (s) { return p.cnt[s]; });
      var S = counts.length, H = shannon(counts);
      return { key: k, lokasi: p.lokasi, plot_id: p.plot_id, stratum: p.stratum, tutupan: p.tutupan, S: S, N: p.N, H: H, E: pielou(H, S), Dmg: margalef(S, p.N), lbds: p.lbds, dead: p.dead, species: Object.keys(p.cnt), counts: p.cnt };
    });
    var plotMatrix = plots.map(function (p) {
      return plots.map(function (q) {
        var c = p.species.filter(function (k) { return q.species.indexOf(k) >= 0; }).length;
        return sorensen(p.species.length, q.species.length, c);
      });
    });

    // Daftar spesies & status konservasi
    var speciesList = spOrder.map(function (k) {
      var s = spInfo[k], lib = s.lib || {};
      var byLevel = {}; LEVELS.forEach(function (L) { byLevel[L] = recs.filter(function (r) { return r.include && r.speciesKey === k && r.level === L; }).length; });
      var byLok = {}; lokasiList.forEach(function (l) { byLok[l] = recs.some(function (r) { return r.include && r.speciesKey === k && r.lokasi === l; }); });
      var byStr = {}; stratumList.forEach(function (st) { byStr[st] = recs.some(function (r) { return r.include && r.speciesKey === k && r.stratum === st; }); });
      // dev-05: kolom status di data (modus nilai terisi) mengalahkan pustaka
      var dI = modeOf(s.iucnD || []) || '', dC = modeOf(s.citesD || []) || '', dP = modeOf(s.p106D || []) || '';
      var iucn = dI || lib.iucn || '', cites = dC || lib.cites || '', p106 = dP || lib.p106 || '';
      var src = (dI || dC || dP) ? (s.lib ? 'data+pustaka' : 'data') : (s.lib ? 'pustaka' : '');
      return { key: k, name: s.name, citesApp: citesApp(cites), family: s.family, nama_lokal: s.nama_lokal || lib.nama_lokal || '', ni: LEVELS.reduce(function (a, L) { return a + byLevel[L]; }, 0),
        byLevel: byLevel, byLokasi: byLok, byStratum: byStr, iucn: iucn, cites: cites, p106: p106, inLibrary: !!src, statusSrc: src,
        rte: ['CR', 'EN', 'VU'].indexOf(iucn) >= 0 || /^app/i.test(cites) || p106 === 'P' };
    }).sort(function (a, b) { return localeSort(a.name, b.name); });

    var totals = {
      rows: recs.length, alive: recs.filter(function (r) { return r.include; }).length,
      dead: recs.filter(function (r) { return r.statusData === 'Mati'; }).length,
      empty: recs.filter(function (r) { return r.statusData === 'Plot Kosong'; }).length,
      plots: plots.length, species: spOrder.length, lokasi: lokasiList.length, strata: stratumList.length,
      families: uniq(spOrder.map(function (k) { return spInfo[k].family || '(Tanpa family)'; })).length
    };

    // Isu: stratum dengan plot sedikit
    var issues = prep.issues.slice();
    results.filter(function (r) { return r.group.dim === 'stratum'; }).forEach(function (r) {
      if (r.nPlot < POOLING.minPlots) issues.push({ level: 'warning', code: 'STRATUM_PLOT_SEDIKIT', row: null,
        msg: lang === 'en'
          ? 'Stratum "' + I18N.term(r.group.name, 'en') + '" has only ' + r.nPlot + (r.nPlot === 1 ? ' plot' : ' plots') + '. Its diversity indices and IVI are not yet representative (≥ ' + POOLING.minPlots + ' plots per stratum are recommended, ideally until the species–area curve levels off).'
          : 'Stratum "' + r.group.name + '" hanya ' + r.nPlot + ' plot. Indeks keanekaragaman dan INP-nya belum representatif (disarankan ≥ ' + POOLING.minPlots + ' plot per stratum, idealnya sampai kurva spesies–area melandai).' });
    });

    var statusInfo = { libSize: Object.keys(library).length, fromData: speciesList.filter(function (x) { return /data/.test(x.statusSrc); }).length,
      fromLib: speciesList.filter(function (x) { return /pustaka/.test(x.statusSrc); }).length, known: speciesList.filter(function (x) { return x.inLibrary; }).length,
      dataCols: ['iucn', 'cites', 'p106'].filter(function (k) { return prep.headerMap && prep.headerMap.map[k] !== undefined; }) };
    return { lang: lang, statusInfo: statusInfo, params: P, groups: groups, results: results, groupPairs: groupPairs, stratumPairs: stratumPairs, withinStratum: withinStratum, pooling: POOLING,
      plots: plots, plotMatrix: plotMatrix, bins: bins,
      speciesList: speciesList, lokasiList: lokasiList, stratumList: stratumList, totals: totals, issues: issues, records: recs, hasLokasi: true, spInfo: spInfo };
  }

  // ---------- Util ----------
  function uniq(a) { var s = {}, o = []; a.forEach(function (x) { if (!s[x]) { s[x] = 1; o.push(x); } }); return o; }
  function localeSort(a, b) { return String(a).localeCompare(String(b), 'id', { sensitivity: 'base' }); }
  function fmt(x, d, lang) {
    if (x == null || !isFinite(x)) return '–';
    return Number(x).toLocaleString(LG(lang) === 'en' ? 'en-US' : 'id-ID', { minimumFractionDigits: d == null ? 2 : d, maximumFractionDigits: d == null ? 2 : d });
  }

  // dev-07: teks keputusan gabung/pisah untuk pasangan p hasil analyze (memakai p.similar, p.sameType, p.IS,
  // p.primaryMH, p.primaryLevel, p.plotsA/B). analyze() memakainya dengan bahasa antarmuka; laporan/XLSX
  // boleh memanggil ulang dengan bahasa lain. Mengembalikan { code, label, basis, reason }; code tetap.
  function decisionText(p, lang) {
    var en = LG(lang) === 'en', mh = p.primaryMH, minPlots = Math.min(p.plotsA, p.plotsB);
    var similar = p.similar != null ? p.similar : (p.IS != null && p.IS >= POOLING.IS && mh != null && mh >= POOLING.MH);
    var sameType = p.sameType;
    var pct = function (v) { return v == null ? '–' : fmt(v, 0, lang) + '%'; };
    if (en) {
      var lvE = p.primaryLevel ? String(I18N.term(p.primaryLevel, 'en')).toLowerCase() : p.primaryLevel;
      var evE = 'IS ' + pct(p.IS) + (mh != null ? ', Morisita-Horn at ' + lvE + ' level ' + fmt(mh, 2, lang) : ', Morisita-Horn could not be calculated (no growth level is present in both)');
      if (!sameType) return { code: 'PISAH', label: 'Separate', basis: 'A priori stratification',
        reason: similar
          ? 'Different ecosystem types, so the IVI is still calculated separately even though the composition is similar (' + evE + '). Similarity this high is usually due to generalist species occurring in both types or to small samples.'
          : 'Different ecosystem types with different species composition (' + evE + '). The data support calculating the IVI separately.' };
      if (minPlots < POOLING.minPlots) return { code: 'KURANG', label: 'Insufficient data', basis: 'Sample size',
        reason: 'One of the groups has only ' + minPlots + (minPlots === 1 ? ' plot' : ' plots') + ' (< ' + POOLING.minPlots + '). Similarity is not yet reliable, so calculate separately for now (' + evE + ').' };
      if (similar) return { code: 'GABUNG', label: 'Can be pooled', basis: 'Similarity test',
        reason: 'Same ecosystem type, with similar species occurrence and abundance patterns (' + evE + '). The IVI may be calculated once for both sites combined.' };
      return { code: 'PISAH', label: 'Separate', basis: 'Similarity test',
        reason: 'Same ecosystem type, but the species composition differs (' + evE + '; pooling thresholds IS ≥ ' + POOLING.IS + '% and Morisita-Horn ≥ ' + fmt(POOLING.MH, 1, lang) + '). Calculate the IVI per site.' };
    }
    var ev = 'IS ' + pct(p.IS) + (mh != null ? ', Morisita-Horn tingkat ' + p.primaryLevel + ' ' + fmt(mh, 2, lang) : ', Morisita-Horn tidak dapat dihitung (tidak ada tingkat yang terisi di keduanya)');
    if (!sameType) return { code: 'PISAH', label: 'Pisahkan', basis: 'Stratifikasi a priori',
      reason: similar
        ? 'Tipe ekosistem berbeda, jadi INP tetap dihitung terpisah walau komposisinya mirip (' + ev + '). Kemiripan setinggi ini biasanya karena jenis generalis yang hadir di kedua tipe atau sampel yang kecil.'
        : 'Tipe ekosistem berbeda dan komposisinya juga berbeda (' + ev + '). Data mendukung perhitungan INP terpisah.' };
    if (minPlots < POOLING.minPlots) return { code: 'KURANG', label: 'Data belum cukup', basis: 'Ukuran sampel',
      reason: 'Salah satu kelompok hanya punya ' + minPlots + ' plot (< ' + POOLING.minPlots + '). Kemiripan belum bisa diandalkan, jadi hitung terpisah dulu (' + ev + ').' };
    if (similar) return { code: 'GABUNG', label: 'Boleh digabung', basis: 'Uji kemiripan',
      reason: 'Tipe ekosistem sama, kehadiran jenis mirip dan pola kelimpahannya serupa (' + ev + '). INP boleh dihitung sekali untuk gabungan kedua lokasi.' };
    return { code: 'PISAH', label: 'Pisahkan', basis: 'Uji kemiripan',
      reason: 'Tipe ekosistem sama, tetapi komposisinya berbeda (' + ev + '; ambang gabung IS ≥ ' + POOLING.IS + '% dan Morisita-Horn ≥ ' + fmt(POOLING.MH, 1, lang) + '). Hitung INP per lokasi.' };
  }

  // dev-07: istilah kanonik mesin yang belum ada di glosarium i18n.js. Pakai E.term(s, lang) untuk tampilan
  // (membungkus I18N.term + istilah tambahan di bawah + nama kelompok gabungan "Lokasi · Stratum").
  var EXTRA_TERMS = {
    'semua data': 'All data', '(tanpa family)': '(No family)', 'plot kosong': 'Empty plot',
    'rendah - sedang': 'Low - moderate',
    'pisahkan': 'Separate', 'boleh digabung': 'Can be pooled', 'data belum cukup': 'Insufficient data',
    'stratifikasi a priori': 'A priori stratification', 'ukuran sampel': 'Sample size', 'uji kemiripan': 'Similarity test',
    'pustaka': 'library', 'data+pustaka': 'data+library', 'mirip': 'similar', 'berbeda': 'different'
  };
  function term(s, lang) {
    if (s == null || LG(lang) !== 'en') return s;
    var str = String(s), src = str.trim(), k = src.toLowerCase();
    if (EXTRA_TERMS[k]) {
      var out = EXTRA_TERMS[k];
      return src.charAt(0) === src.charAt(0).toLowerCase() ? out.charAt(0).toLowerCase() + out.slice(1) : out.charAt(0).toUpperCase() + out.slice(1);
    }
    if (str.indexOf(' · ') > 0) return str.split(' · ').map(function (x) { return term(x, lang); }).join(' · ');
    return I18N.term(s, 'en');
  }

  // dev-03: kode Apendiks CITES dari teks bebas ("App.II", "Appendix I", "II") -> 'I' | 'II' | 'III' | ''
  function citesApp(v) {
    var t = String(v || '').toUpperCase().replace(/\s+/g, '');
    if (!t || t === 'NA' || t === '-' || t === 'N/A') return '';
    var m = /^(?:APP(?:ENDIX|ENDIKS)?\.?)?(III|II|I)$/.exec(t);
    return m ? m[1] : '';
  }
  // dev-03: ringkasan temuan tumbuhan per kelompok (tabel laporan forest inventory / Project Description)
  // field: null | 'lokasi' | 'stratum'
  function findings(R, field, crit) {
    var list = R.speciesList.filter(function (s) { return !field || (field === 'lokasi' ? s.byLokasi[crit] : s.byStratum[crit]); });
    var c = function (fn) { return list.filter(fn).length; };
    return {
      place: field ? crit : null, total: list.length,
      CR: c(function (s) { return s.iucn === 'CR'; }), EN: c(function (s) { return s.iucn === 'EN'; }), VU: c(function (s) { return s.iucn === 'VU'; }),
      AppI: c(function (s) { return s.citesApp === 'I'; }), AppII: c(function (s) { return s.citesApp === 'II'; }), AppIII: c(function (s) { return s.citesApp === 'III'; }),
      P106: c(function (s) { return s.p106 === 'P'; }),
      indet: c(function (s) { return /^Indet\./.test(s.name); }), notInLib: c(function (s) { return !s.inLibrary && !/^Indet\./.test(s.name); }),
      species: list
    };
  }

  function run(text, params, library, lang) {
    var parsed = parseCSV(text);
    var prep = prepare(parsed, params, lang);
    if (!prep.ok) return prep;
    var res = analyze(prep, library, lang);
    res.ok = true; res.delimiter = prep.delimiter; res.headerMap = prep.headerMap;
    return res;
  }

  return {
    LEVELS: LEVELS, LEVEL_USES_DR: LEVEL_USES_DR, DEFAULT_PARAMS: DEFAULT_PARAMS, PLOT_SHAPES: PLOT_SHAPES, PLOT_PRESETS: PLOT_PRESETS,
    PLOT_SHAPES_EN: PLOT_SHAPES_EN, plotShape: plotShape, STRATUM_ALIAS_HELP_EN: STRATUM_ALIAS_HELP_EN, stratumAliasHelp: stratumAliasHelp,
    decisionText: decisionText, term: term, EXTRA_TERMS: EXTRA_TERMS, I18N: I18N,
    plotArea: plotArea, plotDesc: plotDesc, levelCriteria: levelCriteria, checkParams: checkParams, normLevel: normLevel, levelOf: levelOf, REQUIRED: REQUIRED, OPTIONAL: OPTIONAL, ALIASES: ALIASES,
    citesApp: citesApp, findings: findings, normIUCN: normIUCN, normP106: normP106, normCites: normCites, normHeader: normHeader, uniq: uniq, STRATA: STRATA, STRATUM_ALIAS_HELP: STRATUM_ALIAS_HELP, normStratum: normStratum, stratumInfo: stratumInfo, morisitaHorn: morisitaHorn, POOLING: POOLING,
    parseCSV: parseCSV, mapHeaders: mapHeaders, prepare: prepare, analyze: analyze, run: run, mergeParams: mergeParams,
    shannon: shannon, pielou: pielou, margalef: margalef, sorensen: sorensen,
    catH: catH, catE: catE, catDmg: catDmg, catIS: catIS, fmt: fmt, cleanText: cleanText, parseNum: parseNum, isNameBlank: isNameBlank
  };
});
