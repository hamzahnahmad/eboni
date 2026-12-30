/*!
 * EBONI — app.js : antarmuka dashboard (v0.0 dev-07)
 * dev-07: bahasa global Indonesia/English (EBONI_I18N): semua teks dinamis lewat I18N.L, nilai mesin lewat E.term,
 * angka lewat E.fmt/I18N.num; ganti bahasa = analisis dijalankan ulang dalam bahasa baru. Bahasa laporan/lampiran dipilih di dialognya.
 * dev-05: laporan dari template Word berplaceholder, pustaka status konservasi milik pengguna (CSV), data contoh plot persegi.
 * dev-04: bentuk plot bersarang (lingkaran / persegi / luas langsung), ambang DBH semai-pancang-tiang-pohon, mode gelap/terang.
 * dev-02: kelompok per lokasi & per stratum, Sørensen + Morisita-Horn antar stratum (keputusan gabung/pisah INP),
 * tanda (?) bantuan pada judul kolom indeks, badge IUCN berwarna resmi, struktur tegakan N/ha per lokasi & stratum.
 */
(function () {
  'use strict';
  var E = window.EBONI_ENGINE, N = window.EBONI_NARRATIVE, C = window.EBONI_CHARTS, X = window.EBONI_EXPORT, RP = window.EBONI_REPORT;
  // dev-05: pustaka bawaan (hanya versi pribadi) + pustaka unggahan pengguna (disimpan di browser). Unggahan menimpa bawaan.
  var LIB_BUILTIN = window.EBONI_LIBRARY || {}, LIB_USER = null, LIB = {}, LIB_KEY = 'eboni.library.v1';
  var TP = window.EBONI_TEMPLATE, I18N = window.EBONI_I18N;
  var LEVELS = E.LEVELS, IUCN = N.IUCN;
  var S = { R: null, text: '', fileName: '', group: 'ALL', level: 'Pohon', cmpDim: 'stratum', sample: null, trace: null };
  var $ = function (id) { return document.getElementById(id); };
  var f = function (x, d) { return E.fmt(x, d == null ? 2 : d); };
  var esc = N.esc;
  // dev-07: teks sesuai bahasa antarmuka; tm = istilah/nilai mesin untuk tampilan; ab = singkatan indeks (INP -> IVI, dst.)
  var tr = function (id, en) { return I18N.L(id, en); };
  var tm = function (s, lang) { return E.term(s, lang); };
  var ab = function (s) { return I18N.abbr(s); };
  var lv = function (L, lang) { return E.term(L, lang); };
  function dimWord(d, lang) { return d === 'lokasi' ? I18N.Lx(lang, 'lokasi', 'site') : 'stratum'; }
  function dimPlural(d, lang) { return d === 'lokasi' ? I18N.Lx(lang, 'lokasi', 'sites') : I18N.Lx(lang, 'stratum', 'strata'); }
  function dimLabel(d) { return d === 'lokasi' ? tr('Lokasi', 'Site') : 'Stratum'; }
  function nPlots(n) { return n + tr(' plot', n === 1 ? ' plot' : ' plots'); }
  function sp(name) { return /^Indet\./.test(name) ? esc(name) : '<i>' + esc(name) + '</i>'; }
  function pill(cat) {
    var c = /Rendah|Sangat Rendah/.test(cat) ? 'lo' : (/Sedang|Labil/.test(cat) && !/Tinggi/.test(cat) ? 'mid' : 'hi');
    if (cat === 'Rendah - Sedang') c = 'mid';
    if (cat === '–') return '–';
    return '<span class="pill ' + c + '">' + esc(tm(cat)) + '</span>';
  }
  // Tanda (?) superscript; teksnya muncul saat kursor diarahkan atau saat difokus dengan Tab.
  function help(key) {
    var t = N.helpText(key); if (!t) return '';
    return '<sup class="help" tabindex="0" role="img" aria-label="' + esc(t) + '" data-tip="' + esc(t) + '">?</sup>';
  }
  function th(label, key, left) { return '<th' + (left ? ' class="t"' : '') + '>' + label + (key ? help(key) : '') + '</th>'; }
  function curGroup() { return S.R.results.filter(function (g) { return g.group.code === S.group; })[0] || S.R.results[0]; }
  function dimGroups(dim) { return S.R.results.filter(function (g) { return g.group.dim === dim; }); }
  function cmpDims() { return ['stratum', 'lokasi'].filter(function (d) { return dimGroups(d).length > 1; }); }
  function inGroup(obj, g) { return !g.group.field || obj[g.group.field] === g.group.criteria; }
  function iucnBadge(code) {
    var c = IUCN[code];
    if (!c) return esc(code || '-');
    var t = code + ' · ' + c.name + (I18N.lang === 'en' ? '' : ' (' + c.id + ')');
    return '<span class="iucn' + (code === 'NE' ? ' ne' : '') + '" data-code="' + code + '" style="background:' + c.bg + ';color:' + c.fg + '" data-tip="' + esc(t) + '" role="img" aria-label="' + esc(t) + '">' + code + '</span>';
  }

  // ---------- Input ----------
  // ---------- dev-04: parameter plot bersarang & ambang tingkat ----------
  var PRM_KEY = 'eboni.params.v1', TH_KEYS = ['pancangMinDbh', 'tiangMinDbh', 'pohonMinDbh', 'semaiMaxHeight'];
  var SHAPE_HINT = {
    circle: 'Isi <b>jari-jari</b> tiap sub-plot. Default 1,13 / 2,82 / 5,64 / 11,29 m (≈ 4 / 25 / 100 / 400 m²), setara plot persegi 2 × 2 / 5 × 5 / 10 × 10 / 20 × 20 m.',
    square: 'Isi <b>panjang sisi</b> tiap sub-plot. Mis. plot 2 × 2, 5 × 5, 10 × 10, 20 × 20 m → isi 2, 5, 10, 20.',
    area: 'Isi <b>luas</b> tiap sub-plot dalam m². Pakai pilihan ini untuk plot persegi panjang, mis. 20 × 50 m → isi 1000.'
  };
  var SHAPE_HINT_EN = {
    circle: 'Enter the <b>radius</b> of each sub-plot. Defaults 1.13 / 2.82 / 5.64 / 11.29 m (≈ 4 / 25 / 100 / 400 m²), equivalent to square plots of 2 × 2 / 5 × 5 / 10 × 10 / 20 × 20 m.',
    square: 'Enter the <b>side length</b> of each sub-plot. E.g. plots of 2 × 2, 5 × 5, 10 × 10, 20 × 20 m → enter 2, 5, 10, 20.',
    area: 'Enter the <b>area</b> of each sub-plot in m². Use this option for rectangular plots, e.g. 20 × 50 m → enter 1000.'
  };
  var PRM = { shape: 'circle', sizes: JSON.parse(JSON.stringify(E.PLOT_PRESETS)), th: {} };
  TH_KEYS.forEach(function (k) { PRM.th[k] = E.DEFAULT_PARAMS[k]; });
  function shapeNow() { var r = document.querySelector('input[name="plotShape"]:checked'); return r ? r.value : 'circle'; }
  function readSizes() { LEVELS.forEach(function (L) { PRM.sizes[PRM.shape][L] = parseFloat($('p_size_' + L).value); }); }
  function fillSizes() {
    var SH = E.plotShape(PRM.shape);
    LEVELS.forEach(function (L) { $('lbl_' + L).textContent = lv(L) + ' · ' + SH.sizeLabel.toLowerCase() + ' [' + SH.unit + ']'; $('p_size_' + L).value = PRM.sizes[PRM.shape][L]; $('p_size_' + L).step = PRM.shape === 'area' ? '1' : '0.01'; });
    $('shapeHint').innerHTML = tr(SHAPE_HINT[PRM.shape], SHAPE_HINT_EN[PRM.shape]);
    Array.prototype.forEach.call(document.querySelectorAll('input[name="plotShape"]'), function (r) { r.checked = r.value === PRM.shape; });
  }
  function params() {
    readSizes();
    var p = { plotShape: PRM.shape, plotSize: {} };
    LEVELS.forEach(function (L) { p.plotSize[L] = PRM.sizes[PRM.shape][L]; });
    TH_KEYS.forEach(function (k) { p[k] = parseFloat($('p_' + k).value); });
    return p;
  }
  // Perbarui luas terhitung, penggaris ambang, ringkasan, dan pesan validasi. Mengembalikan true bila ada error.
  function paramUI() {
    var p = params(), P = E.mergeParams(p), chk = E.checkParams(p), err = chk.some(function (c) { return c.level === 'error'; });
    LEVELS.forEach(function (L) { var v = p.plotSize[L]; $('ar_' + L).textContent = isFinite(v) && v > 0 ? '= ' + f(E.plotArea(P, L), PRM.shape === 'area' ? 0 : 2) + ' m²' : ''; });
    var d = function (x) { return f(x, x % 1 ? 1 : 0); };
    $('lvRuler').innerHTML = isFinite(p.pancangMinDbh) && isFinite(p.tiangMinDbh) && isFinite(p.pohonMinDbh) ? LEVELS.map(function (L) {
      var rng = { Semai: '0 – < ' + d(p.pancangMinDbh), Pancang: d(p.pancangMinDbh) + ' – < ' + d(p.tiangMinDbh), Tiang: d(p.tiangMinDbh) + ' – < ' + d(p.pohonMinDbh), Pohon: '≥ ' + d(p.pohonMinDbh) }[L];
      return '<div class="lv lv-' + L.toLowerCase() + '"><b>' + lv(L) + '</b><span>DBH ' + rng + ' cm</span></div>';
    }).join('') : '';
    $('prmSum').textContent = E.plotShape(PRM.shape).label.replace(' (m²)', '') + ' · ' + LEVELS.map(function (L) { return f(p.plotSize[L], PRM.shape === 'area' ? 0 : 2).replace(I18N.lang === 'en' ? /\.00$/ : /,00$/, ''); }).join(' / ') + ' ' + E.PLOT_SHAPES[PRM.shape].unit +
      ' · DBH ' + [p.pancangMinDbh, p.tiangMinDbh, p.pohonMinDbh].map(function (x) { return isFinite(x) ? d(x) : '?'; }).join(' / ') + ' cm';
    $('paramMsg').innerHTML = chk.map(function (c) { return '<div class="alert ' + (c.level === 'error' ? 'err' : 'warn') + '">' + esc(c.msg) + '</div>'; }).join('');
    return err;
  }
  function saveParams() { try { readSizes(); TH_KEYS.forEach(function (k) { PRM.th[k] = parseFloat($('p_' + k).value); }); localStorage.setItem(PRM_KEY, JSON.stringify({ shape: PRM.shape, sizes: PRM.sizes, th: PRM.th })); } catch (e) { /* abaikan */ } }
  function restoreParams() {
    try {
      var sv = JSON.parse(localStorage.getItem(PRM_KEY) || 'null');
      if (sv && E.PLOT_SHAPES[sv.shape]) {
        PRM.shape = sv.shape;
        Object.keys(sv.sizes || {}).forEach(function (sh) { if (PRM.sizes[sh]) LEVELS.forEach(function (L) { var v = +sv.sizes[sh][L]; if (v > 0) PRM.sizes[sh][L] = v; }); });
        TH_KEYS.forEach(function (k) { var v = +(sv.th || {})[k]; if (v > 0) PRM.th[k] = v; });
      }
    } catch (e) { /* abaikan */ }
    TH_KEYS.forEach(function (k) { $('p_' + k).value = PRM.th[k]; });
    fillSizes(); paramUI();
  }
  var recalcTimer = null;
  function autoRecalc() {
    var err = paramUI();
    clearTimeout(recalcTimer);
    if (err) return;
    recalcTimer = setTimeout(function () { saveParams(); if (S.text) load(S.text, S.fileName); }, 350);
  }
  function msg(html, cls) { $('inputMsg').innerHTML = html ? '<div class="alert ' + (cls || 'err') + '">' + html + '</div>' : ''; }

  function load(text, name) {
    S.text = text; S.fileName = name;
    if (paramUI()) { $('paramBox').open = true; msg(tr('Parameter plot/ambang belum valid. Perbaiki isian di bagian <b>Parameter</b> lalu klik <b>Terapkan &amp; hitung ulang</b>.', 'The plot/threshold parameters are not valid yet. Correct the entries under <b>Parameters</b> and click <b>Apply &amp; recompute</b>.')); return; }
    var t0 = performance.now();
    var R = E.run(text, params(), LIB, I18N.lang);
    if (!R.ok) {
      msg(tr('Kolom wajib tidak ditemukan: <b>', 'Required columns not found: <b>') + R.missing.join(', ') + tr('</b>.<br>Kolom wajib: <code>', '</b>.<br>Required columns: <code>') + E.REQUIRED.join(', ') + tr('</code>.<br>Header terbaca: <code>', '</code>.<br>Headers read: <code>') + esc(R.headerMap.headers.join(' | ')) + '</code>');
      $('results').classList.add('hidden'); $('btnXlsx').disabled = true; $('btnDocx').disabled = true; $('btnReport').disabled = true; return;
    }
    if (!R.records.length) { msg(tr('Tidak ada baris data yang valid.', 'There are no valid data rows.')); return; }
    S.R = R; S.ms = Math.round(performance.now() - t0);
    if (!R.results.some(function (g) { return g.group.code === S.group; })) S.group = 'ALL';
    if (cmpDims().indexOf(S.cmpDim) < 0) S.cmpDim = cmpDims()[0] || 'stratum';
    msg('');
    $('fileLabel').innerHTML = '📄 <b>' + esc(name) + '</b> · ' + R.totals.rows + tr(' baris · dihitung dalam ', ' rows · computed in ') + S.ms + ' ms';
    $('btnXlsx').disabled = false; $('btnDocx').disabled = false; $('btnReport').disabled = false;
    $('results').classList.remove('hidden');
    var opt = function (g) { return '<option value="' + g.group.code + '">' + esc(tm(g.group.name)) + ' (' + nPlots(g.nPlot) + ')</option>'; };
    var sel = $('groupPick');
    sel.innerHTML = opt(R.results[0]) + ['lokasi', 'stratum'].map(function (d) {
      var l = dimGroups(d); return l.length ? '<optgroup label="Per ' + dimWord(d) + '">' + l.map(opt).join('') + '</optgroup>' : '';
    }).join('');
    sel.value = S.group;
    $('groupPickWrap').classList.toggle('hidden', R.results.length < 2);
    renderAll();
    if (!S.scrolled) { S.scrolled = true; setTimeout(function () { $('s-ringkasan').scrollIntoView(); }, 50); }
  }

  function readFile(file) {
    if (!file) return;
    var rd = new FileReader();
    rd.onload = function () {
      var buf = new Uint8Array(rd.result), txt;
      try { txt = new TextDecoder('utf-8', { fatal: true }).decode(buf); } catch (e) { txt = new TextDecoder('windows-1252').decode(buf); }
      S.sample = null; load(txt, file.name);
    };
    rd.readAsArrayBuffer(file);
  }

  // ---------- Render ----------
  function renderAll() { renderSummary(); renderINP(); renderDiv(); renderSor(); renderStruct(); renderKons(); renderQA(); renderMethod(); }

  function groupContext(g) {
    var e = function (x) { return esc(tm(x)); };
    if (g.group.dim === 'stratum') return 'stratum · ' + g.lokasi.length + tr(' lokasi: ', g.lokasi.length === 1 ? ' site: ' : ' sites: ') + g.lokasi.map(e).join(', ');
    return (g.strata.length > 1 ? g.strata.length + tr(' stratum: ', ' strata: ') : 'stratum: ') + g.strata.map(e).join(', ');
  }

  function renderSummary() {
    var g = curGroup(), o = g.overall, P = g.levels.Pohon;
    var h = '<h2><span class="num">1</span>' + tr('Ringkasan: ', 'Summary: ') + esc(tm(g.group.name)) + '</h2>' +
      '<p class="sub">' + nPlots(g.nPlot) + ' · ' + groupContext(g) + ' · ' + g.rowsTotal + tr(' baris data (', ' data rows (') + g.dead + tr(' mati, ', ' dead, ') + g.empty + tr(' penanda plot kosong dikeluarkan)', ' empty-plot markers excluded)') + '</p>';
    h += '<div class="kpis">' +
      kpi(g.nPlot, tr('Plot sampel', 'Sample plots')) + kpi(I18N.int(o.N), tr('Individu hidup', 'Live individuals')) + kpi(o.S, tr('Spesies', 'Species')) + kpi(o.families, tr('Famili', 'Families')) +
      kpi(f(P.area, 2), tr('Luas sampel pohon [ha]', 'Tree sample area [ha]')) + kpi(P.S ? f(P.Dtot, 2) : '–', tr('Dominansi pohon [m²/ha]', 'Tree dominance [m²/ha]')) + '</div>';
    h += '<div class="narr">' + N.summary(g) + '</div>';
    h += '<h3>' + tr('Indeks per tingkat pertumbuhan', 'Indices per growth level') + '</h3><div class="tbl-wrap"><table><thead><tr>' + th(tr('Tingkat', 'Level'), null, 1) + th('Sub-plot [m²]', 'plotA') + th(tr('Luas sampel [ha]', 'Sample area [ha]'), 'area') + th(tr('Plot terisi', 'Occupied plots'), 'filled') +
      th('S', 'S') + th('N', 'N') + th(ab('K') + ' [ind/ha]', 'K') + th(ab('D') + ' [m²/ha]', 'D') + th('H\'', 'H') + th(tr('Kategori H\'', 'H\' category'), null) + th('E', 'E') + th(tr('Kategori E', 'E category'), null) + th('Dmg', 'Dmg') + th(tr('Kategori Dmg', 'Dmg category'), null) +
      th(tr('Spesies dominan', 'Dominant species'), null, 1) + th(ab('INP') + ' #1', 'INP1') + '</tr></thead><tbody>';
    LEVELS.forEach(function (L) {
      var l = g.levels[L];
      h += '<tr><td class="t"><b>' + lv(L) + '</b></td><td>' + f(l.plotArea, 1) + '</td><td>' + f(l.area, 4) + '</td><td>' + l.filledPlots + ' / ' + l.nPlot + '</td><td>' + l.S + '</td><td>' + l.N + '</td><td>' + f(l.Ktot) + '</td><td>' + (l.useDR ? f(l.Dtot, 3) : 'N/A') +
        '</td><td>' + f(l.H, 3) + '</td><td>' + pill(l.Hcat) + '</td><td>' + f(l.E, 3) + '</td><td>' + pill(l.Ecat) + '</td><td>' + f(l.Dmg, 3) + '</td><td>' + pill(l.Dmgcat) +
        '</td><td class="t">' + (l.S ? sp(l.dominant) : '–') + '</td><td>' + (l.S ? f(l.maxINP) + '% <span class="hint">/ ' + l.maxINPpossible + '</span>' : '–') + '</td></tr>';
    });
    h += '<tr class="comm"><td class="t">' + tr('Komunitas (semua tingkat)', 'Community (all levels)') + '</td><td></td><td></td><td>' + g.nPlot + '</td><td>' + o.S + '</td><td>' + o.N + '</td><td></td><td></td><td>' + f(o.H, 3) + '</td><td>' + pill(o.Hcat) + '</td><td>' + f(o.E, 3) + '</td><td>' + pill(o.Ecat) + '</td><td>' + f(o.Dmg, 3) + '</td><td>' + pill(o.Dmgcat) + '</td><td></td><td></td></tr>';
    h += '</tbody></table></div>';
    if (g.group.dim === 'all') ['stratum', 'lokasi'].forEach(function (dim) { var list = dimGroups(dim); if (list.length > 1) h += compareTable(list, dim); });
    $('s-ringkasan').innerHTML = h;
  }
  function compareTable(list, dim) {
    var other = dim === 'lokasi' ? 'stratum' : 'lokasi';
    var cat = tr('Kategori', 'Category');
    var h = '<h3>' + tr('Perbandingan antar ' + dim + ' (komunitas, semua tingkat)', 'Comparison between ' + dimPlural(dim) + ' (community, all levels)') + '</h3><div class="tbl-wrap"><table><thead><tr>' + th(dimLabel(dim), dim === 'stratum' ? 'stratum' : null, 1) + th(dimLabel(other), null, 1) +
      th('Plot', 'plot') + th('S', 'S') + th('N', 'N') + th('H\'', 'H') + th(cat, null) + th('E', 'E') + th(cat, null) + th('Dmg', 'Dmg') + th(cat, null) + th(tr('Dominan tingkat pohon', 'Dominant at tree level'), null, 1) + '</tr></thead><tbody>';
    list.forEach(function (x) {
      var oo = x.overall, pp = x.levels.Pohon, ot = dim === 'lokasi' ? x.strata : x.lokasi;
      h += '<tr><td class="t"><b>' + esc(tm(x.group.name)) + '</b></td><td class="t wrap">' + ot.map(function (v) { return esc(tm(v)); }).join(', ') + '</td><td>' + x.nPlot + '</td><td>' + oo.S + '</td><td>' + oo.N + '</td><td>' + f(oo.H, 3) + '</td><td>' + pill(oo.Hcat) + '</td><td>' + f(oo.E, 3) + '</td><td>' + pill(oo.Ecat) + '</td><td>' + f(oo.Dmg, 3) + '</td><td>' + pill(oo.Dmgcat) + '</td><td class="t">' + (pp.S ? sp(pp.dominant) + ' (' + f(pp.maxINP) + '%)' : '–') + '</td></tr>';
    });
    return h + '</tbody></table></div>';
  }
  function kpi(v, l) { return '<div class="kpi"><div class="v">' + v + '</div><div class="l">' + l + '</div></div>'; }

  function renderINP() {
    var g = curGroup(), L = S.level, l = g.levels[L];
    var gn = esc(tm(g.group.name));
    var h = '<h2><span class="num">2</span>' + tr('Indeks Nilai Penting (INP)', 'Importance Value Index (IVI)') + '</h2><p class="sub">' + tr('INP = KR + FR (+ DR untuk tiang &amp; pohon), dihitung untuk <b>' + gn + '</b>. Klik baris spesies untuk melihat penelusuran perhitungannya sampai ke baris CSV.',
      'IVI = RD + RF (+ RDo for poles &amp; trees), calculated for <b>' + gn + '</b>. Click a species row to see its calculation trace down to the CSV rows.') + '</p>';
    if (g.group.dim !== 'stratum' && g.strata.length > 1) {
      var sl = g.strata.map(function (x) { return esc(tm(x)); }).join(', ');
      h += '<div class="alert warn">' + tr('Kelompok ini menggabungkan ' + g.strata.length + ' stratum (' + sl + '). Untuk pelaporan, pakai INP per stratum (pilih di menu <b>Kelompok</b>), karena tipe ekosistem yang berbeda sebaiknya tidak digabung. Lihat bagian 4.',
        'This group combines ' + g.strata.length + ' strata (' + sl + '). For reporting, use the IVI per stratum (choose it in the <b>Group</b> menu), because different ecosystem types should not be pooled. See section 4.') + '</div>';
    }
    h += '<div class="seg" id="lvSeg">' + LEVELS.map(function (x) { return '<button data-lv="' + x + '" class="' + (x === L ? 'on' : '') + '">' + lv(x) + ' (' + g.levels[x].S + ')</button>'; }).join('') + '</div>';
    h += '<div class="stats-strip"><span>' + tr('Kriteria', 'Criteria') + ': <b>' + criteriaText(L) + '</b></span><span>Sub-plot <b>' + esc(E.plotDesc(S.R.params, L)) + '</b></span><span>' + tr('Luas sampel', 'Sample area') + ' <b>' + f(l.area, 4) + ' ha</b></span><span>S <b>' + l.S + '</b></span><span>N <b>' + l.N + '</b></span><span>' + ab('K') + ' <b>' + f(l.Ktot) + ' ind/ha</b></span>' +
      (l.useDR ? '<span>' + ab('D') + ' <b>' + f(l.Dtot, 3) + ' m²/ha</b></span>' : '') + '<span>H\' <b>' + f(l.H, 3) + '</b></span><span>' + tr('Maks. INP', 'Max. IVI') + ' <b>' + l.maxINPpossible + '%</b></span></div>';
    if (l.S) h += '<div class="chart">' + C.inpBars(l.rows, l.useDR, { title: tr('10 spesies dengan INP tertinggi: ', 'Top 10 species by IVI: ') + lv(L) + ' · ' + tm(g.group.name), width: 860 }) + '</div>';
    h += '<div class="narr">' + N.inp(g, L) + '</div>';
    if (l.S) {
      h += '<div class="tbl-wrap"><table><thead><tr>' + th('Rank') + th(tr('Nama ilmiah', 'Scientific name'), null, 1) + th(tr('Famili', 'Family'), null, 1) + th(tr('Nama lokal', 'Local name'), null, 1) + th('ni', 'ni') + th('Plot', 'plotSp') +
        th(ab('K') + ' [ind/ha]', 'K') + th(ab('KR') + ' [%]', 'KR') + th('F', 'F') + th(ab('FR') + ' [%]', 'FR') +
        (l.useDR ? th(ab('LBDS') + ' [m²]', 'LBDS') + th(ab('D') + ' [m²/ha]', 'D') + th(ab('DR') + ' [%]', 'DR') : '') + th(ab('INP') + ' [%]', 'INP') + th('pi', 'pi') + th('−pi·ln pi', 'hcomp') + '</tr></thead><tbody>';
      l.rows.forEach(function (x, i) {
        h += '<tr class="click" data-sp="' + esc(x.key) + '"><td>' + x.rank + '</td><td class="t">' + sp(x.name) + '</td><td class="t">' + esc(tm(x.family)) + '</td><td class="t">' + esc(x.nama_lokal) + '</td><td>' + x.ni + '</td><td>' + x.nPlotSp + '</td><td>' + f(x.K) + '</td><td>' + f(x.KR) + '</td><td>' + f(x.F, 4) + '</td><td>' + f(x.FR) + '</td>' +
          (l.useDR ? '<td>' + f(x.lbds, 4) + '</td><td>' + f(x.D, 4) + '</td><td>' + f(x.DR) + '</td>' : '') + '<td class="' + (i < 3 ? 'top' : '') + '">' + f(x.INP) + '</td><td>' + f(x.pi, 4) + '</td><td>' + f(x.hComp, 4) + '</td></tr>';
      });
      h += '<tr class="total"><td></td><td class="t">TOTAL</td><td class="t">' + l.S + tr(' spesies', ' species') + '</td><td></td><td>' + l.N + '</td><td></td><td>' + f(l.Ktot) + '</td><td>' + f(100) + '</td><td>' + f(l.Ftot, 4) + '</td><td>' + f(100) + '</td>' +
        (l.useDR ? '<td>' + f(l.LBDStot, 4) + '</td><td>' + f(l.Dtot, 4) + '</td><td>' + f(100) + '</td>' : '') + '<td>' + f(l.maxINPpossible) + '</td><td>' + f(1, 4) + '</td><td>' + f(l.H, 4) + '</td></tr>';
      h += '</tbody></table></div>';
    }
    $('s-inp').innerHTML = h;
  }
  function criteriaText(L) {
    var P = S.R.params;
    return esc(E.levelCriteria(P, L));
  }

  // Seri pembanding: warna mengikuti entitas (urutan tetap dalam dimensinya), bukan peringkat.
  function seriesFor(list, key, lang) {
    return list.map(function (x, i) { return { name: tm(x.group.name, lang), color: list.length === 1 ? C.COLORS.brand : C.SERIES[i % 8], values: LEVELS.map(function (L) { return x.levels[L].S ? x.levels[L][key] : null; }) }; });
  }
  function divList() { var g = curGroup(); return (g.group.dim === 'all' && cmpDims().length) ? dimGroups(S.cmpDim) : [g]; }
  // Opsi grafik indeks per bahasa (lang kosong = bahasa antarmuka). Label ambang memakai format angka bahasa itu.
  function divOpt(k, lang) {
    var lo = I18N.Lx(lang, 'batas rendah ', 'low threshold '), hi = I18N.Lx(lang, 'batas tinggi ', 'high threshold '), n = function (x, d) { return E.fmt(x, d, lang); };
    var o = {
      H: { title: "Shannon-Wiener (H')", label: "H'", thresholds: [{ v: 1, label: lo + n(1, 1) }, { v: 3, label: hi + n(3, 1) }] },
      Dmg: { title: 'Margalef (Dmg)', label: 'Dmg', thresholds: [{ v: 2.5, label: lo + n(2.5, 1) }, { v: 4, label: hi + n(4, 1) }] },
      E: { title: 'Pielou (E)', label: 'E', minMax: 1, thresholds: [{ v: 0.3, label: n(0.3, 2) }, { v: 0.6, label: n(0.6, 2) }] },
      S: { title: I18N.Lx(lang, 'Kekayaan jenis (S)', 'Species richness (S)'), label: 'S' }
    }[k];
    o.lang = I18N.Lx(lang, 'id', 'en');
    return o;
  }
  function levelCats(lang) { return LEVELS.map(function (L) { return lv(L, lang); }); }

  function renderDiv() {
    var g = curGroup(), dims = cmpDims(), cmp = g.group.dim === 'all' && dims.length;
    var h = '<h2><span class="num">3</span>' + tr('Keanekaragaman, kekayaan &amp; kemerataan', 'Diversity, richness &amp; evenness') + '</h2><p class="sub">' +
      tr('Dihitung per tingkat pertumbuhan' + (cmp ? ' dan dibandingkan antar ' + S.cmpDim : '') + '. Garis putus-putus = batas kategori menurut dokumen referensi.',
        'Calculated per growth level' + (cmp ? ' and compared between ' + dimPlural(S.cmpDim) : '') + '. Dashed lines = category thresholds from the reference documents.') + '</p>';
    if (cmp && dims.length > 1) h += '<div class="seg" id="cmpSeg">' + dims.map(function (d) { return '<button data-dim="' + d + '" class="' + (d === S.cmpDim ? 'on' : '') + '">' + tr('Bandingkan per ', 'Compare by ') + dimWord(d) + '</button>'; }).join('') + '</div>';
    var list = divList();
    h += '<div class="grid3">';
    [['H', 'shannon'], ['Dmg', 'margalef'], ['E', 'pielou']].forEach(function (k) {
      h += '<div><div class="chart">' + C.groupedBars(levelCats(), seriesFor(list, k[0]), Object.assign({ width: 400, height: 300 }, divOpt(k[0]))) + '</div><div class="narr">' + N[k[1]](g) + '</div></div>';
    });
    h += '</div>';
    $('s-div').innerHTML = h;
  }

  function findPair(list, a, b) { return list.filter(function (p) { return (p.a === a && p.b === b) || (p.a === b && p.b === a); })[0]; }
  function decPill(p) {
    if (!p.decision) return '<span class="hint">' + tr('informatif', 'informative') + '</span>';
    var c = { GABUNG: 'pool', PISAH: 'split', KURANG: 'wait' }[p.decision.code];
    return '<span class="dec ' + c + '" data-tip="' + esc(p.decision.reason) + '">' + esc(p.decision.label) + '</span>';
  }
  function lvCell(b) {
    if (b.IS == null) return '<span class="hint">–</span>';
    return f(b.IS, 0) + '% · ' + (b.MH == null ? '–' : f(b.MH, 2));
  }
  function pairTable(pairs, la, lb, opt) {
    opt = opt || {};
    var h = '<div class="tbl-wrap"><table class="pairs"><thead><tr>' + (opt.stratum ? th('Stratum', 'stratum', 1) : '') + th(la, null, 1) + th(lb, null, 1) + th('Plot A / B', 'plot') + th('a', 'a') + th('b', 'b') + th('c', 'c') +
      th('IS [%]', 'IS') + th(tr('Kategori IS', 'IS category'), null) + LEVELS.map(function (L) { return th(lv(L) + '<br><span class="thsub">IS · MH</span>', 'MH'); }).join('') + th(tr('MH acuan', 'Reference MH'), 'MHref') +
      (opt.noDecision ? '' : th(tr('Keputusan INP', 'IVI decision'), 'dec') + (opt.reason ? th(tr('Alasan', 'Reason'), null, 1) : '')) + '</tr></thead><tbody>';
    pairs.forEach(function (p) {
      h += '<tr>' + (opt.stratum ? '<td class="t"><b>' + esc(tm(p.stratum)) + '</b></td>' : '') + '<td class="t"><b>' + esc(tm(p.a)) + '</b></td><td class="t"><b>' + esc(tm(p.b)) + '</b></td><td>' + p.plotsA + ' / ' + p.plotsB + '</td><td>' + p.na + '</td><td>' + p.nb + '</td><td>' + p.c + '</td>' +
        '<td><b>' + (p.IS == null ? '–' : f(p.IS, 1)) + '</b></td><td>' + pill(p.cat) + '</td>' + LEVELS.map(function (L) { return '<td>' + lvCell(p.byLevel[L]) + '</td>'; }).join('') +
        '<td>' + (p.primaryMH == null ? '–' : f(p.primaryMH, 2) + ' <span class="hint">' + String(lv(p.primaryLevel)).toLowerCase() + '</span>') + '</td>' +
        (opt.noDecision ? '' : '<td>' + decPill(p) + '</td>' + (opt.reason ? '<td class="t reason">' + esc(p.decision.reason) + '</td>' : '')) + '</tr>';
    });
    return h + '</tbody></table></div>';
  }

  function renderSor() {
    var g = curGroup(), R = S.R;
    var h = '<h2><span class="num">4</span>' + tr('Kesamaan komunitas antar stratum', 'Community similarity between strata') + ' (Sørensen &amp; Morisita-Horn)</h2>' + (I18N.lang === 'en' ?
      '<p class="sub">Answers the question: <b>should the IVI of several ecosystems (e.g. mangrove forest and swamp forest) be calculated separately, or can it be calculated once?</b> Sørensen (IS) compares species presence, while Morisita-Horn (MH) compares their abundance. Since dev-02, similarity between growth levels (seedling–sapling–pole–tree) is no longer calculated.</p>' :
      '<p class="sub">Menjawab pertanyaan: <b>apakah INP beberapa ekosistem (mis. hutan mangrove dan hutan rawa) harus dihitung terpisah, atau boleh sekali hitung?</b> Sørensen (IS) membandingkan kehadiran jenis, sedangkan Morisita-Horn (MH) membandingkan kelimpahannya. Sejak dev-02, kesamaan antar tingkat pertumbuhan (semai–pancang–tiang–pohon) tidak dihitung lagi.</p>');
    if (I18N.lang === 'en') h += '<div class="rule"><b>EBONI decision rules</b><ol>' +
      '<li><b>Different ecosystem types: always separated.</b> Stratification is set before the analysis (a priori), following forest inventory practice (SNI 7724:2011, IPCC and FAO guidelines). IS and MH serve only as supporting evidence.</li>' +
      '<li><b>Same type, different sites: may be pooled</b> if IS ≥ ' + R.pooling.IS + '%, MH ≥ ' + f(R.pooling.MH, 1) + ' at the reference level, and each site has ≥ ' + R.pooling.minPlots + ' plots.</li></ol></div>';
    else h += '<div class="rule"><b>Aturan keputusan EBONI</b><ol>' +
      '<li><b>Beda tipe ekosistem: selalu dipisah.</b> Stratifikasi ditetapkan sebelum analisis (a priori), sesuai praktik inventarisasi hutan (SNI 7724:2011, pedoman IPCC dan FAO). IS dan MH hanya menjadi bukti pendukung.</li>' +
      '<li><b>Tipe sama, beda lokasi: boleh digabung</b> bila IS ≥ ' + R.pooling.IS + '%, MH ≥ ' + f(R.pooling.MH, 1) + ' pada tingkat acuan, dan tiap lokasi punya ≥ ' + R.pooling.minPlots + ' plot.</li></ol></div>';
    var sp_ = R.stratumPairs;
    if (sp_.length) {
      var strs = dimGroups('stratum'), labels = strs.map(function (x) { return tm(x.group.name); });
      var M = strs.map(function (a) { return strs.map(function (b) {
        if (a === b) return a.overall.S ? 100 : 0;
        var p = findPair(sp_, a.group.name, b.group.name); return p && p.IS != null ? p.IS : 0; }); });
      h += '<div class="grid2"><div class="chart">' + C.heatmap(labels, M, { title: tr('IS Sørensen antar stratum, semua tingkat', 'Sørensen IS between strata, all levels'), cell: 50, left: 150, top: 128 }) + '</div><div><div class="narr">' + N.sorensenStrata(R) + '</div>' +
        '<p class="hint">' + tr('Sel per tingkat berisi <b>IS · MH</b>. Arahkan kursor ke label keputusan untuk melihat alasannya.', 'Cells per level show <b>IS · MH</b>. Hover over a decision label to see the reason.') + '</p></div></div>';
      h += pairTable(sp_, 'Stratum A', 'Stratum B');
    } else h += '<div class="narr">' + N.sorensenStrata(R) + '</div>';

    h += '<h3>' + tr('Satu stratum, beda lokasi: boleh digabung?', 'One stratum, different sites: can they be pooled?') + '</h3><div class="narr">' + N.withinStratum(R) + '</div>';
    var wp = [];
    R.withinStratum.forEach(function (w) { w.pairs.forEach(function (p) { wp.push(Object.assign({ stratum: w.stratum }, p)); }); });
    var lA = tr('Lokasi A', 'Site A'), lB = tr('Lokasi B', 'Site B');
    if (wp.length) h += pairTable(wp, lA, lB, { stratum: true, reason: true });

    if (R.groupPairs.length) h += '<h3>' + tr('Antar lokasi (semua stratum digabung, informatif)', 'Between sites (all strata combined, informative)') + '</h3><div class="narr">' + N.sorensenGroups(R) + '</div>' + pairTable(R.groupPairs, lA, lB, { noDecision: true });

    // Antar plot
    var idx = []; R.plots.forEach(function (p, i) { if (inGroup(p, g)) idx.push(i); });
    var labelsP = idx.map(function (i) { return R.plots[i].plot_id; }), sub = idx.map(function (i) { return idx.map(function (j) { return R.plotMatrix[i][j]; }); });
    h += '<h3>' + tr('Antar plot: ', 'Between plots: ') + esc(tm(g.group.name)) + ' (' + nPlots(idx.length) + ')</h3><div class="grid2"><div class="chart">' + C.heatmap(labelsP, sub, { title: tr('Matriks Sørensen antar plot', 'Sørensen matrix between plots') }) + '</div>';
    h += '<div class="tbl-wrap"><table><thead><tr>' + th('Plot', null, 1) + th(tr('Lokasi', 'Site'), null, 1) + th('Stratum', 'stratum', 1) + th('S', 'S') + th('N', 'N') + th('H\'', 'H') + th('E', 'E') + th('Dmg', 'Dmg') + th(tr('Mati', 'Dead')) + '</tr></thead><tbody>' +
      idx.map(function (i) { var p = R.plots[i]; return '<tr><td class="t"><b>' + esc(p.plot_id) + '</b></td><td class="t">' + esc(tm(p.lokasi)) + '</td><td class="t">' + esc(tm(p.stratum)) + (p.tutupan && p.tutupan !== p.stratum ? ' <span class="hint">(' + esc(p.tutupan) + ')</span>' : '') + '</td><td>' + p.S + '</td><td>' + p.N + '</td><td>' + f(p.H, 3) + '</td><td>' + f(p.E, 3) + '</td><td>' + f(p.Dmg, 3) + '</td><td>' + p.dead + '</td></tr>'; }).join('') +
      '</tbody></table></div></div>';
    $('s-sor').innerHTML = h;
  }

  function diamItems(g, lang) { return g.diam.map(function (d) { return { label: d.label, v: d.nha, extra: d.n + I18N.Lx(lang, ' individu tercatat', d.n === 1 ? ' individual recorded' : ' individuals recorded') }; }); }
  function isRJ(g) { return g.diamTot.n > 0 && g.diam.every(function (b, i) { return i === 0 || b.nha <= g.diam[i - 1].nha + 1e-9; }); }
  function renderStruct() {
    var g = curGroup(), P = S.R.params;
    var a = function (L) { return f(E.plotArea(P, L), 0); };
    var h = '<h2><span class="num">5</span>' + tr('Struktur tegakan &amp; komposisi famili', 'Stand structure &amp; family composition') + '</h2><p class="sub">' + (I18N.lang === 'en' ?
      'Density per diameter class in <b>individuals per hectare (N/ha)</b>. Because the plots are nested, each individual is divided by the sample area of its growth level: saplings (' + esc(E.levelCriteria(P, 'Pancang', true)) + ') on the ' + a('Pancang') +
      ' m² plot, poles on ' + a('Tiang') + ' m² and trees on ' + a('Pohon') + ' m² per plot. Raw individual counts cannot be compared between classes because the plot areas differ. Seedlings and saplings without DBH are not included in this distribution (it starts at the sapling level).' :
      'Kerapatan per kelas diameter dalam <b>individu per hektar (N/ha)</b>. Karena plotnya bersarang, tiap individu dibagi luas sampel tingkatnya: pancang (' + esc(E.levelCriteria(P, 'Pancang', true)) + ') pada plot ' + a('Pancang') +
      ' m², tiang pada ' + a('Tiang') + ' m², dan pohon pada ' + a('Pohon') + ' m² per plot. Jumlah individu mentah tidak bisa dibandingkan antar kelas karena luas plotnya berbeda. Semai dan pancang tanpa DBH tidak masuk sebaran ini (sebaran dimulai dari pancang).') + '</p><div class="grid2"><div>';
    h += '<div class="chart">' + C.vbar(diamItems(g), { title: tr('Sebaran kelas diameter: ', 'Diameter class distribution: ') + tm(g.group.name), xLabel: tr('Kelas DBH [cm]', 'DBH class [cm]'), unit: 'cm', valueUnit: 'ind/ha', width: 560, left: 52 }) + '</div><div class="narr">' + N.structure(g) + '</div></div><div>';
    h += '<div class="chart">' + C.hbar(g.families.slice(0, 10).map(function (x) { return { label: tm(x.family), v: x.ni, extra: x.S + tr(' spesies', ' species') }; }), { title: tr('10 famili teratas (jumlah individu)', 'Top 10 families (number of individuals)'), unit: tr('individu', 'individuals'), width: 560 }) + '</div><div class="narr">' + N.families(g) + '</div></div></div>';
    ['lokasi', 'stratum'].forEach(function (dim) { var list = dimGroups(dim); if (list.length > 1) h += structBlock(list, dim); });
    $('s-str').innerHTML = h;
  }
  function structBlock(list, dim) {
    var ymax = Math.max.apply(null, list.map(function (x) { return Math.max.apply(null, x.diam.map(function (d) { return d.nha; })); }));
    var h = '<h3>' + tr('Struktur tegakan per ', 'Stand structure by ') + dimWord(dim) + '</h3><div class="narr">' + N.structureCompare(list, dim) + '</div><p class="hint">' + tr('Semua panel memakai skala sumbu yang sama agar tinggi batang bisa dibandingkan langsung.', 'All panels use the same axis scale so bar heights can be compared directly.') + '</p><div class="sm-grid">';
    list.forEach(function (x) {
      h += '<div class="chart sm">' + C.vbar(diamItems(x), { title: tm(x.group.name) + ' (' + nPlots(x.nPlot) + ')', unit: 'cm', valueUnit: 'ind/ha', width: 340, height: 220, yMax: ymax, small: true, left: 48 }) + '</div>';
    });
    h += '</div><div class="tbl-wrap"><table><thead><tr>' + th(dimLabel(dim), dim === 'stratum' ? 'stratum' : null, 1) + th('Plot', 'plot') + list[0].diam.map(function (d) { return th(d.label + ' cm', 'nha'); }).join('') +
      th('Total N/ha', 'nha') + th(ab('LBDS') + ' [m²/ha]', 'ba') + th(tr('J terbalik?', 'Reverse J?'), 'rj') + '</tr></thead><tbody>';
    list.forEach(function (x) {
      h += '<tr><td class="t"><b>' + esc(tm(x.group.name)) + '</b></td><td>' + x.nPlot + '</td>' + x.diam.map(function (d) { return '<td>' + f(d.nha, 1) + '</td>'; }).join('') +
        '<td><b>' + f(x.diamTot.nha, 1) + '</b></td><td>' + f(x.diamTot.ba, 2) + '</td><td>' + (x.diamTot.n ? (isRJ(x) ? tr('Ya', 'Yes') : tr('Tidak', 'No')) : '–') + '</td></tr>';
    });
    return h + '</tbody></table></div>';
  }

  function renderKons() {
    var g = curGroup(), R = S.R;
    var list = R.speciesList.filter(function (s) { return !g.group.field || (g.group.field === 'lokasi' ? s.byLokasi[g.group.criteria] : s.byStratum[g.group.criteria]); });
    var rte = list.filter(function (s) { return s.rte; });
    var cnt = {}; list.forEach(function (s) { if (s.inLibrary && s.iucn) cnt[s.iucn] = (cnt[s.iucn] || 0) + 1; });
    var src = esc(TP.statusSource(S.R, I18N.lang));
    var h = '<h2><span class="num">6</span>' + tr('Spesies &amp; status konservasi', 'Species &amp; conservation status') + '</h2><p class="sub">' + tr('Sumber status IUCN, CITES, dan P.106/2018: ' + src + '. Spesies tanpa status ditandai "?" untuk dicek manual. Warna kategori mengikuti palet resmi IUCN Red List; logo IUCN sengaja tidak dipakai karena merupakan merek dagang terdaftar.',
      'Source of the IUCN, CITES and Regulation P.106/2018 status: ' + src + '. Species without a status are marked "?" for manual checking. Category colours follow the official IUCN Red List palette; the IUCN logo is deliberately not used because it is a registered trademark.') + '</p>';
    h += '<div class="narr">' + N.conservation(R, g.group.field, g.group.criteria) + '</div>';
    h += '<div class="iucn-scale" aria-label="' + tr('Sebaran kategori IUCN', 'IUCN category distribution') + '">' + N.IUCN_ORDER.map(function (k) {
      return '<div class="step' + (cnt[k] ? '' : ' zero') + '">' + iucnBadge(k) + '<div class="lbl">' + N.iucnName(k) + '</div><div class="n">' + (cnt[k] || 0) + '</div></div>';
    }).join('') + '<div class="cap">' + tr('Jumlah spesies per kategori IUCN · ', 'Number of species per IUCN category · ') + esc(tm(g.group.name)) + '</div></div>';
    h += findingsBlock(g);
    if (rte.length) {
      h += '<h3>' + tr('Spesies RTE (', 'RTE species (') + rte.length + ')</h3><div class="tbl-wrap"><table><thead><tr>' + th(tr('Nama ilmiah', 'Scientific name'), null, 1) + th(tr('Famili', 'Family'), null, 1) + th(tr('Nama lokal', 'Local name'), null, 1) + th('IUCN', 'iucn') + th('CITES', 'cites') + th('P.106', 'p106') + th(tr('Individu', 'Individuals'), 'N') +
        LEVELS.map(function (L) { return th(lv(L)); }).join('') + '</tr></thead><tbody>' +
        rte.map(function (s) { return '<tr><td class="t">' + sp(s.name) + '</td><td class="t">' + esc(tm(s.family)) + '</td><td class="t">' + esc(s.nama_lokal) + '</td><td>' + iucnBadge(s.iucn) + '</td><td>' + esc(s.cites || '-') + '</td><td>' + esc(s.p106 || '-') + '</td><td>' + s.ni + '</td>' + LEVELS.map(function (L) { return '<td>' + (s.byLevel[L] || '') + '</td>'; }).join('') + '</tr>'; }).join('') + '</tbody></table></div>';
    }
    var showLok = g.group.dim === 'all' && R.lokasiList.length > 1, showStr = g.group.dim === 'all' && R.stratumList.length > 1;
    h += '<h3>' + tr('Daftar seluruh spesies (', 'Full species list (') + list.length + ')</h3><input class="search" id="spSearch" placeholder="' + tr('Cari nama ilmiah / famili / nama lokal…', 'Search scientific name / family / local name…') + '"><div class="tbl-wrap"><table id="spTable"><thead><tr>' + th(tr('Nama ilmiah', 'Scientific name'), null, 1) + th(tr('Famili', 'Family'), null, 1) + th(tr('Nama lokal', 'Local name'), null, 1) + th('IUCN', 'iucn') + th('CITES', 'cites') + th('P.106', 'p106') + th('Total', 'N') +
      LEVELS.map(function (L) { return th(lv(L)); }).join('') + (showStr ? R.stratumList.map(function (l) { return '<th class="col-dim">' + esc(tm(l)) + '</th>'; }).join('') : '') + (showLok ? R.lokasiList.map(function (l) { return '<th class="col-dim">' + esc(tm(l)) + '</th>'; }).join('') : '') + '</tr></thead><tbody>' +
      list.map(function (s) {
        return '<tr data-q="' + esc((s.name + ' ' + s.family + ' ' + s.nama_lokal).toLowerCase()) + '"><td class="t">' + sp(s.name) + '</td><td class="t">' + esc(tm(s.family)) + '</td><td class="t">' + esc(s.nama_lokal) + '</td><td>' + (s.inLibrary ? iucnBadge(s.iucn) : '<span class="hint" data-tip="' + tr('Belum ada di pustaka EBONI. Cek manual di IUCN Red List.', 'Not yet in the EBONI library. Check manually on the IUCN Red List.') + '">?</span>') + '</td><td>' + esc(s.cites || '-') + '</td><td>' + esc(s.p106 || '-') + '</td><td><b>' + s.ni + '</b></td>' +
          LEVELS.map(function (L) { return '<td>' + (s.byLevel[L] || '') + '</td>'; }).join('') +
          (showStr ? R.stratumList.map(function (l) { return '<td>' + (s.byStratum[l] ? '●' : '') + '</td>'; }).join('') : '') +
          (showLok ? R.lokasiList.map(function (l) { return '<td>' + (s.byLokasi[l] ? '●' : '') + '</td>'; }).join('') : '') + '</tr>';
      }).join('') + '</tbody></table></div>';
    $('s-kon').innerHTML = h;
    $('spSearch').addEventListener('input', function () {
      var q = this.value.toLowerCase().trim();
      Array.prototype.forEach.call(document.querySelectorAll('#spTable tbody tr'), function (tr) { tr.style.display = !q || tr.getAttribute('data-q').indexOf(q) >= 0 ? '' : 'none'; });
    });
  }

  // ---------- dev-03: ringkasan temuan tumbuhan (tabel siap-laporan) ----------
  function findTable(F, lang) {
    return '<figure class="rep-fig"><figcaption>' + esc(N.findingsCaption(F.place, lang)) + '</figcaption><div class="tbl-wrap rep-wrap"><table class="rep"><thead><tr>' +
      N.findCols(lang).map(function (c) { return '<th>' + esc(c) + '</th>'; }).join('') + '</tr></thead><tbody><tr>' +
      N.FIND_KEYS.map(function (k) { return '<td>' + F[k] + '</td>'; }).join('') + '</tr></tbody></table></div><p class="rep-note">' + esc(N.findingsText(F, lang)) + '</p></figure>';
  }
  function findingsBlock(g) {
    var R = S.R, lang = I18N.lang, en = lang === 'en'; // dev-07: tabel temuan mengikuti bahasa global (toggle lokal dihapus)
    var units = g.group.dim === 'all' ? R.lokasiList.map(function (l) { return E.findings(R, 'lokasi', l); }) : [E.findings(R, g.group.field, g.group.criteria)];
    var h = '<div class="rep-head"><h3>' + (en ? 'Plant findings summary ' + (g.group.dim === 'all' ? 'by site' : '· ' + esc(tm(g.group.name))) : 'Ringkasan temuan tumbuhan ' + (g.group.dim === 'all' ? 'per lokasi' : '· ' + esc(g.group.name))) + '</h3></div>' +
      '<p class="sub">' + (en ? 'Table format for forest inventory reports / Project Descriptions. Click <b>Copy table</b> and paste (Ctrl+V) straight into Word; the table title is written above it so you can use your own Word caption numbering.' :
        'Format tabel laporan forest inventory / Project Description. Klik <b>Salin tabel</b> lalu tempel (Ctrl+V) langsung di Word; judul tabel ditulis di atasnya agar Anda bisa memakai penomoran caption Word sendiri.') + '</p>';
    h += '<div class="rep-grid">' + units.map(function (F) { return findTable(F, lang); }).join('') + '</div>';
    if (g.group.dim === 'all' && units.length > 1) {
      var all = E.findings(R, null, null);
      h += '<figure class="rep-fig wide"><figcaption>' + (en ? 'Plants findings summary by site' : 'Rekap temuan tumbuhan per lokasi') + '</figcaption><div class="tbl-wrap rep-wrap"><table class="rep"><thead><tr><th>' + (en ? 'Site' : 'Lokasi') + '</th>' +
        N.findCols(lang).map(function (c) { return '<th>' + esc(c) + '</th>'; }).join('') + '</tr></thead><tbody>' +
        units.map(function (F) { return '<tr><td>' + esc(tm(F.place)) + '</td>' + N.FIND_KEYS.map(function (k) { return '<td>' + F[k] + '</td>'; }).join('') + '</tr>'; }).join('') +
        '<tr class="tot"><td>' + (en ? 'All sites (unique species)' : 'Seluruh lokasi (spesies unik)') + '</td>' + N.FIND_KEYS.map(function (k) { return '<td>' + all[k] + '</td>'; }).join('') + '</tr></tbody></table></div>' +
        '<p class="rep-note">' + esc(en ? 'The all-sites row counts unique species, so it is not the sum of the site rows.' : 'Baris seluruh lokasi menghitung spesies unik, jadi bukan penjumlahan baris lokasi.') + ' ' + esc(N.findingsText(all, lang)) + '</p></figure>';
    }
    return h;
  }

  // ---------- dev-03: salin tabel ke Word ----------
  var KEEP_TAGS = { I: 1, EM: 1, B: 1, STRONG: 1, BR: 1, SUB: 1 };
  function cleanCell(c) {
    var x = c.cloneNode(true);
    Array.prototype.forEach.call(x.querySelectorAll('sup.help, button, input, select'), function (n) { n.remove(); });
    Array.prototype.forEach.call(x.querySelectorAll('.iucn'), function (n) { n.replaceWith(document.createTextNode(n.getAttribute('data-code') || n.textContent)); });
    (function walk(node) {
      Array.prototype.slice.call(node.childNodes).forEach(function (ch) {
        if (ch.nodeType !== 1) return;
        walk(ch);
        if (KEEP_TAGS[ch.tagName]) { Array.prototype.slice.call(ch.attributes).forEach(function (a) { ch.removeAttribute(a.name); }); return; }
        while (ch.firstChild) ch.parentNode.insertBefore(ch.firstChild, ch);
        ch.remove();
      });
    })(x);
    return x.innerHTML.replace(/\s+/g, ' ').trim();
  }
  function tableForWord(table) {
    var base = 'border:1px solid #000000;padding:2pt 4pt;font-family:Arial,sans-serif;font-size:9pt;vertical-align:middle;';
    var html = '<table border="1" cellspacing="0" cellpadding="0" width="100%" style="width:100%;border-collapse:collapse;border:1px solid #000000;">', tsv = [];
    Array.prototype.forEach.call(table.rows, function (tr) {
      if (tr.style.display === 'none' || tr.hidden) return;
      var line = [];
      html += '<tr>';
      Array.prototype.forEach.call(tr.cells, function (c) {
        var cs = getComputedStyle(c), head = c.tagName === 'TH', al = cs.textAlign === 'right' ? 'right' : (cs.textAlign === 'center' ? 'center' : 'left');
        var bold = head || parseInt(cs.fontWeight, 10) >= 600 || tr.classList.contains('tot');
        var st = base + 'text-align:' + al + ';' + (bold ? 'font-weight:bold;' : ''), attr = '';
        var badge = c.querySelector('.iucn');
        if (head) { st += 'background:#000000;color:#FFFFFF;'; attr = ' bgcolor="#000000"'; }
        else if (badge && IUCN[badge.getAttribute('data-code')]) { var ic = IUCN[badge.getAttribute('data-code')]; st += 'background:' + ic.bg + ';color:' + ic.fg + ';font-weight:bold;text-align:center;'; attr = ' bgcolor="' + ic.bg + '"'; }
        var span = (c.colSpan > 1 ? ' colspan="' + c.colSpan + '"' : '') + (c.rowSpan > 1 ? ' rowspan="' + c.rowSpan + '"' : '');
        var inner = cleanCell(c);
        html += '<' + (head ? 'th' : 'td') + span + attr + ' style="' + st + '"><p style="margin:0;text-align:' + al + ';line-height:normal">' + (inner || '&nbsp;') + '</p></' + (head ? 'th' : 'td') + '>';
        var tmp = document.createElement('div'); tmp.innerHTML = inner; line.push(tmp.textContent.replace(/\t/g, ' '));
      });
      html += '</tr>'; tsv.push(line.join('\t'));
    });
    return { html: html + '</table>', text: tsv.join('\r\n') };
  }
  function legacyCopy(html, text) {
    var ok = false;
    function on(e) { e.clipboardData.setData('text/html', html); e.clipboardData.setData('text/plain', text); e.preventDefault(); ok = true; }
    document.addEventListener('copy', on);
    try { document.execCommand('copy'); } finally { document.removeEventListener('copy', on); }
    if (!ok) throw new Error(tr('Clipboard tidak tersedia', 'Clipboard not available'));
  }
  function copyTable(table, btn) {
    var t = tableForWord(table), old = btn.innerHTML;
    var done = function () { btn.innerHTML = tr('✓ Tersalin', '✓ Copied'); btn.classList.add('ok'); setTimeout(function () { btn.innerHTML = old; btn.classList.remove('ok'); }, 1600); };
    var fail = function (e) { console.warn(e); alert(tr('Tabel tidak bisa disalin otomatis di browser ini. Blok tabel dengan mouse lalu tekan Ctrl+C.', 'The table could not be copied automatically in this browser. Select the table with the mouse and press Ctrl+C.')); };
    try { legacyCopy(t.html, t.text); done(); }
    catch (e) {
      if (navigator.clipboard && window.ClipboardItem) navigator.clipboard.write([new ClipboardItem({ 'text/html': new Blob([t.html], { type: 'text/html' }), 'text/plain': new Blob([t.text], { type: 'text/plain' }) })]).then(done, fail);
      else fail(e);
    }
  }
  function decorateTables() {
    Array.prototype.forEach.call(document.querySelectorAll('#results .tbl-wrap'), function (w) {
      if (w.previousElementSibling && w.previousElementSibling.classList.contains('tbl-tools')) return;
      if (!w.querySelector('table')) return;
      var bar = document.createElement('div'); bar.className = 'tbl-tools';
      bar.innerHTML = '<button type="button" class="copy-btn" title="' + tr('Salin tabel (format Word: header hitam, garis tepi, nama ilmiah miring) lalu tempel dengan Ctrl+V', 'Copy the table (Word format: black header, borders, italic scientific names), then paste with Ctrl+V') + '">' + tr('⧉ Salin tabel', '⧉ Copy table') + '</button>';
      w.parentNode.insertBefore(bar, w);
    });
  }

  // ---------- dev-03: lampiran DOCX ----------
  var DX_KEY = 'eboni.docx.v1';
  function dxSaved() { try { return JSON.parse(localStorage.getItem(DX_KEY) || '{}'); } catch (e) { return {}; } }
  function dxUnits() {
    var scope = document.querySelector('input[name="dxScope"]:checked').value, box = $('dxUnits');
    if (scope === 'all') { box.innerHTML = '<span class="hint">' + tr('Satu bagian berisi seluruh data.', 'One section containing all data.') + '</span>'; $('dxIncAllRow').style.display = 'none'; return; }
    $('dxIncAllRow').style.display = '';
    var was = {}; Array.prototype.forEach.call(box.querySelectorAll('[name="dxUnit"]'), function (el) { was[el.value] = el.checked; });
    box.innerHTML = dimGroups(scope).map(function (g) { return '<label class="ck"><input type="checkbox" name="dxUnit" value="' + g.group.code + '"' + (was[g.group.code] === false ? '' : ' checked') + '> ' + esc(tm(g.group.name)) + ' <span class="hint">(' + nPlots(g.nPlot) + ')</span></label>'; }).join('') || '<span class="hint">' + tr('Tidak ada kelompok ' + scope + '.', 'No ' + dimWord(scope) + ' groups.') + '</span>';
  }
  function openDocx() {
    var sv = dxSaved(), form = $('dxForm');
    if (sv.sections) Object.keys(sv.sections).forEach(function (k) { var el = form.querySelector('[name="dxSec"][value="' + k + '"]'); if (el) el.checked = !!sv.sections[k]; });
    ['charts', 'narr', 'landscape'].forEach(function (k) { if (sv[k] != null) $('dx_' + k).checked = !!sv[k]; });
    if (sv.topN != null) $('dx_topN').value = String(sv.topN);
    if (sv.title) $('dx_title').value = sv.title;
    if (sv.prefix != null) $('dx_prefix').value = sv.prefix;
    $('dx_lang').value = I18N.lang; // dev-07: bahasa lampiran bawaan = bahasa antarmuka saat dialog dibuka
    dxTitleLang();
    var sc = sv.scope && (sv.scope === 'all' || dimGroups(sv.scope).length) ? sv.scope : (S.R.lokasiList.length > 1 ? 'lokasi' : 'all');
    form.querySelector('input[name="dxScope"][value="' + sc + '"]').checked = true;
    Array.prototype.forEach.call(form.querySelectorAll('input[name="dxScope"]'), function (r) { if (r.value !== 'all') r.disabled = !dimGroups(r.value).length; });
    dxUnits();
    $('dxMsg').textContent = '';
    $('dxDlg').showModal();
  }
  function readDocxOpt() {
    var form = $('dxForm'), sections = {};
    Array.prototype.forEach.call(form.querySelectorAll('[name="dxSec"]'), function (el) { sections[el.value] = el.checked; });
    var scope = form.querySelector('input[name="dxScope"]:checked').value;
    return {
      scope: scope, units: scope === 'all' ? null : Array.prototype.map.call(form.querySelectorAll('[name="dxUnit"]:checked'), function (el) { return el.value; }),
      includeAll: scope !== 'all' && $('dx_incAll').checked, sections: sections, topN: parseInt($('dx_topN').value, 10) || 0,
      charts: $('dx_charts').checked, narr: $('dx_narr').checked, landscape: $('dx_landscape').checked, lang: $('dx_lang').value,
      title: $('dx_title').value.trim() || ($('dx_lang').value === 'en' ? DX_TITLE.en : RP.DEFAULTS.title), prefix: $('dx_prefix').value
    };
  }
  // dev-07: judul bawaan lampiran mengikuti bahasa lampiran (judul yang sudah diubah pengguna tidak disentuh)
  var DX_TITLE = { id: 'Lampiran Hasil Analisis Vegetasi', en: 'Vegetation Analysis Results Appendix' };
  var TP_TITLE = { id: 'Laporan Analisis Vegetasi', en: 'Vegetation Analysis Report' };
  function swapDefault(el, map, lang) { var v = el.value.trim(); if (!v || v === map.id || v === map.en) el.value = map[lang === 'en' ? 'en' : 'id']; }
  function dxTitleLang() { swapDefault($('dx_title'), DX_TITLE, $('dx_lang').value); }
  // ---------- dev-04: mode terang / gelap ----------
  var THEME_KEY = 'eboni.theme';
  function applyTheme(t, save) {
    document.documentElement.setAttribute('data-theme', t);
    C.setTheme(t);
    themeLabels(t);
    if (save) try { localStorage.setItem(THEME_KEY, t); } catch (e) { /* abaikan */ }
    if (S.R) renderAll();
  }
  function themeLabels(t) {
    $('btnTheme').setAttribute('aria-label', t === 'dark' ? tr('Mode gelap aktif. Klik untuk mode terang', 'Dark mode on. Click for light mode') : tr('Mode terang aktif. Klik untuk mode gelap', 'Light mode on. Click for dark mode'));
    $('btnTheme').title = t === 'dark' ? tr('Ganti ke mode terang', 'Switch to light mode') : tr('Ganti ke mode gelap', 'Switch to dark mode');
  }
  function makeDocx(ev) {
    ev.preventDefault();
    var o = readDocxOpt(), R = S.R;
    if (o.scope !== 'all' && !o.units.length && !o.includeAll) { $('dxMsg').textContent = tr('Pilih minimal satu ' + o.scope + '.', 'Select at least one ' + dimWord(o.scope) + '.'); return; }
    if (!Object.keys(o.sections).some(function (k) { return o.sections[k]; })) { $('dxMsg').textContent = tr('Pilih minimal satu isi lampiran.', 'Select at least one appendix section.'); return; }
    try { localStorage.setItem(DX_KEY, JSON.stringify(o)); } catch (e) { /* abaikan */ }
    var btn = $('dxGo'), old = btn.innerHTML; btn.disabled = true; btn.innerHTML = '<span class="loading"></span> ' + tr('Menyusun DOCX…', 'Building DOCX…');
    var groups = o.scope === 'all' ? [R.results[0]] : R.results.filter(function (g) { return g.group.dim === o.scope && o.units.indexOf(g.group.code) >= 0; });
    if (o.includeAll) groups.unshift(R.results[0]);
    var images = {}, jobs = [];
    function job(key, svg) { jobs.push(C.svgToPng(svg, 2).then(function (img) { images[key] = img; }, function (e) { console.warn('Grafik dilewati:', key, e); })); }
    var lang = o.lang, X_ = function (id, en) { return I18N.Lx(lang, id, en); }; // grafik lampiran dalam bahasa lampiran
    if (o.charts) C.withLight(function () { groups.forEach(function (g) {
      var gn = tm(g.group.name, lang);
      if (o.sections.inp) LEVELS.forEach(function (L) { var l = g.levels[L]; if (l.S) job(g.group.code + '_' + L, C.inpBars(l.rows, l.useDR, { title: X_('INP tertinggi: ', 'Highest IVI: ') + lv(L, lang) + ' · ' + gn, width: 760, lang: lang })); });
      if (o.sections.str) job('dia_' + g.group.code, C.vbar(diamItems(g, lang), { title: X_('Sebaran kelas diameter: ', 'Diameter class distribution: ') + gn, xLabel: X_('Kelas DBH [cm]', 'DBH class [cm]'), unit: 'cm', valueUnit: 'ind/ha', width: 560, left: 52, lang: lang }));
      if (o.sections.div && o.narr && g.group.dim === 'all') cmpDims().forEach(function (dim) {
        var dh = divOpt('H', lang);
        job('sum_' + dim + '_H', C.groupedBars(levelCats(lang), seriesFor(dimGroups(dim), 'H', lang), Object.assign({ width: 520, height: 300 }, dh, { title: dh.title + X_(' per ', ' by ') + dimWord(dim, lang) })));
      });
    }); });
    Promise.all(jobs).then(function () {
      var doc = RP.build(window.docx, R, Object.assign({}, o, { fileName: S.fileName, version: X.APP.version, images: images }));
      return window.docx.Packer.toBlob(doc);
    }).then(function (blob) {
      var stamp = new Date().toISOString().slice(0, 10).replace(/-/g, '');
      var base_ = S.fileName.replace(/\.[^.]+$/, '').replace(/[^\w\-]+/g, '_');
      download(blob, lang === 'en' ? 'EBONI_appendix_' + base_ + '_' + (o.scope === 'all' ? 'all' : 'by_' + dimWord(o.scope, 'en')) + '_' + stamp + '.docx'
        : 'EBONI_lampiran_' + base_ + '_' + (o.scope === 'all' ? 'semua' : 'per' + o.scope) + '_' + stamp + '.docx');
      $('dxDlg').close();
    }).catch(function (e) { console.error(e); $('dxMsg').textContent = tr('Gagal membuat DOCX: ', 'Failed to create the DOCX: ') + e.message; })
      .then(function () { btn.disabled = false; btn.innerHTML = old; });
  }

  function renderQA() {
    var R = S.R, t = R.totals, hm = R.headerMap;
    var lvC = {}; LEVELS.forEach(function (L) { lvC[L] = R.records.filter(function (r) { return r.include && r.level === L; }).length; });
    var h = '<h2><span class="num">7</span>' + tr('Audit data (QA/QC)', 'Data audit (QA/QC)') + '</h2><p class="sub">' + tr('Pemeriksaan otomatis sebelum analisis. Nomor baris mengacu pada baris di file CSV (header = baris 1).', 'Automatic checks before the analysis. Row numbers refer to rows in the CSV file (header = row 1).') + '</p>';
    h += '<div class="kpis">' + kpi(t.rows, tr('Baris terbaca', 'Rows read')) + kpi(t.alive, tr('Individu hidup', 'Live individuals')) + kpi(t.dead, tr('Mati (dikeluarkan)', 'Dead (excluded)')) + kpi(t.empty, tr('Penanda plot kosong', 'Empty-plot markers')) + kpi(t.plots, tr('Plot unik', 'Unique plots')) + kpi(t.strata, tr('Stratum', 'Strata')) + kpi(R.issues.filter(function (i) { return i.level !== 'info'; }).length, tr('Peringatan/galat', 'Warnings/errors')) + '</div>';
    h += '<p class="hint">' + tr('Individu per tingkat: ', 'Individuals per level: ') + LEVELS.map(function (L) { return lv(L) + ' <b>' + lvC[L] + '</b>'; }).join(' · ') + tr('. Pemisah CSV terdeteksi: <code>', '. Detected CSV separator: <code>') + (R.delimiter === '\t' ? 'TAB' : R.delimiter) + tr('</code>. Kolom dikenali: ', '</code>. Recognised columns: ') +
      Object.keys(hm.map).map(function (k) { return '<code>' + k + '</code>←"' + esc(hm.headers[hm.map[k]]) + '"'; }).join(', ') + '.</p>';
    // Pembakuan stratum
    var seen = {}, order = [];
    R.records.forEach(function (r) {
      var k = r.stratumInput + '→' + r.stratumRow;
      if (!seen[k]) { seen[k] = { input: r.stratumInput, out: r.stratumRow, how: E.normStratum(r.stratumInput).how, rows: 0, plots: {} }; order.push(k); }
      seen[k].rows++; seen[k].plots[r.plotKey] = 1;
    });
    var HOW = { baku: ['hi', tr('Sudah baku', 'Already standard')], alias: ['mid', tr('Dibakukan', 'Standardised')], tidak_baku: ['lo', tr('Tidak baku', 'Non-standard')], kosong: ['lo', tr('Kosong', 'Blank')] };
    h += '<h3>' + tr('Pembakuan stratum', 'Stratum standardisation') + '</h3><div class="tbl-wrap"><table><thead><tr>' + th(tr('Nilai di CSV', 'Value in CSV'), null, 1) + th(tr('Stratum baku', 'Standard stratum'), 'stratum', 1) + th('Status') + th(tr('Baris', 'Rows')) + th('Plot', 'plot') + '</tr></thead><tbody>' +
      order.map(function (k) { var o = seen[k], hw = HOW[o.how]; return '<tr><td class="t">' + (o.input ? esc(o.input) : '<span class="hint">' + tr('(kosong)', '(blank)') + '</span>') + '</td><td class="t"><b>' + esc(tm(o.out)) + '</b></td><td><span class="pill ' + hw[0] + '">' + hw[1] + '</span></td><td>' + o.rows + '</td><td>' + Object.keys(o.plots).length + '</td></tr>'; }).join('') +
      '</tbody></table></div><p class="hint">' + tr('Daftar baku: ', 'Standard list: ') + E.STRATA.map(function (s) { return esc(tm(s.name)); }).join(' · ') + '. ' + esc(E.stratumAliasHelp()) + tr(' Satu plot hanya boleh berisi satu stratum.', ' Each plot may contain only one stratum.') + '</p>';
    if (R.issues.length) {
      h += '<h3>' + tr('Temuan validasi', 'Validation findings') + '</h3><div class="tbl-wrap"><table><thead><tr><th class="t">' + tr('Tingkat', 'Severity') + '</th><th class="t">' + tr('Kode', 'Code') + '</th><th>' + tr('Baris CSV', 'CSV row') + '</th><th class="t">' + tr('Keterangan', 'Description') + '</th></tr></thead><tbody>' +
        R.issues.map(function (i) { return '<tr><td class="t"><span class="pill ' + (i.level === 'error' ? 'lo' : i.level === 'warning' ? 'mid' : 'hi') + '">' + i.level + '</span></td><td class="t"><code>' + i.code + '</code></td><td>' + (i.row || '–') + '</td><td class="t" style="white-space:normal">' + esc(i.msg) + '</td></tr>'; }).join('') + '</tbody></table></div>';
    } else h += '<div class="alert ok">' + tr('Tidak ada temuan. Data siap dianalisis.', 'No findings. The data are ready for analysis.') + '</div>';
    $('s-qa').innerHTML = h;
  }

  function renderMethod() {
    var P = S.R.params, pl = S.R.pooling;
    if (I18N.lang === 'en') { $('s-met').innerHTML = methodEn(P, pl); return; }
    $('s-met').innerHTML = '<h2><span class="num">8</span>Metode &amp; rujukan</h2><div class="grid2"><div>' +
      '<h4>Stratifikasi</h4><p>Setiap plot wajib punya satu stratum dari 7 kelas baku (' + E.STRATA.map(function (s) { return s.name; }).join(', ') + '). INP, H\', E, dan Dmg dihitung untuk seluruh data, per lokasi, dan per stratum. Stratum ditetapkan sebelum analisis (a priori), bukan disimpulkan dari hasil indeks.</p>' +
      '<h4>Desain plot (' + E.PLOT_SHAPES[P.plotShape].name + ')</h4><p>' + LEVELS.map(function (L) { return L + ' ' + esc(E.plotDesc(P, L)); }).join(', ') +
      '. Luas sampel tingkat = luas sub-plot (' + E.PLOT_SHAPES[P.plotShape].formula + ') × N_plot, dengan N_plot = jumlah plot unik (termasuk plot tanpa individu).</p>' +
      '<h4>Tingkat pertumbuhan</h4><p>' + LEVELS.map(function (L) { return '<b>' + L + '</b>: ' + esc(E.levelCriteria(P, L)); }).join('; ') + '.</p>' +
      '<h4>Indeks Nilai Penting (Curtis &amp; McIntosh 1951)</h4><div class="formula">K = ni / A · KR = K / ΣK × 100</div><br><div class="formula">F = plot<sub>i</sub> / N<sub>plot</sub> · FR = F / ΣF × 100</div><br><div class="formula">D = ΣLBDS / A · DR = D / ΣD × 100 · LBDS = ¼π(DBH/100)²</div><br><div class="formula">INP = KR + FR + DR (tiang, pohon) · KR + FR (semai, pancang)</div>' +
      '<h4>Shannon-Wiener (Shannon &amp; Weaver 1949)</h4><div class="formula">H\' = −Σ p<sub>i</sub> ln p<sub>i</sub>, p<sub>i</sub> = n<sub>i</sub>/N</div><p class="hint">&lt; 1 rendah · 1–3 sedang · &gt; 3 tinggi</p>' +
      '<h4>Margalef (1958)</h4><div class="formula">Dmg = (S − 1) / ln N</div><p class="hint">&lt; 2,5 rendah · 2,5–4 sedang · &gt; 4 tinggi</p>' +
      '<h4>Pielou (1966)</h4><div class="formula">E = H\' / ln S</div><p class="hint">≤ 0,30 rendah · 0,30–0,60 sedang · &gt; 0,60 tinggi</p>' +
      '<h4>Sørensen (1948) &amp; Morisita-Horn (Horn 1966)</h4><div class="formula">IS = 2c / (a + b) × 100%</div><br><div class="formula">C<sub>MH</sub> = 2 Σ a<sub>i</sub>b<sub>i</sub> / [(d<sub>a</sub> + d<sub>b</sub>) N<sub>a</sub> N<sub>b</sub>], d = Σn<sub>i</sub>² / N²</div>' +
      '<p class="hint">IS: &lt; 25 sangat rendah · 25–50 rendah-sedang · 50–75 tinggi · ≥ 75 sangat tinggi. MH dihitung per tingkat agar ukuran plotnya sama. Ambang gabung: IS ≥ ' + pl.IS + '%, MH ≥ ' + f(pl.MH, 1) + ', ≥ ' + pl.minPlots + ' plot per kelompok.</p>' +
      '<h4>Struktur tegakan</h4><div class="formula">N/ha<sub>kelas</sub> = Σ<sub>tingkat</sub> n<sub>kelas,tingkat</sub> / A<sub>tingkat</sub></div>' +
      '</div><div><h4>Aturan pembersihan data</h4><ul class="refs"><li>Baris dengan status/nama lokal berisi "mati"/"dead" dikeluarkan dari semua indeks, tetapi plotnya tetap dihitung di N_plot.</li><li>Nama ilmiah kosong + DBH = tinggi = 0 → penanda <b>plot kosong</b> (plot tetap dihitung).</li><li>Nama ilmiah kosong lainnya → <b>Indet.</b> (+ nama lokal bila ada).</li><li>Penulisan nama ilmiah tidak peka huruf besar/kecil dan spasi ganda dirapatkan.</li><li>Stratum dibakukan ke 7 kelas (mis. "Hutan Rawa Sekunder" → Hutan Rawa). Satu plot = satu stratum.</li><li>DBH &gt; ' + P.dbhWarn + ' cm ditandai di QA/QC (cek kemungkinan keliling/CBH).</li></ul>' +
      '<h4>Rujukan</h4><ul class="refs"><li>BSN (2011). SNI 7724:2011 Pengukuran dan penghitungan cadangan karbon: pengukuran lapangan untuk penaksiran cadangan karbon hutan.</li><li>BSN (2010). SNI 7645:2010 Klasifikasi penutup lahan.</li><li>Chao, A. dkk. (2014). Ecological Monographs 84(1): 45–67.</li><li>Curtis, J.T. &amp; McIntosh, R.P. (1951). Ecology 32(3): 476–496.</li><li>English, S., Wilkinson, C. &amp; Baker, V. (1997). <i>Survey Manual for Tropical Marine Resources</i>, ed. 2. AIMS.</li><li>Horn, H.S. (1966). American Naturalist 100: 419–424.</li><li>IUCN (2012). <i>Red List Categories and Criteria</i> v3.1, ed. 2.</li><li>Magurran, A.E. (2004). <i>Measuring Biological Diversity</i>. Blackwell.</li><li>Margalef, R. (1958). General Systems 3: 36–71.</li><li>Morisita, M. (1959). Mem. Fac. Sci. Kyushu Univ. Ser. E (Biol.) 3: 65–80.</li><li>Mueller-Dombois, D. &amp; Ellenberg, H. (1974). <i>Aims and Methods of Vegetation Ecology</i>. Wiley.</li><li>Pielou, E.C. (1966). J. Theor. Biol. 13: 131–144.</li><li>Shannon, C.E. &amp; Weaver, W. (1949). <i>The Mathematical Theory of Communication</i>.</li><li>Soerianegara, I. &amp; Indrawan, A. (2005). <i>Ekologi Hutan Indonesia</i>. Fahutan IPB.</li><li>Sørensen, T. (1948). Biol. Skr. 5(4): 1–34.</li><li>Wolda, H. (1981). Oecologia 50: 296–302.</li></ul></div></div>';
  }

  function methodEn(P, pl) {
    var SH = E.plotShape(P.plotShape);
    return '<h2><span class="num">8</span>Methods &amp; references</h2><div class="grid2"><div>' +
      '<h4>Stratification</h4><p>Every plot must have one stratum from the 7 standard classes (' + E.STRATA.map(function (s) { return tm(s.name); }).join(', ') + '). The IVI, H\', E and Dmg are calculated for all data, per site and per stratum. Strata are set before the analysis (a priori), not inferred from the index results.</p>' +
      '<h4>Plot design (' + SH.name + ')</h4><p>' + LEVELS.map(function (L) { return lv(L) + ' ' + esc(E.plotDesc(P, L)); }).join(', ') +
      '. Sample area per level = sub-plot area (' + SH.formula + ') × N_plot, where N_plot = number of unique plots (including plots without individuals).</p>' +
      '<h4>Growth levels</h4><p>' + LEVELS.map(function (L) { return '<b>' + lv(L) + '</b>: ' + esc(E.levelCriteria(P, L)); }).join('; ') + '.</p>' +
      '<h4>Importance Value Index (Curtis &amp; McIntosh 1951)</h4><div class="formula">D = ni / A · RD = D / ΣD × 100</div><br><div class="formula">F = plot<sub>i</sub> / N<sub>plot</sub> · RF = F / ΣF × 100</div><br><div class="formula">Do = ΣBA / A · RDo = Do / ΣDo × 100 · BA = ¼π(DBH/100)²</div><br><div class="formula">IVI = RD + RF + RDo (poles, trees) · RD + RF (seedlings, saplings)</div>' +
      '<h4>Shannon-Wiener (Shannon &amp; Weaver 1949)</h4><div class="formula">H\' = −Σ p<sub>i</sub> ln p<sub>i</sub>, p<sub>i</sub> = n<sub>i</sub>/N</div><p class="hint">&lt; 1 low · 1–3 moderate · &gt; 3 high</p>' +
      '<h4>Margalef (1958)</h4><div class="formula">Dmg = (S − 1) / ln N</div><p class="hint">&lt; 2.5 low · 2.5–4 moderate · &gt; 4 high</p>' +
      '<h4>Pielou (1966)</h4><div class="formula">E = H\' / ln S</div><p class="hint">≤ 0.30 low · 0.30–0.60 moderate · &gt; 0.60 high</p>' +
      '<h4>Sørensen (1948) &amp; Morisita-Horn (Horn 1966)</h4><div class="formula">IS = 2c / (a + b) × 100%</div><br><div class="formula">C<sub>MH</sub> = 2 Σ a<sub>i</sub>b<sub>i</sub> / [(d<sub>a</sub> + d<sub>b</sub>) N<sub>a</sub> N<sub>b</sub>], d = Σn<sub>i</sub>² / N²</div>' +
      '<p class="hint">IS: &lt; 25 very low · 25–50 low to moderate · 50–75 high · ≥ 75 very high. MH is calculated per growth level so that plot sizes are equal. Pooling thresholds: IS ≥ ' + pl.IS + '%, MH ≥ ' + f(pl.MH, 1) + ', ≥ ' + pl.minPlots + ' plots per group.</p>' +
      '<h4>Stand structure</h4><div class="formula">N/ha<sub>class</sub> = Σ<sub>level</sub> n<sub>class,level</sub> / A<sub>level</sub></div>' +
      '</div><div><h4>Data cleaning rules</h4><ul class="refs"><li>Rows whose status/local name contains "mati"/"dead" are excluded from all indices, but their plots still count towards N_plot.</li><li>Blank scientific name + DBH = height = 0 → <b>empty plot</b> marker (the plot is still counted).</li><li>Other blank scientific names → <b>Indet.</b> (+ local name if available).</li><li>Scientific names are matched case-insensitively and double spaces are collapsed.</li><li>Strata are standardised to the 7 classes (e.g. "Hutan Rawa Sekunder" → Swamp Forest). One plot = one stratum.</li><li>DBH &gt; ' + P.dbhWarn + ' cm is flagged in QA/QC (possible circumference/CBH entry).</li></ul>' +
      '<h4>References</h4><ul class="refs"><li>BSN (2011). SNI 7724:2011 Pengukuran dan penghitungan cadangan karbon: pengukuran lapangan untuk penaksiran cadangan karbon hutan [Measurement and calculation of carbon stocks: field measurement for estimating forest carbon stocks].</li><li>BSN (2010). SNI 7645:2010 Klasifikasi penutup lahan [Land cover classification].</li><li>Chao, A. et al. (2014). Ecological Monographs 84(1): 45–67.</li><li>Curtis, J.T. &amp; McIntosh, R.P. (1951). Ecology 32(3): 476–496.</li><li>English, S., Wilkinson, C. &amp; Baker, V. (1997). <i>Survey Manual for Tropical Marine Resources</i>, 2nd ed. AIMS.</li><li>Horn, H.S. (1966). American Naturalist 100: 419–424.</li><li>IUCN (2012). <i>Red List Categories and Criteria</i> v3.1, 2nd ed.</li><li>Magurran, A.E. (2004). <i>Measuring Biological Diversity</i>. Blackwell.</li><li>Margalef, R. (1958). General Systems 3: 36–71.</li><li>Morisita, M. (1959). Mem. Fac. Sci. Kyushu Univ. Ser. E (Biol.) 3: 65–80.</li><li>Mueller-Dombois, D. &amp; Ellenberg, H. (1974). <i>Aims and Methods of Vegetation Ecology</i>. Wiley.</li><li>Pielou, E.C. (1966). J. Theor. Biol. 13: 131–144.</li><li>Shannon, C.E. &amp; Weaver, W. (1949). <i>The Mathematical Theory of Communication</i>.</li><li>Soerianegara, I. &amp; Indrawan, A. (2005). <i>Ekologi Hutan Indonesia</i> [Indonesian Forest Ecology]. Fahutan IPB.</li><li>Sørensen, T. (1948). Biol. Skr. 5(4): 1–34.</li><li>Wolda, H. (1981). Oecologia 50: 296–302.</li></ul></div></div>';
  }

  // ---------- Penelusuran (trace) ----------
  function openTrace(key) {
    var g = curGroup(), L = S.level, l = g.levels[L], x = l.rows.filter(function (r) { return r.key === key; })[0];
    if (!x) return;
    var recs = S.R.records.filter(function (r) { return r.include && r.level === L && r.speciesKey === key && inGroup(r, g); });
    var plots = {}; recs.forEach(function (r) { plots[r.plot_id + ' (' + r.lokasi + ')'] = 1; });
    var sheet = g.group.code + '_' + (I18N.lang === 'en' ? { Semai: 'Seedling', Pancang: 'Sapling', Tiang: 'Pole', Pohon: 'Tree' }[L] : L);
    S.trace = key;
    $('drTitle').innerHTML = sp(x.name) + ' · ' + lv(L) + ' · ' + esc(tm(g.group.name));
    if (I18N.lang === 'en') { traceEn(g, L, l, x, recs, plots, sheet); return; }
    var c = '<span class="c">// Luas sampel</span>\n' +
      'Luas 1 plot  = ' + ({ circle: 'π × r² = π × ' + f(l.size) + '²', square: 's × s = ' + f(l.size) + ' × ' + f(l.size), area: 'A (diisi langsung)' }[l.shape]) + ' = ' + f(l.plotArea, 2) + ' m² = ' + f(l.plotHa, 6) + ' ha\n' +
      'N_plot       = ' + l.nPlot + ' plot  →  A = ' + f(l.plotHa, 6) + ' × ' + l.nPlot + ' = <span class="k">' + f(l.area, 4) + ' ha</span>\n\n' +
      '<span class="c">// Kerapatan</span>\n' +
      'ni           = <span class="k">' + x.ni + '</span> individu\n' +
      'K            = ni / A = ' + x.ni + ' / ' + f(l.area, 4) + ' = <span class="k">' + f(x.K) + ' ind/ha</span>\n' +
      'KR           = K / ΣK × 100 = ' + f(x.K) + ' / ' + f(l.Ktot) + ' × 100 = <span class="k">' + f(x.KR) + ' %</span>\n\n' +
      '<span class="c">// Frekuensi</span>\n' +
      'Plot ditemukan = <span class="k">' + x.nPlotSp + '</span> (' + Object.keys(plots).join(', ') + ')\n' +
      'F            = ' + x.nPlotSp + ' / ' + l.nPlot + ' = ' + f(x.F, 4) + '\n' +
      'FR           = F / ΣF × 100 = ' + f(x.F, 4) + ' / ' + f(l.Ftot, 4) + ' × 100 = <span class="k">' + f(x.FR) + ' %</span>\n';
    if (l.useDR) c += '\n<span class="c">// Dominansi</span>\n' +
      'LBDS         = Σ ¼π(DBH/100)² = <span class="k">' + f(x.lbds, 5) + ' m²</span>\n' +
      'D            = LBDS / A = ' + f(x.lbds, 5) + ' / ' + f(l.area, 4) + ' = ' + f(x.D, 4) + ' m²/ha\n' +
      'DR           = D / ΣD × 100 = ' + f(x.D, 4) + ' / ' + f(l.Dtot, 4) + ' × 100 = <span class="k">' + f(x.DR) + ' %</span>\n';
    c += '\n<span class="c">// Indeks Nilai Penting</span>\n' +
      'INP          = KR + FR' + (l.useDR ? ' + DR' : '') + ' = ' + f(x.KR) + ' + ' + f(x.FR) + (l.useDR ? ' + ' + f(x.DR) : '') + ' = <span class="k">' + f(x.INP) + ' %</span>  (rank ' + x.rank + ' dari ' + l.S + ')\n\n' +
      '<span class="c">// Komponen Shannon-Wiener</span>\n' +
      'pi           = ni / N = ' + x.ni + ' / ' + l.N + ' = ' + f(x.pi, 4) + '\n' +
      '−pi·ln(pi)   = <span class="k">' + f(x.hComp, 4) + '</span>';
    var h = '<div class="calc">' + c + '</div><p class="hint">Di file XLSX: sheet <b>' + sheet + '</b>, baris spesies ini (kolom berumus COUNTIFS/SUMIFS ke sheet <b>raw_data</b>).</p>' +
      '<h3>Baris data yang dihitung (' + recs.length + ')</h3><div class="tbl-wrap"><table><thead><tr><th>Baris CSV</th><th class="t">Lokasi</th><th class="t">Stratum</th><th class="t">Plot</th><th>DBH [cm]</th><th>Tinggi [m]</th><th>LBDS [m²]</th></tr></thead><tbody>' +
      recs.map(function (r) { return '<tr><td>' + r.line + '</td><td class="t">' + esc(r.lokasi) + '</td><td class="t">' + esc(r.stratum) + '</td><td class="t">' + esc(r.plot_id) + '</td><td>' + (isFinite(r.dbh) ? f(r.dbh, 1) : '–') + '</td><td>' + (isFinite(r.height) ? f(r.height, 1) : '–') + '</td><td>' + f(r.lbds, 5) + '</td></tr>'; }).join('') + '</tbody></table></div>';
    $('drBody').innerHTML = h;
    $('drawer').classList.add('open'); $('scrim').classList.add('on');
  }
  function traceEn(g, L, l, x, recs, plots, sheet) {
    var c = '<span class="c">// Sample area</span>\n' +
      'Area of 1 plot = ' + ({ circle: 'π × r² = π × ' + f(l.size) + '²', square: 's × s = ' + f(l.size) + ' × ' + f(l.size), area: 'A (entered directly)' }[l.shape]) + ' = ' + f(l.plotArea, 2) + ' m² = ' + f(l.plotHa, 6) + ' ha\n' +
      'N_plot         = ' + nPlots(l.nPlot) + '  →  A = ' + f(l.plotHa, 6) + ' × ' + l.nPlot + ' = <span class="k">' + f(l.area, 4) + ' ha</span>\n\n' +
      '<span class="c">// Density</span>\n' +
      'ni             = <span class="k">' + x.ni + '</span> ' + (x.ni === 1 ? 'individual' : 'individuals') + '\n' +
      'D              = ni / A = ' + x.ni + ' / ' + f(l.area, 4) + ' = <span class="k">' + f(x.K) + ' ind/ha</span>\n' +
      'RD             = D / ΣD × 100 = ' + f(x.K) + ' / ' + f(l.Ktot) + ' × 100 = <span class="k">' + f(x.KR) + ' %</span>\n\n' +
      '<span class="c">// Frequency</span>\n' +
      'Plots found    = <span class="k">' + x.nPlotSp + '</span> (' + Object.keys(plots).join(', ') + ')\n' +
      'F              = ' + x.nPlotSp + ' / ' + l.nPlot + ' = ' + f(x.F, 4) + '\n' +
      'RF             = F / ΣF × 100 = ' + f(x.F, 4) + ' / ' + f(l.Ftot, 4) + ' × 100 = <span class="k">' + f(x.FR) + ' %</span>\n';
    if (l.useDR) c += '\n<span class="c">// Dominance</span>\n' +
      'BA             = Σ ¼π(DBH/100)² = <span class="k">' + f(x.lbds, 5) + ' m²</span>\n' +
      'Do             = BA / A = ' + f(x.lbds, 5) + ' / ' + f(l.area, 4) + ' = ' + f(x.D, 4) + ' m²/ha\n' +
      'RDo            = Do / ΣDo × 100 = ' + f(x.D, 4) + ' / ' + f(l.Dtot, 4) + ' × 100 = <span class="k">' + f(x.DR) + ' %</span>\n';
    c += '\n<span class="c">// Importance Value Index</span>\n' +
      'IVI            = RD + RF' + (l.useDR ? ' + RDo' : '') + ' = ' + f(x.KR) + ' + ' + f(x.FR) + (l.useDR ? ' + ' + f(x.DR) : '') + ' = <span class="k">' + f(x.INP) + ' %</span>  (rank ' + x.rank + ' of ' + l.S + ')\n\n' +
      '<span class="c">// Shannon-Wiener component</span>\n' +
      'pi             = ni / N = ' + x.ni + ' / ' + l.N + ' = ' + f(x.pi, 4) + '\n' +
      '−pi·ln(pi)     = <span class="k">' + f(x.hComp, 4) + '</span>';
    var h = '<div class="calc">' + c + '</div><p class="hint">In the XLSX file: sheet <b>' + sheet + '</b>, this species\' row (formula columns with COUNTIFS/SUMIFS pointing to the <b>raw_data</b> sheet).</p>' +
      '<h3>Data rows used (' + recs.length + ')</h3><div class="tbl-wrap"><table><thead><tr><th>CSV row</th><th class="t">Site</th><th class="t">Stratum</th><th class="t">Plot</th><th>DBH [cm]</th><th>Height [m]</th><th>BA [m²]</th></tr></thead><tbody>' +
      recs.map(function (r) { return '<tr><td>' + r.line + '</td><td class="t">' + esc(tm(r.lokasi)) + '</td><td class="t">' + esc(tm(r.stratum)) + '</td><td class="t">' + esc(r.plot_id) + '</td><td>' + (isFinite(r.dbh) ? f(r.dbh, 1) : '–') + '</td><td>' + (isFinite(r.height) ? f(r.height, 1) : '–') + '</td><td>' + f(r.lbds, 5) + '</td></tr>'; }).join('') + '</tbody></table></div>';
    $('drBody').innerHTML = h;
    $('drawer').classList.add('open'); $('scrim').classList.add('on');
  }
  function closeTrace() { S.trace = null; $('drawer').classList.remove('open'); $('scrim').classList.remove('on'); }

  // ---------- Ekspor ----------
  function exportXlsx() {
    var btn = $('btnXlsx'), old = btn.innerHTML;
    btn.disabled = true; btn.innerHTML = '<span class="loading"></span> ' + tr('Menyiapkan XLSX…', 'Preparing XLSX…');
    var R = S.R, jobs = [], images = {}, prevTheme = C.theme(), lang = I18N.lang, X_ = function (id, en) { return I18N.Lx(lang, id, en); }; // XLSX mengikuti bahasa antarmuka
    C.setTheme('light'); // grafik di XLSX selalu versi terang
    function job(key, svg, scale) { jobs.push(C.svgToPng(svg, scale || 2).then(function (img) { images[key] = img; })); }
    R.results.forEach(function (g) {
      LEVELS.forEach(function (L) {
        var l = g.levels[L]; if (!l.S) return;
        job(g.group.code + '_' + L, C.inpBars(l.rows, l.useDR, { title: X_('INP tertinggi: ', 'Highest IVI: ') + lv(L, lang) + ' · ' + tm(g.group.name, lang), width: 760, lang: lang }));
      });
    });
    var dims = cmpDims();
    (dims.length ? dims : ['all']).forEach(function (dim) {
      var list = dim === 'all' ? [R.results[0]] : dimGroups(dim);
      ['H', 'E', 'Dmg', 'S'].forEach(function (k) {
        var dk = divOpt(k, lang);
        job('sum_' + dim + '_' + k, C.groupedBars(levelCats(lang), seriesFor(list, k, lang), Object.assign({ width: 520, height: 300 }, dk, { title: dk.title + (dim === 'all' ? '' : X_(' per ', ' by ') + dimWord(dim, lang)) })));
      });
      if (dim !== 'all') {
        var cls = list[0].diam.map(function (d) { return d.label; });
        job('str_' + dim, C.groupedBars(cls, list.map(function (x, i) { return { name: tm(x.group.name, lang), color: C.SERIES[i % 8], values: x.diam.map(function (d) { return d.nha; }) }; }), { title: X_('Kerapatan per kelas diameter [ind/ha] per ', 'Density per diameter class [ind/ha] by ') + dimWord(dim, lang), label: 'N/ha', width: 760, height: 320, lang: lang }));
      }
    });
    job('str_ALL', C.vbar(diamItems(R.results[0], lang), { title: X_('Sebaran kelas diameter: ', 'Diameter class distribution: ') + tm(R.results[0].group.name, lang), xLabel: X_('Kelas DBH [cm]', 'DBH class [cm]'), unit: 'cm', valueUnit: 'ind/ha', width: 560, left: 52, lang: lang }));
    C.setTheme(prevTheme);
    jobs.push(C.svgToPng($('logoIcon').outerHTML.replace('<svg ', '<svg width="512" height="512" '), 1).then(function (img) { images.logo = img; }));
    jobs = jobs.map(function (j) { return j.catch(function (e) { console.warn('Grafik tidak bisa disisipkan:', e); }); });
    Promise.all(jobs).then(function () {
      var wb = X.build(window.ExcelJS, R, { fileName: S.fileName, images: images, lang: lang });
      return wb.xlsx.writeBuffer();
    }).then(function (buf) {
      var stamp = new Date().toISOString().slice(0, 10).replace(/-/g, '');
      var base_ = S.fileName.replace(/\.[^.]+$/, '').replace(/[^\w\-]+/g, '_');
      download(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), (lang === 'en' ? 'EBONI_analysis_' : 'EBONI_analisis_') + base_ + '_' + stamp + '.xlsx');
    }).catch(function (e) { console.error(e); alert(tr('Gagal membuat XLSX: ', 'Failed to create the XLSX: ') + e.message); })
      .then(function () { btn.disabled = false; btn.innerHTML = old; });
  }
  function download(blob, name) {
    var a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name;
    document.body.appendChild(a); a.click(); setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 1500);
  }
  function template() {
    var t = 'plot_id,lokasi,stratum,nama_ilmiah,famili,dbh_cm,height_m,nama_lokal,status\n' +
      'P01,Lokasi A,Hutan Lahan Kering,Shorea leprosula,Dipterocarpaceae,32.5,24,Meranti tembaga,hidup\n' +
      'P01,Lokasi A,Hutan Lahan Kering,Syzygium lineatum,Myrtaceae,14.2,11,Ubar,hidup\n' +
      'P01,Lokasi A,Hutan Lahan Kering,Macaranga gigantea,Euphorbiaceae,6.1,5.5,Mahang,hidup\n' +
      'P01,Lokasi A,Hutan Lahan Kering,Shorea leprosula,Dipterocarpaceae,,0.8,Meranti tembaga,hidup\n' +
      'P02,Lokasi A,Hutan Rawa,Gonystylus bancanus,Thymelaeaceae,28,19,Ramin,hidup\n' +
      'P03,Lokasi B,Hutan Mangrove,Rhizophora apiculata,Rhizophoraceae,12.4,9,Bakau minyak,hidup\n' +
      'P03,Lokasi B,Hutan Mangrove,,,25,12,Pohon mati,mati\n';
    download(new Blob(['﻿' + t], { type: 'text/csv;charset=utf-8' }), 'EBONI_template_input.csv');
  }

  // ---------- dev-05: pustaka status konservasi milik pengguna ----------
  function buildLib() {
    LIB = {};
    Object.keys(LIB_BUILTIN).forEach(function (k) { LIB[k] = LIB_BUILTIN[k]; });
    if (LIB_USER) Object.keys(LIB_USER.entries).forEach(function (k) { LIB[k] = LIB_USER.entries[k]; });
  }
  function libUI() {
    var nb = Object.keys(LIB_BUILTIN).length, parts = [];
    if (nb) parts.push(tr('pustaka bawaan versi pribadi: <b>' + nb + ' spesies</b>', 'built-in library (private version): <b>' + nb + ' species</b>'));
    if (LIB_USER) { var when = LIB_USER.iso ? I18N.date(new Date(LIB_USER.iso)) : LIB_USER.date; parts.push(tr('pustaka saya: <b>', 'my library: <b>') + esc(LIB_USER.name) + '</b> (' + Object.keys(LIB_USER.entries).length + tr(' spesies, dimuat ', ' species, loaded ') + esc(when) + ')'); }
    $('libState').innerHTML = parts.length ? tr('Aktif: ', 'Active: ') + parts.join(' + ') + '.' :
      tr('Belum ada pustaka. Status konservasi tetap terbaca bila data memiliki kolom <code>iucn</code>, <code>cites</code>, atau <code>p106</code>; atau muat CSV pustaka (nama_ilmiah + status). Pustaka disimpan di browser ini saja.',
        'No library yet. Conservation status is still read if the data have <code>iucn</code>, <code>cites</code> or <code>p106</code> columns; or load a library CSV (nama_ilmiah + status). The library is stored in this browser only.');
    $('btnLibClear').hidden = !LIB_USER;
  }
  function parseLib(text, name) {
    var p = E.parseCSV(text), H = p.header.map(E.normHeader), col = {};
    ['nama_ilmiah', 'famili', 'nama_lokal', 'iucn', 'cites', 'p106'].forEach(function (k) {
      for (var i = 0; i < H.length; i++) if (E.ALIASES[k].indexOf(H[i]) >= 0 && !(k in col)) col[k] = i;
    });
    if (col.nama_ilmiah === undefined) throw new Error(tr('kolom nama_ilmiah tidak ditemukan (header terbaca: ', 'column nama_ilmiah not found (headers read: ') + p.header.join(', ') + ')');
    if (col.iucn === undefined && col.cites === undefined && col.p106 === undefined) throw new Error(tr('tidak ada kolom iucn, cites, atau p106', 'no iucn, cites or p106 column'));
    var out = {}, n = 0, g = function (r, k) { return col[k] === undefined ? '' : E.cleanText(r[col[k]]); };
    p.rows.forEach(function (r) {
      var nm = g(r, 'nama_ilmiah'); if (!nm || E.isNameBlank(nm)) return;
      var c = g(r, 'cites');
      out[nm.toLowerCase()] = { nama_ilmiah: nm, family: g(r, 'famili'), nama_lokal: g(r, 'nama_lokal'), iucn: E.normIUCN(g(r, 'iucn')),
        cites: col.cites === undefined ? '' : (E.citesApp(c) ? 'App.' + E.citesApp(c) : 'NA'), p106: E.normP106(g(r, 'p106')) || (col.p106 === undefined ? '' : 'NP'), sumber: name };
      n++;
    });
    if (!n) throw new Error(tr('tidak ada baris spesies', 'no species rows'));
    var now = new Date();
    return { name: name, date: I18N.date(now), iso: now.toISOString(), entries: out };
  }
  function restoreLib() { try { var v = JSON.parse(localStorage.getItem(LIB_KEY) || 'null'); if (v && v.entries) LIB_USER = v; } catch (e) { /* abaikan */ } buildLib(); libUI(); }
  function libFormat() {
    var t = 'nama_ilmiah,famili,nama_lokal,iucn,cites,p106\n' +
      tr('Genus spesies,Famili,Nama lokal,CR / EN / VU / NT / LC / DD,I / II / III / kosong,P (dilindungi) / NP\n', 'Genus species,Family,Local name,CR / EN / VU / NT / LC / DD,I / II / III / blank,P (protected) / NP\n');
    download(new Blob(['\ufeff' + t], { type: 'text/csv;charset=utf-8' }), 'EBONI_format_pustaka_status.csv');
  }

  // ---------- dev-05: laporan dari template Word ----------
  var TP_KEY = 'eboni.report.v1', TP_META = ['judul_laporan', 'sub_judul', 'nama_proyek', 'penyusun', 'instansi'];
  var tpUser = null; // {name, bytes}
  function b64bytes(b64) { var s = atob(b64), u = new Uint8Array(s.length); for (var i = 0; i < s.length; i++) u[i] = s.charCodeAt(i); return u; }
  function tpSrc() { var r = document.querySelector('input[name="tpSrc"]:checked'); return r ? r.value : 'builtin'; }
  // dev-07: bahasa laporan (pilihan di dialog). 'en' memakai template bawaan bahasa Inggris; template milik pengguna dipakai apa adanya.
  function tpLang() { return $('tp_lang').value === 'en' ? 'en' : 'id'; }
  var TPL = {
    id: { info: 'EBONI_TEMPLATE_INFO', docx: 'EBONI_TEMPLATE_DOCX', file: 'EBONI_template_laporan_vegetasi.docx', js: 'assets/template_laporan.js' },
    en: { info: 'EBONI_TEMPLATE_INFO_EN', docx: 'EBONI_TEMPLATE_DOCX_EN', file: 'EBONI_vegetation_report_template_EN.docx', js: 'assets/template_laporan_en.js' }
  };
  function tplInfo(lang) { return window[TPL[lang].info] || {}; }
  // Template bawaan selalu versi terbaru: lewat http(s) file .docx dibaca langsung dari folder template
  // (EBONI_TEMPLATE_INFO[_EN].url); lewat file:// dipakai salinan tertanam yang dibuat tools/sync_template.js.
  var tpBuiltin = { id: null, en: null }; // per bahasa: {bytes, from: 'file'|'embedded', saved: Date|null, lang}
  function docSaved(bytes) {
    return window.JSZip.loadAsync(bytes).then(function (z) { var f = z.file('docProps/core.xml'); return f ? f.async('string') : ''; })
      .then(function (x) { var m = /<dcterms:modified[^>]*>([^<]+)</.exec(x || ''); return m ? new Date(m[1]) : null; }).catch(function () { return null; });
  }
  function loadBuiltin(lang) {
    lang = lang === 'en' ? 'en' : 'id';
    var INFO = tplInfo(lang), b64 = window[TPL[lang].docx];
    var emb = function () { return b64 ? { bytes: b64bytes(b64), from: 'embedded' } : null; };
    var p = (/^https?:$/.test(location.protocol) && INFO.url && window.fetch)
      ? fetch(INFO.url + (INFO.url.indexOf('?') < 0 ? '?' : '&') + 't=' + Date.now(), { cache: 'no-store' })
        .then(function (r) { if (!r.ok) throw new Error('HTTP ' + r.status); return r.arrayBuffer(); })
        .then(function (ab) { var u = new Uint8Array(ab); if (u[0] !== 0x50 || u[1] !== 0x4B) throw new Error('bukan .docx'); return { bytes: u, from: 'file' }; })
        .catch(function (e) { console.warn('Template .docx tidak terbaca langsung, memakai salinan tertanam:', e.message); return emb(); })
      : Promise.resolve(emb());
    return p.then(function (t) { if (!t) return null; t.lang = lang; t.file = INFO.file || TPL[lang].file; return docSaved(t.bytes).then(function (d) { t.saved = d; tpBuiltin[lang] = t; return t; }); });
  }
  function getBuiltin(lang) { return tpBuiltin[lang] ? Promise.resolve(tpBuiltin[lang]) : loadBuiltin(lang); }
  function tpBytes() {
    if (tpSrc() === 'user') return Promise.resolve(tpUser ? tpUser.bytes : null);
    return getBuiltin(tpLang()).then(function (t) { return t ? t.bytes : null; });
  }
  function builtinNote(lang) {
    var t = tpBuiltin[lang], INFO = tplInfo(lang);
    if (!t) return '';
    var when = t.saved ? t.saved.toLocaleString(I18N.locale(), { day: 'numeric', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' }) : '–';
    var name = lang === 'en' ? tr('Template bawaan bahasa Inggris', 'Built-in English template') : tr('Template bawaan', 'Built-in Indonesian template');
    return '<b>' + name + '</b>' + tr(', disimpan ', ', saved ') + esc(when) + (t.from === 'file' ? tr(' · dibaca langsung dari <code>', ' · read directly from <code>') + esc(INFO.url || '') + '</code>' :
      tr(' · salinan tertanam di aplikasi (setelah mengedit template di Word, jalankan <code>perbarui_template.cmd</code>)', ' · copy embedded in the app (after editing the template in Word, run <code>perbarui_template.cmd</code>)')) + '.<br>';
  }
  var tpScanSeq = 0;
  function tpScanUI() {
    var box = $('tpScan'), up = $('tpUploads'), seq = ++tpScanSeq, lang = tpLang();
    $('tpMsg').textContent = '';
    return tpBytes().then(function (b) {
    if (seq !== tpScanSeq) return null; // pilihan berubah saat template dimuat
    if (!b) { box.innerHTML = tpSrc() === 'user' ? tr('Pilih file template .docx Anda.', 'Choose your .docx template file.') : '<span class="warn">' + tr('Template bawaan tidak ditemukan (', 'Built-in template not found (') + TPL[lang].js + ').</span>'; up.innerHTML = ''; return null; }
    return TP.scan(window.JSZip, b).then(function (sc) {
      if (seq !== tpScanSeq) return null;
      box.innerHTML = (tpSrc() === 'user' ? '<b>' + esc(tpUser.name) + '</b>: ' : builtinNote(lang)) + sc.nilai.length + tr(' nilai, ', ' values, ') + sc.tabel.length + tr(' tabel, ', ' tables, ') + sc.grafik.length + tr(' grafik, ', ' charts, ') + sc.narasi.length + tr(' narasi, ', ' narratives, ') + sc.unggahan.length + tr(' peta/gambar.', ' maps/images.') +
        (sc.unknown.length ? '<br><span class="warn">' + tr('Penanda tidak dikenal (akan dibiarkan apa adanya): ', 'Unknown placeholders (left as they are): ') + sc.unknown.map(function (x) { return '<code>{{' + esc(x) + '}}</code>'; }).join(' ') + '</span>' : '');
      // gambar yang sudah dipilih tetap dipakai bila penandanya masih ada (mis. setelah ganti bahasa)
      var keep = {}; Array.prototype.forEach.call(up.querySelectorAll('input[type=file]'), function (inp) { if (inp.files && inp.files.length) keep[inp.getAttribute('data-ph')] = inp; });
      up.innerHTML = sc.unggahan.length ? '<div class="hint" style="margin-top:6px">' + tr('Gambar untuk penanda peta/gambar (opsional; bila kosong, penanda dan caption-nya dihapus):', 'Images for map/image placeholders (optional; if left empty, the placeholder and its caption are removed):') + '</div>' +
        sc.unggahan.map(function (k) { return '<label class="tp-up"><code>{{' + esc(k) + '}}</code><input type="file" accept="image/png,image/jpeg" data-ph="' + esc(k) + '"></label>'; }).join('') : '';
      Array.prototype.forEach.call(up.querySelectorAll('input[type=file]'), function (inp) { var old = keep[inp.getAttribute('data-ph')]; if (old) inp.parentNode.replaceChild(old, inp); });
      return sc;
    });
    }).catch(function (e) { if (seq !== tpScanSeq) return null; box.innerHTML = '<span class="warn">' + tr('Template tidak bisa dibaca: ', 'The template could not be read: ') + esc(e.message) + '</span>'; up.innerHTML = ''; return null; });
  }
  function tpScopeOptions() {
    var R = S.R, sel = $('tp_scope'), cur = sel.value;
    sel.innerHTML = '<option value="ALL">' + tr('Seluruh data (', 'All data (') + nPlots(R.results[0].nPlot) + ')</option>' + ['lokasi', 'stratum'].map(function (d) {
      var l = dimGroups(d); return l.length ? '<optgroup label="Per ' + dimWord(d) + '">' + l.map(function (g) { return '<option value="' + g.group.code + '">' + esc(tm(g.group.name)) + ' (' + nPlots(g.nPlot) + ')</option>'; }).join('') + '</optgroup>' : '';
    }).join('');
    if (cur && sel.querySelector('option[value="' + cur + '"]')) sel.value = cur;
  }
  function openReport() {
    $('tp_scope').value = ''; tpScopeOptions();
    try { var sv = JSON.parse(localStorage.getItem(TP_KEY) || 'null'); if (sv) { TP_META.forEach(function (k) { if (sv[k] != null) $('tp_' + k).value = sv[k]; }); if (sv.topN != null) $('tp_topN').value = sv.topN; } } catch (e) { /* abaikan */ }
    $('tp_lang').value = I18N.lang; // dev-07: bahasa laporan bawaan = bahasa antarmuka saat dialog dibuka
    swapDefault($('tp_judul_laporan'), TP_TITLE, tpLang());
    $('tpMsg').textContent = ''; $('tpMsg').className = 'err-text';
    tpBuiltin = { id: null, en: null }; // baca ulang setiap dialog dibuka agar template yang baru disimpan langsung terpakai
    tpScanUI();
    $('tpDlg').showModal();
  }
  function scopedResult(code, lang) {
    var R = S.R;
    // bahasa laporan berbeda dari bahasa antarmuka: jalankan ulang dari teks CSV agar pesan QA/keputusan ikut bahasa laporan
    if (code === 'ALL') return { R: lang && lang !== R.lang ? E.run(S.text, R.params, LIB, lang) : R, name: null, tag: null };
    var g = R.results.filter(function (x) { return x.group.code === code; })[0];
    var recs = R.records.filter(function (r) { return r[g.group.field] === g.group.criteria; });
    var Rs = E.analyze({ params: R.params, records: recs, issues: [], headerMap: R.headerMap }, LIB, lang);
    return { R: Rs, name: (g.group.dim === 'lokasi' ? I18N.Lx(lang, 'lokasi ', 'site ') : 'stratum ') + tm(g.group.name, lang), tag: (g.group.dim === 'lokasi' ? 'lokasi ' : 'stratum ') + g.group.name };
  }
  function readImage(file) {
    return new Promise(function (res, rej) {
      var fr = new FileReader();
      fr.onload = function () { var im = new Image(); im.onload = function () { res({ dataUrl: fr.result, width: im.naturalWidth, height: im.naturalHeight, ext: /jpe?g/i.test(file.type) ? 'jpeg' : 'png' }); }; im.onerror = function () { rej(new Error(tr('gambar ' + file.name + ' tidak terbaca', 'image ' + file.name + ' could not be read'))); }; im.src = fr.result; };
      fr.onerror = function () { rej(fr.error); }; fr.readAsDataURL(file);
    });
  }
  function makeReport(ev) {
    ev.preventDefault();
    tpBytes().then(function (bytes) { makeReportWith(bytes); });
  }
  function makeReportWith(bytes) {
    var m = $('tpMsg');
    m.className = 'err-text';
    if (!bytes) { m.textContent = tpSrc() === 'user' ? tr('Pilih file template .docx terlebih dulu.', 'Choose a .docx template file first.') : tr('Template bawaan tidak ditemukan.', 'Built-in template not found.'); return; }
    var lang = tpLang(); // bahasa isi laporan (template milik pengguna tetap dipakai apa adanya, nilainya diisi dalam bahasa ini)
    var meta = {}; TP_META.forEach(function (k) { meta[k] = $('tp_' + k).value.trim(); });
    var topN = +$('tp_topN').value;
    try { localStorage.setItem(TP_KEY, JSON.stringify(Object.assign({ topN: topN }, meta))); } catch (e) { /* abaikan */ }
    var sc = scopedResult($('tp_scope').value, lang), btn = $('tpGo'), old = btn.innerHTML;
    btn.disabled = true; btn.innerHTML = '<span class="loading"></span> ' + tr('Menyusun laporan…', 'Building report…'); m.textContent = '';
    var images = {}, maps = {};
    TP.scan(window.JSZip, bytes).then(function (scan) {
      var svgs = C.withLight(function () { return TP.chartSvgs(sc.R, scan.grafik, C, { scopeName: sc.name, lang: lang }); });
      var jobs = Object.keys(svgs).map(function (k) { return C.svgToPng(svgs[k], 2).then(function (img) { images[k] = img; }, function (e) { console.warn('Grafik dilewati:', k, e); }); });
      Array.prototype.forEach.call(document.querySelectorAll('#tpUploads input[type=file]'), function (inp) {
        if (inp.files[0]) jobs.push(readImage(inp.files[0]).then(function (img) { maps[inp.getAttribute('data-ph')] = img; }));
      });
      return Promise.all(jobs);
    }).then(function () {
      return TP.fill(window.JSZip, bytes, sc.R, { meta: meta, images: images, maps: maps, topN: topN || 0, version: X.APP.version, fileName: S.fileName, scopeName: sc.name, lang: lang, outputType: 'blob' });
    }).then(function (res) {
      var stamp = new Date().toISOString().slice(0, 10).replace(/-/g, ''), base_ = S.fileName.replace(/\.[^.]+$/, '').replace(/[^\w\-]+/g, '_');
      var scopeTag = $('tp_scope').value === 'ALL' ? I18N.Lx(lang, 'semua', 'all') : sc.name.replace(/[^\w\-]+/g, '_');
      download(res.data, I18N.Lx(lang, 'EBONI_laporan_', 'EBONI_report_') + base_ + '_' + scopeTag + '_' + stamp + '.docx');
      var r = res.report;
      m.className = 'ok-text';
      m.innerHTML = tr('Laporan diunduh: ', 'Report downloaded: ') + r.tables + tr(' tabel, ', ' tables, ') + r.charts + tr(' grafik, ', ' charts, ') + r.maps + tr(' peta/gambar, ', ' maps/images, ') + r.scalars + tr(' nilai.', ' values.') +
        (r.removed.length ? tr(' Dihapus karena tidak ada data/gambar: ', ' Removed because there was no data/image: ') + r.removed.map(function (x) { return '{{' + esc(x) + '}}'; }).join(', ') + '.' : '') +
        (r.unknown.length ? ' <span class="err-text">' + tr('Tidak dikenal: ', 'Unknown: ') + r.unknown.map(function (x) { return '{{' + esc(x) + '}}'; }).join(', ') + '.</span>' : '');
    }).catch(function (e) { console.error(e); m.className = 'err-text'; m.textContent = tr('Gagal membuat laporan: ', 'Failed to create the report: ') + e.message; })
      .then(function () { btn.disabled = false; btn.innerHTML = old; });
  }
  function kamusCsv() {
    // Keterangan penanda berasal dari kamus template.js (bahasa Indonesia); kolom jenis/kelompok mengikuti bahasa antarmuka.
    var q = function (v) { return '"' + String(v).replace(/"/g, '""') + '"'; }, rows = [tr('penanda|jenis|kelompok|keterangan', 'placeholder|type|group|description').split('|')];
    var own = tr(' (paragraf sendiri)', ' (own paragraph)');
    TP.KAMUS.forEach(function (k) { rows.push(['{{' + k.key + '}}', tr('nilai', 'value'), k.group, k.desc]); });
    Object.keys(TP.NARASI).forEach(function (k) { rows.push(['{{narasi:' + k + '}}', tr('narasi', 'narrative') + own, tr('Narasi', 'Narrative'), TP.NARASI[k]]); });
    Object.keys(TP.TABEL).forEach(function (k) { rows.push(['{{tabel:' + k + '}}', tr('tabel', 'table') + own, tr('Tabel', 'Table'), TP.TABEL[k]]); });
    Object.keys(TP.GRAFIK).forEach(function (k) { rows.push(['{{grafik:' + k + '}}', tr('grafik', 'chart') + own, tr('Grafik', 'Chart'), TP.GRAFIK[k]]); });
    rows.push(['{{peta:nama_bebas}}', tr('peta', 'map') + own, tr('Unggahan', 'Upload'), tr('Gambar peta yang diunggah di dialog Laporan. Bila tidak diunggah, penanda dan caption di bawahnya dihapus.', 'Map image uploaded in the Report dialog. If none is uploaded, the placeholder and the caption below it are removed.')]);
    rows.push(['{{gambar:nama_bebas}}', tr('gambar', 'image') + own, tr('Unggahan', 'Upload'), tr('Foto/ilustrasi yang diunggah di dialog Laporan (mis. dokumentasi lapangan). Aturan sama dengan peta.', 'Photo/illustration uploaded in the Report dialog (e.g. field documentation). Same rules as for maps.')]);
    download(new Blob(['\ufeff' + rows.map(function (r) { return r.map(q).join(','); }).join('\r\n')], { type: 'text/csv;charset=utf-8' }), 'EBONI_daftar_penanda_template.csv');
  }

  // ---------- Event ----------
  $('btnPick').addEventListener('click', function () { $('file').click(); });
  $('file').addEventListener('change', function () { readFile(this.files[0]); this.value = ''; });
  $('btnSample').addEventListener('click', function () {
    var SM = window.EBONI_SAMPLE;
    if (!SM) { msg(tr('Data contoh tidak ditemukan (sample_dummy_persegi.js).', 'Sample data not found (sample_dummy_persegi.js).')); return; }
    if (SM.params && SM.params.plotShape && E.PLOT_SHAPES[SM.params.plotShape]) { // desain plot data contoh
      readSizes(); PRM.shape = SM.params.plotShape;
      if (SM.params.plotSize) LEVELS.forEach(function (L) { if (SM.params.plotSize[L] > 0) PRM.sizes[PRM.shape][L] = SM.params.plotSize[L]; });
      var rd = document.querySelector('input[name="plotShape"][value="' + PRM.shape + '"]'); if (rd) rd.checked = true;
      fillSizes(); saveParams();
    }
    S.sample = null; load(SM.csv, SM.name);
    if (S.R && SM.label) { S.sample = SM.label; sampleMsg(); }
  });
  function sampleMsg() { msg(tr('Memakai data contoh: ', 'Using sample data: ') + esc(S.sample) + tr('. Parameter plot disesuaikan otomatis.', '. Plot parameters were adjusted automatically.'), 'ok'); }
  $('btnTemplate').addEventListener('click', template);
  $('btnRecalc').addEventListener('click', function () { if (paramUI()) return; saveParams(); if (S.text) load(S.text, S.fileName); });
  Array.prototype.forEach.call(document.querySelectorAll('input[name="plotShape"]'), function (r) {
    r.addEventListener('change', function () { readSizes(); PRM.shape = this.value; fillSizes(); autoRecalc(); });
  });
  Array.prototype.forEach.call(document.querySelectorAll('#paramBox input[type="number"]'), function (el) {
    el.addEventListener('input', paramUI); el.addEventListener('change', autoRecalc);
  });
  $('btnParamReset').addEventListener('click', function () {
    PRM.sizes[PRM.shape] = JSON.parse(JSON.stringify(E.PLOT_PRESETS[PRM.shape]));
    TH_KEYS.forEach(function (k) { $('p_' + k).value = E.DEFAULT_PARAMS[k]; });
    fillSizes(); autoRecalc();
  });
  restoreParams();
  restoreLib();
  C.setTheme(document.documentElement.getAttribute('data-theme') === 'dark' ? 'dark' : 'light');
  applyTheme(document.documentElement.getAttribute('data-theme') === 'dark' ? 'dark' : 'light', false);
  $('btnTheme').addEventListener('click', function () { applyTheme(document.documentElement.getAttribute('data-theme') === 'dark' ? 'light' : 'dark', true); });
  if (window.matchMedia) {
    var mq = matchMedia('(prefers-color-scheme: dark)'), follow = function () { var sv = null; try { sv = localStorage.getItem(THEME_KEY); } catch (e) { /* abaikan */ } if (sv !== 'light' && sv !== 'dark') applyTheme(mq.matches ? 'dark' : 'light', false); };
    if (mq.addEventListener) mq.addEventListener('change', follow);
  }
  $('btnXlsx').addEventListener('click', exportXlsx);
  $('btnDocx').addEventListener('click', openDocx);
  $('btnReport').addEventListener('click', openReport);
  $('tpForm').addEventListener('submit', makeReport);
  $('tpCancel').addEventListener('click', function () { $('tpDlg').close(); });
  Array.prototype.forEach.call(document.querySelectorAll('input[name="tpSrc"]'), function (r) { r.addEventListener('change', function () { if (this.value === 'user' && !tpUser) $('tpFile').click(); tpScanUI(); }); });
  $('tpFile').addEventListener('change', function () {
    var fl = this.files[0]; if (!fl) return;
    fl.arrayBuffer().then(function (ab) { tpUser = { name: fl.name, bytes: new Uint8Array(ab) }; document.querySelector('input[name="tpSrc"][value="user"]').checked = true; tpScanUI(); });
  });
  $('tpDlTpl').addEventListener('click', function () { getBuiltin(tpLang()).then(function (t) { if (t) download(new Blob([t.bytes], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }), t.file); }); });
  $('tp_lang').addEventListener('change', function () { swapDefault($('tp_judul_laporan'), TP_TITLE, tpLang()); if (tpSrc() === 'builtin') tpScanUI(); });
  $('dx_lang').addEventListener('change', dxTitleLang);
  $('tpDlKamus').addEventListener('click', kamusCsv);
  $('btnLibLoad').addEventListener('click', function () { $('libFile').click(); });
  $('btnLibFmt').addEventListener('click', libFormat);
  $('btnLibClear').addEventListener('click', function () { LIB_USER = null; try { localStorage.removeItem(LIB_KEY); } catch (e) { /* abaikan */ } buildLib(); libUI(); if (S.text) load(S.text, S.fileName); });
  $('libFile').addEventListener('change', function () {
    var fl = this.files[0]; this.value = ''; if (!fl) return;
    var rd = new FileReader();
    rd.onload = function () {
      try { LIB_USER = parseLib(String(rd.result), fl.name); } catch (e) { msg(tr('Pustaka tidak bisa dibaca: ', 'The library could not be read: ') + esc(e.message) + tr('. Unduh format untuk contoh susunan kolom.', '. Download the format for an example column layout.')); return; }
      try { localStorage.setItem(LIB_KEY, JSON.stringify(LIB_USER)); } catch (e) { msg(tr('Pustaka dipakai, tetapi terlalu besar untuk disimpan di browser.', 'The library is in use, but it is too large to be stored in the browser.'), 'warn'); }
      buildLib(); libUI(); if (S.text) load(S.text, S.fileName);
    };
    rd.readAsText(fl, 'utf-8');
  });
  $('dxForm').addEventListener('submit', makeDocx);
  $('dxCancel').addEventListener('click', function () { $('dxDlg').close(); });
  Array.prototype.forEach.call(document.querySelectorAll('input[name="dxScope"]'), function (r) { r.addEventListener('change', dxUnits); });
  new MutationObserver(function () { decorateTables(); }).observe($('results'), { childList: true, subtree: true });
  var drop = $('drop');
  ['dragenter', 'dragover'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.add('over'); }); });
  ['dragleave', 'drop'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.remove('over'); }); });
  drop.addEventListener('drop', function (e) { var fl = e.dataTransfer.files[0]; if (fl) readFile(fl); });
  $('groupPick').addEventListener('change', function () { S.group = this.value; renderAll(); });
  document.addEventListener('click', function (e) {
    var b = e.target.closest('#lvSeg button'); if (b) { S.level = b.getAttribute('data-lv'); renderINP(); return; }
    var d = e.target.closest('#cmpSeg button'); if (d) { S.cmpDim = d.getAttribute('data-dim'); renderDiv(); return; }
    var lg = e.target.closest('#langSeg button'); if (lg) { I18N.set(lg.getAttribute('data-lang')); return; } // dev-07: tombol bahasa global di bilah atas
    var cp = e.target.closest('.copy-btn'); if (cp) { var w = cp.parentNode.nextElementSibling; if (w && w.querySelector('table')) copyTable(w.querySelector('table'), cp); return; }
    var tr = e.target.closest('tr.click'); if (tr) { openTrace(tr.getAttribute('data-sp')); }
  });
  // ---------- dev-07: bahasa global ----------
  function langUI() {
    Array.prototype.forEach.call(document.querySelectorAll('#langSeg button'), function (b) { b.setAttribute('aria-pressed', String(b.getAttribute('data-lang') === I18N.lang)); });
  }
  langUI();
  I18N.onChange(function () {
    langUI();
    themeLabels(document.documentElement.getAttribute('data-theme') === 'dark' ? 'dark' : 'light');
    readSizes(); fillSizes(); paramUI(); libUI();
    if (S.text) { // jalankan ulang analisis agar pesan QA, keputusan gabung/pisah, dan narasi ikut bahasa baru
      var trace = $('drawer').classList.contains('open') ? S.trace : null;
      load(S.text, S.fileName);
      if (S.R && S.sample) sampleMsg();
      if (S.R && trace) openTrace(trace);
    }
    if (S.R && $('dxDlg').open) dxUnits();
    if (S.R && $('tpDlg').open) { tpScopeOptions(); tpScanUI(); }
  });
  $('drClose').addEventListener('click', closeTrace); $('scrim').addEventListener('click', closeTrace);
  document.addEventListener('keydown', function (e) { if (e.key === 'Escape') closeTrace(); });
  // Tooltip: grafik, tanda (?) di judul kolom, badge IUCN, label keputusan
  var tip = $('tip');
  function showTip(text, x, y) {
    tip.textContent = text; tip.classList.add('on');
    tip.style.left = Math.max(8, Math.min(window.innerWidth - 340, x + 14)) + 'px';
    tip.style.top = Math.min(window.innerHeight - 20 - tip.offsetHeight, y + 14) + 'px';
  }
  document.addEventListener('mousemove', function (e) {
    var t = e.target.closest && e.target.closest('[data-tip]');
    if (t) showTip(t.getAttribute('data-tip'), e.clientX, e.clientY);
    else tip.classList.remove('on');
  });
  document.addEventListener('focusin', function (e) {
    var t = e.target.closest && e.target.closest('sup.help');
    if (t) { var b = t.getBoundingClientRect(); showTip(t.getAttribute('data-tip'), b.left, b.bottom); }
  });
  document.addEventListener('focusout', function (e) { if (e.target.matches && e.target.matches('sup.help')) tip.classList.remove('on'); });
  // Penanda navigasi aktif
  var secs = ['s-ringkasan', 's-inp', 's-div', 's-sor', 's-str', 's-kon', 's-qa', 's-met'];
  window.addEventListener('scroll', function () {
    tip.classList.remove('on');
    var cur = secs[0];
    secs.forEach(function (id) { var el = $(id); if (el && el.getBoundingClientRect().top < 160) cur = id; });
    Array.prototype.forEach.call(document.querySelectorAll('#secnav a'), function (a) { a.classList.toggle('active', a.getAttribute('href') === '#' + cur); });
  }, { passive: true });
})();
