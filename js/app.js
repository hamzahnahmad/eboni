/*!
 * EBONI — app.js : antarmuka dashboard (v0.0 dev-06)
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
  var TP = window.EBONI_TEMPLATE;
  var LEVELS = E.LEVELS, HELP = N.HELP, IUCN = N.IUCN;
  var S = { R: null, text: '', fileName: '', group: 'ALL', level: 'Pohon', cmpDim: 'stratum', lang: 'id' };
  var $ = function (id) { return document.getElementById(id); };
  var f = function (x, d) { return E.fmt(x, d == null ? 2 : d); };
  var esc = N.esc;
  var DIM_LABEL = { lokasi: 'Lokasi', stratum: 'Stratum' };
  function sp(name) { return /^Indet\./.test(name) ? esc(name) : '<i>' + esc(name) + '</i>'; }
  function pill(cat) {
    var c = /Rendah|Sangat Rendah/.test(cat) ? 'lo' : (/Sedang|Labil/.test(cat) && !/Tinggi/.test(cat) ? 'mid' : 'hi');
    if (cat === 'Rendah - Sedang') c = 'mid';
    if (cat === '–') return '–';
    return '<span class="pill ' + c + '">' + esc(cat) + '</span>';
  }
  // Tanda (?) superscript; teksnya muncul saat kursor diarahkan atau saat difokus dengan Tab.
  function help(key) {
    var t = HELP[key]; if (!t) return '';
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
    var t = code + ' · ' + c.name + ' (' + c.id + ')';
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
  var PRM = { shape: 'circle', sizes: JSON.parse(JSON.stringify(E.PLOT_PRESETS)), th: {} };
  TH_KEYS.forEach(function (k) { PRM.th[k] = E.DEFAULT_PARAMS[k]; });
  function shapeNow() { var r = document.querySelector('input[name="plotShape"]:checked'); return r ? r.value : 'circle'; }
  function readSizes() { LEVELS.forEach(function (L) { PRM.sizes[PRM.shape][L] = parseFloat($('p_size_' + L).value); }); }
  function fillSizes() {
    var SH = E.PLOT_SHAPES[PRM.shape];
    LEVELS.forEach(function (L) { $('lbl_' + L).textContent = L + ' · ' + SH.sizeLabel.toLowerCase() + ' [' + SH.unit + ']'; $('p_size_' + L).value = PRM.sizes[PRM.shape][L]; $('p_size_' + L).step = PRM.shape === 'area' ? '1' : '0.01'; });
    $('shapeHint').innerHTML = SHAPE_HINT[PRM.shape];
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
      return '<div class="lv lv-' + L.toLowerCase() + '"><b>' + L + '</b><span>DBH ' + rng + ' cm</span></div>';
    }).join('') : '';
    $('prmSum').textContent = E.PLOT_SHAPES[PRM.shape].label.replace(' (m²)', '') + ' · ' + LEVELS.map(function (L) { return f(p.plotSize[L], PRM.shape === 'area' ? 0 : 2).replace(/,00$/, ''); }).join(' / ') + ' ' + E.PLOT_SHAPES[PRM.shape].unit +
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
    if (paramUI()) { $('paramBox').open = true; msg('Parameter plot/ambang belum valid. Perbaiki isian di bagian <b>Parameter</b> lalu klik <b>Terapkan &amp; hitung ulang</b>.'); return; }
    var t0 = performance.now();
    var R = E.run(text, params(), LIB);
    if (!R.ok) {
      msg('Kolom wajib tidak ditemukan: <b>' + R.missing.join(', ') + '</b>.<br>Kolom wajib: <code>' + E.REQUIRED.join(', ') + '</code>.<br>Header terbaca: <code>' + esc(R.headerMap.headers.join(' | ')) + '</code>');
      $('results').classList.add('hidden'); $('btnXlsx').disabled = true; $('btnDocx').disabled = true; $('btnReport').disabled = true; return;
    }
    if (!R.records.length) { msg('Tidak ada baris data yang valid.'); return; }
    S.R = R; S.ms = Math.round(performance.now() - t0);
    if (!R.results.some(function (g) { return g.group.code === S.group; })) S.group = 'ALL';
    if (cmpDims().indexOf(S.cmpDim) < 0) S.cmpDim = cmpDims()[0] || 'stratum';
    msg('');
    $('fileLabel').innerHTML = '📄 <b>' + esc(name) + '</b> · ' + R.totals.rows + ' baris · dihitung dalam ' + S.ms + ' ms';
    $('btnXlsx').disabled = false; $('btnDocx').disabled = false; $('btnReport').disabled = false;
    $('results').classList.remove('hidden');
    var opt = function (g) { return '<option value="' + g.group.code + '">' + esc(g.group.name) + ' (' + g.nPlot + ' plot)</option>'; };
    var sel = $('groupPick');
    sel.innerHTML = opt(R.results[0]) + ['lokasi', 'stratum'].map(function (d) {
      var l = dimGroups(d); return l.length ? '<optgroup label="Per ' + d + '">' + l.map(opt).join('') + '</optgroup>' : '';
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
      load(txt, file.name);
    };
    rd.readAsArrayBuffer(file);
  }

  // ---------- Render ----------
  function renderAll() { renderSummary(); renderINP(); renderDiv(); renderSor(); renderStruct(); renderKons(); renderQA(); renderMethod(); }

  function groupContext(g) {
    if (g.group.dim === 'stratum') return 'stratum · ' + g.lokasi.length + ' lokasi: ' + g.lokasi.map(esc).join(', ');
    return (g.strata.length > 1 ? g.strata.length + ' stratum: ' : 'stratum: ') + g.strata.map(esc).join(', ');
  }

  function renderSummary() {
    var g = curGroup(), o = g.overall, P = g.levels.Pohon;
    var h = '<h2><span class="num">1</span>Ringkasan: ' + esc(g.group.name) + '</h2>' +
      '<p class="sub">' + g.nPlot + ' plot · ' + groupContext(g) + ' · ' + g.rowsTotal + ' baris data (' + g.dead + ' mati, ' + g.empty + ' penanda plot kosong dikeluarkan)</p>';
    h += '<div class="kpis">' +
      kpi(g.nPlot, 'Plot sampel') + kpi(o.N.toLocaleString('id-ID'), 'Individu hidup') + kpi(o.S, 'Spesies') + kpi(o.families, 'Famili') +
      kpi(f(P.area, 2), 'Luas sampel pohon [ha]') + kpi(P.S ? f(P.Dtot, 2) : '–', 'Dominansi pohon [m²/ha]') + '</div>';
    h += '<div class="narr">' + N.summary(g) + '</div>';
    h += '<h3>Indeks per tingkat pertumbuhan</h3><div class="tbl-wrap"><table><thead><tr>' + th('Tingkat', null, 1) + th('Sub-plot [m²]', 'plotA') + th('Luas sampel [ha]', 'area') + th('Plot terisi', 'filled') +
      th('S', 'S') + th('N', 'N') + th('K [ind/ha]', 'K') + th('D [m²/ha]', 'D') + th('H\'', 'H') + th('Kategori H\'', null) + th('E', 'E') + th('Kategori E', null) + th('Dmg', 'Dmg') + th('Kategori Dmg', null) +
      th('Spesies dominan', null, 1) + th('INP #1', 'INP1') + '</tr></thead><tbody>';
    LEVELS.forEach(function (L) {
      var l = g.levels[L];
      h += '<tr><td class="t"><b>' + L + '</b></td><td>' + f(l.plotArea, 1) + '</td><td>' + f(l.area, 4) + '</td><td>' + l.filledPlots + ' / ' + l.nPlot + '</td><td>' + l.S + '</td><td>' + l.N + '</td><td>' + f(l.Ktot) + '</td><td>' + (l.useDR ? f(l.Dtot, 3) : 'N/A') +
        '</td><td>' + f(l.H, 3) + '</td><td>' + pill(l.Hcat) + '</td><td>' + f(l.E, 3) + '</td><td>' + pill(l.Ecat) + '</td><td>' + f(l.Dmg, 3) + '</td><td>' + pill(l.Dmgcat) +
        '</td><td class="t">' + (l.S ? sp(l.dominant) : '–') + '</td><td>' + (l.S ? f(l.maxINP) + '% <span class="hint">/ ' + l.maxINPpossible + '</span>' : '–') + '</td></tr>';
    });
    h += '<tr class="comm"><td class="t">Komunitas (semua tingkat)</td><td></td><td></td><td>' + g.nPlot + '</td><td>' + o.S + '</td><td>' + o.N + '</td><td></td><td></td><td>' + f(o.H, 3) + '</td><td>' + pill(o.Hcat) + '</td><td>' + f(o.E, 3) + '</td><td>' + pill(o.Ecat) + '</td><td>' + f(o.Dmg, 3) + '</td><td>' + pill(o.Dmgcat) + '</td><td></td><td></td></tr>';
    h += '</tbody></table></div>';
    if (g.group.dim === 'all') ['stratum', 'lokasi'].forEach(function (dim) { var list = dimGroups(dim); if (list.length > 1) h += compareTable(list, dim); });
    $('s-ringkasan').innerHTML = h;
  }
  function compareTable(list, dim) {
    var other = dim === 'lokasi' ? 'stratum' : 'lokasi';
    var h = '<h3>Perbandingan antar ' + dim + ' (komunitas, semua tingkat)</h3><div class="tbl-wrap"><table><thead><tr>' + th(DIM_LABEL[dim], dim === 'stratum' ? 'stratum' : null, 1) + th(DIM_LABEL[other], null, 1) +
      th('Plot', 'plot') + th('S', 'S') + th('N', 'N') + th('H\'', 'H') + th('Kategori', null) + th('E', 'E') + th('Kategori', null) + th('Dmg', 'Dmg') + th('Kategori', null) + th('Dominan tingkat pohon', null, 1) + '</tr></thead><tbody>';
    list.forEach(function (x) {
      var oo = x.overall, pp = x.levels.Pohon, ot = dim === 'lokasi' ? x.strata : x.lokasi;
      h += '<tr><td class="t"><b>' + esc(x.group.name) + '</b></td><td class="t wrap">' + ot.map(esc).join(', ') + '</td><td>' + x.nPlot + '</td><td>' + oo.S + '</td><td>' + oo.N + '</td><td>' + f(oo.H, 3) + '</td><td>' + pill(oo.Hcat) + '</td><td>' + f(oo.E, 3) + '</td><td>' + pill(oo.Ecat) + '</td><td>' + f(oo.Dmg, 3) + '</td><td>' + pill(oo.Dmgcat) + '</td><td class="t">' + (pp.S ? sp(pp.dominant) + ' (' + f(pp.maxINP) + '%)' : '–') + '</td></tr>';
    });
    return h + '</tbody></table></div>';
  }
  function kpi(v, l) { return '<div class="kpi"><div class="v">' + v + '</div><div class="l">' + l + '</div></div>'; }

  function renderINP() {
    var g = curGroup(), L = S.level, l = g.levels[L];
    var h = '<h2><span class="num">2</span>Indeks Nilai Penting (INP)</h2><p class="sub">INP = KR + FR (+ DR untuk tiang &amp; pohon), dihitung untuk <b>' + esc(g.group.name) + '</b>. Klik baris spesies untuk melihat penelusuran perhitungannya sampai ke baris CSV.</p>';
    if (g.group.dim !== 'stratum' && g.strata.length > 1) h += '<div class="alert warn">Kelompok ini menggabungkan ' + g.strata.length + ' stratum (' + g.strata.map(esc).join(', ') + '). Untuk pelaporan, pakai INP per stratum (pilih di menu <b>Kelompok</b>), karena tipe ekosistem yang berbeda sebaiknya tidak digabung. Lihat bagian 4.</div>';
    h += '<div class="seg" id="lvSeg">' + LEVELS.map(function (x) { return '<button data-lv="' + x + '" class="' + (x === L ? 'on' : '') + '">' + x + ' (' + g.levels[x].S + ')</button>'; }).join('') + '</div>';
    h += '<div class="stats-strip"><span>Kriteria: <b>' + criteriaText(L) + '</b></span><span>Sub-plot <b>' + esc(E.plotDesc(S.R.params, L)) + '</b></span><span>Luas sampel <b>' + f(l.area, 4) + ' ha</b></span><span>S <b>' + l.S + '</b></span><span>N <b>' + l.N + '</b></span><span>K <b>' + f(l.Ktot) + ' ind/ha</b></span>' +
      (l.useDR ? '<span>D <b>' + f(l.Dtot, 3) + ' m²/ha</b></span>' : '') + '<span>H\' <b>' + f(l.H, 3) + '</b></span><span>Maks. INP <b>' + l.maxINPpossible + '%</b></span></div>';
    if (l.S) h += '<div class="chart">' + C.inpBars(l.rows, l.useDR, { title: '10 spesies dengan INP tertinggi: ' + L + ' · ' + g.group.name, width: 860 }) + '</div>';
    h += '<div class="narr">' + N.inp(g, L) + '</div>';
    if (l.S) {
      h += '<div class="tbl-wrap"><table><thead><tr>' + th('Rank') + th('Nama ilmiah', null, 1) + th('Famili', null, 1) + th('Nama lokal', null, 1) + th('ni', 'ni') + th('Plot', 'plotSp') +
        th('K [ind/ha]', 'K') + th('KR [%]', 'KR') + th('F', 'F') + th('FR [%]', 'FR') +
        (l.useDR ? th('LBDS [m²]', 'LBDS') + th('D [m²/ha]', 'D') + th('DR [%]', 'DR') : '') + th('INP [%]', 'INP') + th('pi', 'pi') + th('−pi·ln pi', 'hcomp') + '</tr></thead><tbody>';
      l.rows.forEach(function (x, i) {
        h += '<tr class="click" data-sp="' + esc(x.key) + '"><td>' + x.rank + '</td><td class="t">' + sp(x.name) + '</td><td class="t">' + esc(x.family) + '</td><td class="t">' + esc(x.nama_lokal) + '</td><td>' + x.ni + '</td><td>' + x.nPlotSp + '</td><td>' + f(x.K) + '</td><td>' + f(x.KR) + '</td><td>' + f(x.F, 4) + '</td><td>' + f(x.FR) + '</td>' +
          (l.useDR ? '<td>' + f(x.lbds, 4) + '</td><td>' + f(x.D, 4) + '</td><td>' + f(x.DR) + '</td>' : '') + '<td class="' + (i < 3 ? 'top' : '') + '">' + f(x.INP) + '</td><td>' + f(x.pi, 4) + '</td><td>' + f(x.hComp, 4) + '</td></tr>';
      });
      h += '<tr class="total"><td></td><td class="t">TOTAL</td><td class="t">' + l.S + ' spesies</td><td></td><td>' + l.N + '</td><td></td><td>' + f(l.Ktot) + '</td><td>100,00</td><td>' + f(l.Ftot, 4) + '</td><td>100,00</td>' +
        (l.useDR ? '<td>' + f(l.LBDStot, 4) + '</td><td>' + f(l.Dtot, 4) + '</td><td>100,00</td>' : '') + '<td>' + f(l.maxINPpossible) + '</td><td>1,0000</td><td>' + f(l.H, 4) + '</td></tr>';
      h += '</tbody></table></div>';
    }
    $('s-inp').innerHTML = h;
  }
  function criteriaText(L) {
    var P = S.R.params;
    return esc(E.levelCriteria(P, L));
  }

  // Seri pembanding: warna mengikuti entitas (urutan tetap dalam dimensinya), bukan peringkat.
  function seriesFor(list, key) {
    return list.map(function (x, i) { return { name: x.group.name, color: list.length === 1 ? C.COLORS.brand : C.SERIES[i % 8], values: LEVELS.map(function (L) { return x.levels[L].S ? x.levels[L][key] : null; }) }; });
  }
  function divList() { var g = curGroup(); return (g.group.dim === 'all' && cmpDims().length) ? dimGroups(S.cmpDim) : [g]; }
  var DIV_OPT = {
    H: { title: "Shannon-Wiener (H')", label: "H'", thresholds: [{ v: 1, label: 'batas rendah 1,0' }, { v: 3, label: 'batas tinggi 3,0' }] },
    Dmg: { title: 'Margalef (Dmg)', label: 'Dmg', thresholds: [{ v: 2.5, label: 'batas rendah 2,5' }, { v: 4, label: 'batas tinggi 4,0' }] },
    E: { title: 'Pielou (E)', label: 'E', minMax: 1, thresholds: [{ v: 0.3, label: '0,30' }, { v: 0.6, label: '0,60' }] },
    S: { title: 'Kekayaan jenis (S)', label: 'S' }
  };

  function renderDiv() {
    var g = curGroup(), dims = cmpDims(), cmp = g.group.dim === 'all' && dims.length;
    var h = '<h2><span class="num">3</span>Keanekaragaman, kekayaan &amp; kemerataan</h2><p class="sub">Dihitung per tingkat pertumbuhan' + (cmp ? ' dan dibandingkan antar ' + S.cmpDim : '') + '. Garis putus-putus = batas kategori menurut dokumen referensi.</p>';
    if (cmp && dims.length > 1) h += '<div class="seg" id="cmpSeg">' + dims.map(function (d) { return '<button data-dim="' + d + '" class="' + (d === S.cmpDim ? 'on' : '') + '">Bandingkan per ' + d + '</button>'; }).join('') + '</div>';
    var list = divList();
    h += '<div class="grid3">';
    [['H', 'shannon'], ['Dmg', 'margalef'], ['E', 'pielou']].forEach(function (k) {
      h += '<div><div class="chart">' + C.groupedBars(LEVELS, seriesFor(list, k[0]), Object.assign({ width: 400, height: 300 }, DIV_OPT[k[0]])) + '</div><div class="narr">' + N[k[1]](g) + '</div></div>';
    });
    h += '</div>';
    $('s-div').innerHTML = h;
  }

  function findPair(list, a, b) { return list.filter(function (p) { return (p.a === a && p.b === b) || (p.a === b && p.b === a); })[0]; }
  function decPill(p) {
    if (!p.decision) return '<span class="hint">informatif</span>';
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
      th('IS [%]', 'IS') + th('Kategori IS', null) + LEVELS.map(function (L) { return th(L + '<br><span class="thsub">IS · MH</span>', 'MH'); }).join('') + th('MH acuan', 'MHref') +
      (opt.noDecision ? '' : th('Keputusan INP', 'dec') + (opt.reason ? th('Alasan', null, 1) : '')) + '</tr></thead><tbody>';
    pairs.forEach(function (p) {
      h += '<tr>' + (opt.stratum ? '<td class="t"><b>' + esc(p.stratum) + '</b></td>' : '') + '<td class="t"><b>' + esc(p.a) + '</b></td><td class="t"><b>' + esc(p.b) + '</b></td><td>' + p.plotsA + ' / ' + p.plotsB + '</td><td>' + p.na + '</td><td>' + p.nb + '</td><td>' + p.c + '</td>' +
        '<td><b>' + (p.IS == null ? '–' : f(p.IS, 1)) + '</b></td><td>' + pill(p.cat) + '</td>' + LEVELS.map(function (L) { return '<td>' + lvCell(p.byLevel[L]) + '</td>'; }).join('') +
        '<td>' + (p.primaryMH == null ? '–' : f(p.primaryMH, 2) + ' <span class="hint">' + p.primaryLevel.toLowerCase() + '</span>') + '</td>' +
        (opt.noDecision ? '' : '<td>' + decPill(p) + '</td>' + (opt.reason ? '<td class="t reason">' + esc(p.decision.reason) + '</td>' : '')) + '</tr>';
    });
    return h + '</tbody></table></div>';
  }

  function renderSor() {
    var g = curGroup(), R = S.R;
    var h = '<h2><span class="num">4</span>Kesamaan komunitas antar stratum (Sørensen &amp; Morisita-Horn)</h2>' +
      '<p class="sub">Menjawab pertanyaan: <b>apakah INP beberapa ekosistem (mis. hutan mangrove dan hutan rawa) harus dihitung terpisah, atau boleh sekali hitung?</b> Sørensen (IS) membandingkan kehadiran jenis, sedangkan Morisita-Horn (MH) membandingkan kelimpahannya. Sejak dev-02, kesamaan antar tingkat pertumbuhan (semai–pancang–tiang–pohon) tidak dihitung lagi.</p>';
    h += '<div class="rule"><b>Aturan keputusan EBONI</b><ol>' +
      '<li><b>Beda tipe ekosistem: selalu dipisah.</b> Stratifikasi ditetapkan sebelum analisis (a priori), sesuai praktik inventarisasi hutan (SNI 7724:2011, pedoman IPCC dan FAO). IS dan MH hanya menjadi bukti pendukung.</li>' +
      '<li><b>Tipe sama, beda lokasi: boleh digabung</b> bila IS ≥ ' + R.pooling.IS + '%, MH ≥ ' + f(R.pooling.MH, 1) + ' pada tingkat acuan, dan tiap lokasi punya ≥ ' + R.pooling.minPlots + ' plot.</li></ol></div>';
    var sp_ = R.stratumPairs;
    if (sp_.length) {
      var strs = dimGroups('stratum'), labels = strs.map(function (x) { return x.group.name; });
      var M = strs.map(function (a) { return strs.map(function (b) {
        if (a === b) return a.overall.S ? 100 : 0;
        var p = findPair(sp_, a.group.name, b.group.name); return p && p.IS != null ? p.IS : 0; }); });
      h += '<div class="grid2"><div class="chart">' + C.heatmap(labels, M, { title: 'IS Sørensen antar stratum, semua tingkat', cell: 50, left: 150, top: 128 }) + '</div><div><div class="narr">' + N.sorensenStrata(R) + '</div>' +
        '<p class="hint">Sel per tingkat berisi <b>IS · MH</b>. Arahkan kursor ke label keputusan untuk melihat alasannya.</p></div></div>';
      h += pairTable(sp_, 'Stratum A', 'Stratum B');
    } else h += '<div class="narr">' + N.sorensenStrata(R) + '</div>';

    h += '<h3>Satu stratum, beda lokasi: boleh digabung?</h3><div class="narr">' + N.withinStratum(R) + '</div>';
    var wp = [];
    R.withinStratum.forEach(function (w) { w.pairs.forEach(function (p) { wp.push(Object.assign({ stratum: w.stratum }, p)); }); });
    if (wp.length) h += pairTable(wp, 'Lokasi A', 'Lokasi B', { stratum: true, reason: true });

    if (R.groupPairs.length) h += '<h3>Antar lokasi (semua stratum digabung, informatif)</h3><div class="narr">' + N.sorensenGroups(R) + '</div>' + pairTable(R.groupPairs, 'Lokasi A', 'Lokasi B', { noDecision: true });

    // Antar plot
    var idx = []; R.plots.forEach(function (p, i) { if (inGroup(p, g)) idx.push(i); });
    var labelsP = idx.map(function (i) { return R.plots[i].plot_id; }), sub = idx.map(function (i) { return idx.map(function (j) { return R.plotMatrix[i][j]; }); });
    h += '<h3>Antar plot: ' + esc(g.group.name) + ' (' + idx.length + ' plot)</h3><div class="grid2"><div class="chart">' + C.heatmap(labelsP, sub, { title: 'Matriks Sørensen antar plot' }) + '</div>';
    h += '<div class="tbl-wrap"><table><thead><tr>' + th('Plot', null, 1) + th('Lokasi', null, 1) + th('Stratum', 'stratum', 1) + th('S', 'S') + th('N', 'N') + th('H\'', 'H') + th('E', 'E') + th('Dmg', 'Dmg') + th('Mati') + '</tr></thead><tbody>' +
      idx.map(function (i) { var p = R.plots[i]; return '<tr><td class="t"><b>' + esc(p.plot_id) + '</b></td><td class="t">' + esc(p.lokasi) + '</td><td class="t">' + esc(p.stratum) + (p.tutupan && p.tutupan !== p.stratum ? ' <span class="hint">(' + esc(p.tutupan) + ')</span>' : '') + '</td><td>' + p.S + '</td><td>' + p.N + '</td><td>' + f(p.H, 3) + '</td><td>' + f(p.E, 3) + '</td><td>' + f(p.Dmg, 3) + '</td><td>' + p.dead + '</td></tr>'; }).join('') +
      '</tbody></table></div></div>';
    $('s-sor').innerHTML = h;
  }

  function diamItems(g) { return g.diam.map(function (d) { return { label: d.label, v: d.nha, extra: d.n + ' individu tercatat' }; }); }
  function isRJ(g) { return g.diamTot.n > 0 && g.diam.every(function (b, i) { return i === 0 || b.nha <= g.diam[i - 1].nha + 1e-9; }); }
  function renderStruct() {
    var g = curGroup(), P = S.R.params;
    var a = function (L) { return f(E.plotArea(P, L), 0); };
    var h = '<h2><span class="num">5</span>Struktur tegakan &amp; komposisi famili</h2><p class="sub">Kerapatan per kelas diameter dalam <b>individu per hektar (N/ha)</b>. Karena plotnya bersarang, tiap individu dibagi luas sampel tingkatnya: pancang (' + esc(E.levelCriteria(P, 'Pancang', true)) + ') pada plot ' + a('Pancang') +
      ' m², tiang pada ' + a('Tiang') + ' m², dan pohon pada ' + a('Pohon') + ' m² per plot. Jumlah individu mentah tidak bisa dibandingkan antar kelas karena luas plotnya berbeda. Semai dan pancang tanpa DBH tidak masuk sebaran ini (sebaran dimulai dari pancang).</p><div class="grid2"><div>';
    h += '<div class="chart">' + C.vbar(diamItems(g), { title: 'Sebaran kelas diameter: ' + g.group.name, xLabel: 'Kelas DBH [cm]', unit: 'cm', valueUnit: 'ind/ha', width: 560, left: 52 }) + '</div><div class="narr">' + N.structure(g) + '</div></div><div>';
    h += '<div class="chart">' + C.hbar(g.families.slice(0, 10).map(function (x) { return { label: x.family, v: x.ni, extra: x.S + ' spesies' }; }), { title: '10 famili teratas (jumlah individu)', unit: 'individu', width: 560 }) + '</div><div class="narr">' + N.families(g) + '</div></div></div>';
    ['lokasi', 'stratum'].forEach(function (dim) { var list = dimGroups(dim); if (list.length > 1) h += structBlock(list, dim); });
    $('s-str').innerHTML = h;
  }
  function structBlock(list, dim) {
    var ymax = Math.max.apply(null, list.map(function (x) { return Math.max.apply(null, x.diam.map(function (d) { return d.nha; })); }));
    var h = '<h3>Struktur tegakan per ' + dim + '</h3><div class="narr">' + N.structureCompare(list, dim) + '</div><p class="hint">Semua panel memakai skala sumbu yang sama agar tinggi batang bisa dibandingkan langsung.</p><div class="sm-grid">';
    list.forEach(function (x) {
      h += '<div class="chart sm">' + C.vbar(diamItems(x), { title: x.group.name + ' (' + x.nPlot + ' plot)', unit: 'cm', valueUnit: 'ind/ha', width: 340, height: 220, yMax: ymax, small: true, left: 48 }) + '</div>';
    });
    h += '</div><div class="tbl-wrap"><table><thead><tr>' + th(DIM_LABEL[dim], dim === 'stratum' ? 'stratum' : null, 1) + th('Plot', 'plot') + list[0].diam.map(function (d) { return th(d.label + ' cm', 'nha'); }).join('') +
      th('Total N/ha', 'nha') + th('LBDS [m²/ha]', 'ba') + th('J terbalik?', 'rj') + '</tr></thead><tbody>';
    list.forEach(function (x) {
      h += '<tr><td class="t"><b>' + esc(x.group.name) + '</b></td><td>' + x.nPlot + '</td>' + x.diam.map(function (d) { return '<td>' + f(d.nha, 1) + '</td>'; }).join('') +
        '<td><b>' + f(x.diamTot.nha, 1) + '</b></td><td>' + f(x.diamTot.ba, 2) + '</td><td>' + (x.diamTot.n ? (isRJ(x) ? 'Ya' : 'Tidak') : '–') + '</td></tr>';
    });
    return h + '</tbody></table></div>';
  }

  function renderKons() {
    var g = curGroup(), R = S.R;
    var list = R.speciesList.filter(function (s) { return !g.group.field || (g.group.field === 'lokasi' ? s.byLokasi[g.group.criteria] : s.byStratum[g.group.criteria]); });
    var rte = list.filter(function (s) { return s.rte; });
    var cnt = {}; list.forEach(function (s) { if (s.inLibrary && s.iucn) cnt[s.iucn] = (cnt[s.iucn] || 0) + 1; });
    var h = '<h2><span class="num">6</span>Spesies &amp; status konservasi</h2><p class="sub">Sumber status IUCN, CITES, dan P.106/2018: ' + esc(TP.statusSource(S.R)) + '. Spesies tanpa status ditandai "?" untuk dicek manual. Warna kategori mengikuti palet resmi IUCN Red List; logo IUCN sengaja tidak dipakai karena merupakan merek dagang terdaftar.</p>';
    h += '<div class="narr">' + N.conservation(R, g.group.field, g.group.criteria) + '</div>';
    h += '<div class="iucn-scale" aria-label="Sebaran kategori IUCN">' + N.IUCN_ORDER.map(function (k) {
      return '<div class="step' + (cnt[k] ? '' : ' zero') + '">' + iucnBadge(k) + '<div class="lbl">' + IUCN[k].id + '</div><div class="n">' + (cnt[k] || 0) + '</div></div>';
    }).join('') + '<div class="cap">Jumlah spesies per kategori IUCN · ' + esc(g.group.name) + '</div></div>';
    h += findingsBlock(g);
    if (rte.length) {
      h += '<h3>Spesies RTE (' + rte.length + ')</h3><div class="tbl-wrap"><table><thead><tr>' + th('Nama ilmiah', null, 1) + th('Famili', null, 1) + th('Nama lokal', null, 1) + th('IUCN', 'iucn') + th('CITES', 'cites') + th('P.106', 'p106') + th('Individu', 'N') +
        LEVELS.map(function (L) { return th(L); }).join('') + '</tr></thead><tbody>' +
        rte.map(function (s) { return '<tr><td class="t">' + sp(s.name) + '</td><td class="t">' + esc(s.family) + '</td><td class="t">' + esc(s.nama_lokal) + '</td><td>' + iucnBadge(s.iucn) + '</td><td>' + esc(s.cites || '-') + '</td><td>' + esc(s.p106 || '-') + '</td><td>' + s.ni + '</td>' + LEVELS.map(function (L) { return '<td>' + (s.byLevel[L] || '') + '</td>'; }).join('') + '</tr>'; }).join('') + '</tbody></table></div>';
    }
    var showLok = g.group.dim === 'all' && R.lokasiList.length > 1, showStr = g.group.dim === 'all' && R.stratumList.length > 1;
    h += '<h3>Daftar seluruh spesies (' + list.length + ')</h3><input class="search" id="spSearch" placeholder="Cari nama ilmiah / famili / nama lokal…"><div class="tbl-wrap"><table id="spTable"><thead><tr>' + th('Nama ilmiah', null, 1) + th('Famili', null, 1) + th('Nama lokal', null, 1) + th('IUCN', 'iucn') + th('CITES', 'cites') + th('P.106', 'p106') + th('Total', 'N') +
      LEVELS.map(function (L) { return th(L); }).join('') + (showStr ? R.stratumList.map(function (l) { return '<th class="col-dim">' + esc(l) + '</th>'; }).join('') : '') + (showLok ? R.lokasiList.map(function (l) { return '<th class="col-dim">' + esc(l) + '</th>'; }).join('') : '') + '</tr></thead><tbody>' +
      list.map(function (s) {
        return '<tr data-q="' + esc((s.name + ' ' + s.family + ' ' + s.nama_lokal).toLowerCase()) + '"><td class="t">' + sp(s.name) + '</td><td class="t">' + esc(s.family) + '</td><td class="t">' + esc(s.nama_lokal) + '</td><td>' + (s.inLibrary ? iucnBadge(s.iucn) : '<span class="hint" data-tip="Belum ada di pustaka EBONI. Cek manual di IUCN Red List.">?</span>') + '</td><td>' + esc(s.cites || '-') + '</td><td>' + esc(s.p106 || '-') + '</td><td><b>' + s.ni + '</b></td>' +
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
      N.FIND_COLS[lang].map(function (c) { return '<th>' + esc(c) + '</th>'; }).join('') + '</tr></thead><tbody><tr>' +
      N.FIND_KEYS.map(function (k) { return '<td>' + F[k] + '</td>'; }).join('') + '</tr></tbody></table></div><p class="rep-note">' + esc(N.findingsText(F, lang)) + '</p></figure>';
  }
  function findingsBlock(g) {
    var R = S.R, lang = S.lang, en = lang === 'en';
    var units = g.group.dim === 'all' ? R.lokasiList.map(function (l) { return E.findings(R, 'lokasi', l); }) : [E.findings(R, g.group.field, g.group.criteria)];
    var h = '<div class="rep-head"><h3>Ringkasan temuan tumbuhan ' + (g.group.dim === 'all' ? 'per lokasi' : '· ' + esc(g.group.name)) + '</h3>' +
      '<div class="seg sm" id="langSeg" aria-label="Bahasa tabel laporan"><button data-lang="id" class="' + (en ? '' : 'on') + '">Indonesia</button><button data-lang="en" class="' + (en ? 'on' : '') + '">English</button></div></div>' +
      '<p class="sub">Format tabel laporan forest inventory / Project Description. Klik <b>Salin tabel</b> lalu tempel (Ctrl+V) langsung di Word; judul tabel ditulis di atasnya agar Anda bisa memakai penomoran caption Word sendiri.</p>';
    h += '<div class="rep-grid">' + units.map(function (F) { return findTable(F, lang); }).join('') + '</div>';
    if (g.group.dim === 'all' && units.length > 1) {
      var all = E.findings(R, null, null);
      h += '<figure class="rep-fig wide"><figcaption>' + (en ? 'Plants findings summary by site' : 'Rekap temuan tumbuhan per lokasi') + '</figcaption><div class="tbl-wrap rep-wrap"><table class="rep"><thead><tr><th>' + (en ? 'Site' : 'Lokasi') + '</th>' +
        N.FIND_COLS[lang].map(function (c) { return '<th>' + esc(c) + '</th>'; }).join('') + '</tr></thead><tbody>' +
        units.map(function (F) { return '<tr><td>' + esc(F.place) + '</td>' + N.FIND_KEYS.map(function (k) { return '<td>' + F[k] + '</td>'; }).join('') + '</tr>'; }).join('') +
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
    if (!ok) throw new Error('Clipboard tidak tersedia');
  }
  function copyTable(table, btn) {
    var t = tableForWord(table), old = btn.innerHTML;
    var done = function () { btn.innerHTML = '✓ Tersalin'; btn.classList.add('ok'); setTimeout(function () { btn.innerHTML = old; btn.classList.remove('ok'); }, 1600); };
    var fail = function (e) { console.warn(e); alert('Tabel tidak bisa disalin otomatis di browser ini. Blok tabel dengan mouse lalu tekan Ctrl+C.'); };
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
      bar.innerHTML = '<button type="button" class="copy-btn" title="Salin tabel (format Word: header hitam, garis tepi, nama ilmiah miring) lalu tempel dengan Ctrl+V">⧉ Salin tabel</button>';
      w.parentNode.insertBefore(bar, w);
    });
  }

  // ---------- dev-03: lampiran DOCX ----------
  var DX_KEY = 'eboni.docx.v1';
  function dxSaved() { try { return JSON.parse(localStorage.getItem(DX_KEY) || '{}'); } catch (e) { return {}; } }
  function dxUnits() {
    var scope = document.querySelector('input[name="dxScope"]:checked').value, box = $('dxUnits');
    if (scope === 'all') { box.innerHTML = '<span class="hint">Satu bagian berisi seluruh data.</span>'; $('dxIncAllRow').style.display = 'none'; return; }
    $('dxIncAllRow').style.display = '';
    box.innerHTML = dimGroups(scope).map(function (g) { return '<label class="ck"><input type="checkbox" name="dxUnit" value="' + g.group.code + '" checked> ' + esc(g.group.name) + ' <span class="hint">(' + g.nPlot + ' plot)</span></label>'; }).join('') || '<span class="hint">Tidak ada kelompok ' + scope + '.</span>';
  }
  function openDocx() {
    var sv = dxSaved(), form = $('dxForm');
    if (sv.sections) Object.keys(sv.sections).forEach(function (k) { var el = form.querySelector('[name="dxSec"][value="' + k + '"]'); if (el) el.checked = !!sv.sections[k]; });
    ['charts', 'narr', 'landscape'].forEach(function (k) { if (sv[k] != null) $('dx_' + k).checked = !!sv[k]; });
    if (sv.topN != null) $('dx_topN').value = String(sv.topN);
    if (sv.title) $('dx_title').value = sv.title;
    if (sv.prefix != null) $('dx_prefix').value = sv.prefix;
    $('dx_lang').value = S.lang;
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
      title: $('dx_title').value.trim() || RP.DEFAULTS.title, prefix: $('dx_prefix').value
    };
  }
  // ---------- dev-04: mode terang / gelap ----------
  var THEME_KEY = 'eboni.theme';
  function applyTheme(t, save) {
    document.documentElement.setAttribute('data-theme', t);
    C.setTheme(t);
    $('btnTheme').setAttribute('aria-label', t === 'dark' ? 'Mode gelap aktif. Klik untuk mode terang' : 'Mode terang aktif. Klik untuk mode gelap');
    $('btnTheme').title = t === 'dark' ? 'Ganti ke mode terang' : 'Ganti ke mode gelap';
    if (save) try { localStorage.setItem(THEME_KEY, t); } catch (e) { /* abaikan */ }
    if (S.R) renderAll();
  }
  function makeDocx(ev) {
    ev.preventDefault();
    var o = readDocxOpt(), R = S.R;
    if (o.scope !== 'all' && !o.units.length && !o.includeAll) { $('dxMsg').textContent = 'Pilih minimal satu ' + o.scope + '.'; return; }
    if (!Object.keys(o.sections).some(function (k) { return o.sections[k]; })) { $('dxMsg').textContent = 'Pilih minimal satu isi lampiran.'; return; }
    try { localStorage.setItem(DX_KEY, JSON.stringify(o)); } catch (e) { /* abaikan */ }
    var btn = $('dxGo'), old = btn.innerHTML; btn.disabled = true; btn.innerHTML = '<span class="loading"></span> Menyusun DOCX…';
    var groups = o.scope === 'all' ? [R.results[0]] : R.results.filter(function (g) { return g.group.dim === o.scope && o.units.indexOf(g.group.code) >= 0; });
    if (o.includeAll) groups.unshift(R.results[0]);
    var images = {}, jobs = [];
    function job(key, svg) { jobs.push(C.svgToPng(svg, 2).then(function (img) { images[key] = img; }, function (e) { console.warn('Grafik dilewati:', key, e); })); }
    if (o.charts) C.withLight(function () { groups.forEach(function (g) {
      if (o.sections.inp) LEVELS.forEach(function (L) { var l = g.levels[L]; if (l.S) job(g.group.code + '_' + L, C.inpBars(l.rows, l.useDR, { title: 'INP tertinggi: ' + L + ' · ' + g.group.name, width: 760 })); });
      if (o.sections.str) job('dia_' + g.group.code, C.vbar(diamItems(g), { title: 'Sebaran kelas diameter: ' + g.group.name, xLabel: 'Kelas DBH [cm]', unit: 'cm', valueUnit: 'ind/ha', width: 560, left: 52 }));
      if (o.sections.div && o.narr && g.group.dim === 'all') cmpDims().forEach(function (dim) {
        job('sum_' + dim + '_H', C.groupedBars(LEVELS, seriesFor(dimGroups(dim), 'H'), Object.assign({ width: 520, height: 300 }, DIV_OPT.H, { title: DIV_OPT.H.title + ' per ' + dim })));
      });
    }); });
    Promise.all(jobs).then(function () {
      var doc = RP.build(window.docx, R, Object.assign({}, o, { fileName: S.fileName, version: X.APP.version, images: images }));
      return window.docx.Packer.toBlob(doc);
    }).then(function (blob) {
      var stamp = new Date().toISOString().slice(0, 10).replace(/-/g, '');
      var base_ = S.fileName.replace(/\.[^.]+$/, '').replace(/[^\w\-]+/g, '_');
      download(blob, 'EBONI_lampiran_' + base_ + '_' + (o.scope === 'all' ? 'semua' : 'per' + o.scope) + '_' + stamp + '.docx');
      $('dxDlg').close();
    }).catch(function (e) { console.error(e); $('dxMsg').textContent = 'Gagal membuat DOCX: ' + e.message; })
      .then(function () { btn.disabled = false; btn.innerHTML = old; });
  }

  function renderQA() {
    var R = S.R, t = R.totals, hm = R.headerMap;
    var lvC = {}; LEVELS.forEach(function (L) { lvC[L] = R.records.filter(function (r) { return r.include && r.level === L; }).length; });
    var h = '<h2><span class="num">7</span>Audit data (QA/QC)</h2><p class="sub">Pemeriksaan otomatis sebelum analisis. Nomor baris mengacu pada baris di file CSV (header = baris 1).</p>';
    h += '<div class="kpis">' + kpi(t.rows, 'Baris terbaca') + kpi(t.alive, 'Individu hidup') + kpi(t.dead, 'Mati (dikeluarkan)') + kpi(t.empty, 'Penanda plot kosong') + kpi(t.plots, 'Plot unik') + kpi(t.strata, 'Stratum') + kpi(R.issues.filter(function (i) { return i.level !== 'info'; }).length, 'Peringatan/galat') + '</div>';
    h += '<p class="hint">Individu per tingkat: ' + LEVELS.map(function (L) { return L + ' <b>' + lvC[L] + '</b>'; }).join(' · ') + '. Pemisah CSV terdeteksi: <code>' + (R.delimiter === '\t' ? 'TAB' : R.delimiter) + '</code>. Kolom dikenali: ' +
      Object.keys(hm.map).map(function (k) { return '<code>' + k + '</code>←"' + esc(hm.headers[hm.map[k]]) + '"'; }).join(', ') + '.</p>';
    // Pembakuan stratum
    var seen = {}, order = [];
    R.records.forEach(function (r) {
      var k = r.stratumInput + '→' + r.stratumRow;
      if (!seen[k]) { seen[k] = { input: r.stratumInput, out: r.stratumRow, how: E.normStratum(r.stratumInput).how, rows: 0, plots: {} }; order.push(k); }
      seen[k].rows++; seen[k].plots[r.plotKey] = 1;
    });
    var HOW = { baku: ['hi', 'Sudah baku'], alias: ['mid', 'Dibakukan'], tidak_baku: ['lo', 'Tidak baku'], kosong: ['lo', 'Kosong'] };
    h += '<h3>Pembakuan stratum</h3><div class="tbl-wrap"><table><thead><tr>' + th('Nilai di CSV', null, 1) + th('Stratum baku', 'stratum', 1) + th('Status') + th('Baris') + th('Plot', 'plot') + '</tr></thead><tbody>' +
      order.map(function (k) { var o = seen[k], hw = HOW[o.how]; return '<tr><td class="t">' + (o.input ? esc(o.input) : '<span class="hint">(kosong)</span>') + '</td><td class="t"><b>' + esc(o.out) + '</b></td><td><span class="pill ' + hw[0] + '">' + hw[1] + '</span></td><td>' + o.rows + '</td><td>' + Object.keys(o.plots).length + '</td></tr>'; }).join('') +
      '</tbody></table></div><p class="hint">Daftar baku: ' + E.STRATA.map(function (s) { return esc(s.name); }).join(' · ') + '. ' + esc(E.STRATUM_ALIAS_HELP) + ' Satu plot hanya boleh berisi satu stratum.</p>';
    if (R.issues.length) {
      h += '<h3>Temuan validasi</h3><div class="tbl-wrap"><table><thead><tr><th class="t">Tingkat</th><th class="t">Kode</th><th>Baris CSV</th><th class="t">Keterangan</th></tr></thead><tbody>' +
        R.issues.map(function (i) { return '<tr><td class="t"><span class="pill ' + (i.level === 'error' ? 'lo' : i.level === 'warning' ? 'mid' : 'hi') + '">' + i.level + '</span></td><td class="t"><code>' + i.code + '</code></td><td>' + (i.row || '–') + '</td><td class="t" style="white-space:normal">' + esc(i.msg) + '</td></tr>'; }).join('') + '</tbody></table></div>';
    } else h += '<div class="alert ok">Tidak ada temuan. Data siap dianalisis.</div>';
    $('s-qa').innerHTML = h;
  }

  function renderMethod() {
    var P = S.R.params, pl = S.R.pooling;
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

  // ---------- Penelusuran (trace) ----------
  function openTrace(key) {
    var g = curGroup(), L = S.level, l = g.levels[L], x = l.rows.filter(function (r) { return r.key === key; })[0];
    if (!x) return;
    var recs = S.R.records.filter(function (r) { return r.include && r.level === L && r.speciesKey === key && inGroup(r, g); });
    var plots = {}; recs.forEach(function (r) { plots[r.plot_id + ' (' + r.lokasi + ')'] = 1; });
    var sheet = g.group.code + '_' + L;
    $('drTitle').innerHTML = sp(x.name) + ' · ' + L + ' · ' + esc(g.group.name);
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
  function closeTrace() { $('drawer').classList.remove('open'); $('scrim').classList.remove('on'); }

  // ---------- Ekspor ----------
  function exportXlsx() {
    var btn = $('btnXlsx'), old = btn.innerHTML;
    btn.disabled = true; btn.innerHTML = '<span class="loading"></span> Menyiapkan XLSX…';
    var R = S.R, jobs = [], images = {}, prevTheme = C.theme();
    C.setTheme('light'); // grafik di XLSX selalu versi terang
    function job(key, svg, scale) { jobs.push(C.svgToPng(svg, scale || 2).then(function (img) { images[key] = img; })); }
    R.results.forEach(function (g) {
      LEVELS.forEach(function (L) {
        var l = g.levels[L]; if (!l.S) return;
        job(g.group.code + '_' + L, C.inpBars(l.rows, l.useDR, { title: 'INP tertinggi: ' + L + ' · ' + g.group.name, width: 760 }));
      });
    });
    var dims = cmpDims();
    (dims.length ? dims : ['all']).forEach(function (dim) {
      var list = dim === 'all' ? [R.results[0]] : dimGroups(dim);
      ['H', 'E', 'Dmg', 'S'].forEach(function (k) {
        job('sum_' + dim + '_' + k, C.groupedBars(LEVELS, seriesFor(list, k), Object.assign({ width: 520, height: 300 }, DIV_OPT[k], { title: DIV_OPT[k].title + (dim === 'all' ? '' : ' per ' + dim) })));
      });
      if (dim !== 'all') {
        var cls = list[0].diam.map(function (d) { return d.label; });
        job('str_' + dim, C.groupedBars(cls, list.map(function (x, i) { return { name: x.group.name, color: C.SERIES[i % 8], values: x.diam.map(function (d) { return d.nha; }) }; }), { title: 'Kerapatan per kelas diameter [ind/ha] per ' + dim, label: 'N/ha', width: 760, height: 320 }));
      }
    });
    job('str_ALL', C.vbar(diamItems(R.results[0]), { title: 'Sebaran kelas diameter: ' + R.results[0].group.name, xLabel: 'Kelas DBH [cm]', unit: 'cm', valueUnit: 'ind/ha', width: 560, left: 52 }));
    C.setTheme(prevTheme);
    jobs.push(C.svgToPng($('logoIcon').outerHTML.replace('<svg ', '<svg width="512" height="512" '), 1).then(function (img) { images.logo = img; }));
    jobs = jobs.map(function (j) { return j.catch(function (e) { console.warn('Grafik tidak bisa disisipkan:', e); }); });
    Promise.all(jobs).then(function () {
      var wb = X.build(window.ExcelJS, R, { fileName: S.fileName, images: images, lang: S.lang });
      return wb.xlsx.writeBuffer();
    }).then(function (buf) {
      var stamp = new Date().toISOString().slice(0, 10).replace(/-/g, '');
      var base_ = S.fileName.replace(/\.[^.]+$/, '').replace(/[^\w\-]+/g, '_');
      download(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), 'EBONI_analisis_' + base_ + '_' + stamp + '.xlsx');
    }).catch(function (e) { console.error(e); alert('Gagal membuat XLSX: ' + e.message); })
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
    if (nb) parts.push('pustaka bawaan versi pribadi: <b>' + nb + ' spesies</b>');
    if (LIB_USER) parts.push('pustaka saya: <b>' + esc(LIB_USER.name) + '</b> (' + Object.keys(LIB_USER.entries).length + ' spesies, dimuat ' + esc(LIB_USER.date) + ')');
    $('libState').innerHTML = parts.length ? 'Aktif: ' + parts.join(' + ') + '.' :
      'Belum ada pustaka. Status konservasi tetap terbaca bila data memiliki kolom <code>iucn</code>, <code>cites</code>, atau <code>p106</code>; atau muat CSV pustaka (nama_ilmiah + status). Pustaka disimpan di browser ini saja.';
    $('btnLibClear').hidden = !LIB_USER;
  }
  function parseLib(text, name) {
    var p = E.parseCSV(text), H = p.header.map(E.normHeader), col = {};
    ['nama_ilmiah', 'famili', 'nama_lokal', 'iucn', 'cites', 'p106'].forEach(function (k) {
      for (var i = 0; i < H.length; i++) if (E.ALIASES[k].indexOf(H[i]) >= 0 && !(k in col)) col[k] = i;
    });
    if (col.nama_ilmiah === undefined) throw new Error('kolom nama_ilmiah tidak ditemukan (header terbaca: ' + p.header.join(', ') + ')');
    if (col.iucn === undefined && col.cites === undefined && col.p106 === undefined) throw new Error('tidak ada kolom iucn, cites, atau p106');
    var out = {}, n = 0, g = function (r, k) { return col[k] === undefined ? '' : E.cleanText(r[col[k]]); };
    p.rows.forEach(function (r) {
      var nm = g(r, 'nama_ilmiah'); if (!nm || E.isNameBlank(nm)) return;
      var c = g(r, 'cites');
      out[nm.toLowerCase()] = { nama_ilmiah: nm, family: g(r, 'famili'), nama_lokal: g(r, 'nama_lokal'), iucn: E.normIUCN(g(r, 'iucn')),
        cites: col.cites === undefined ? '' : (E.citesApp(c) ? 'App.' + E.citesApp(c) : 'NA'), p106: E.normP106(g(r, 'p106')) || (col.p106 === undefined ? '' : 'NP'), sumber: name };
      n++;
    });
    if (!n) throw new Error('tidak ada baris spesies');
    return { name: name, date: new Date().toLocaleDateString('id-ID'), entries: out };
  }
  function restoreLib() { try { var v = JSON.parse(localStorage.getItem(LIB_KEY) || 'null'); if (v && v.entries) LIB_USER = v; } catch (e) { /* abaikan */ } buildLib(); libUI(); }
  function libFormat() {
    var t = 'nama_ilmiah,famili,nama_lokal,iucn,cites,p106\n' +
      'Genus spesies,Famili,Nama lokal,CR / EN / VU / NT / LC / DD,I / II / III / kosong,P (dilindungi) / NP\n';
    download(new Blob(['\ufeff' + t], { type: 'text/csv;charset=utf-8' }), 'EBONI_format_pustaka_status.csv');
  }

  // ---------- dev-05: laporan dari template Word ----------
  var TP_KEY = 'eboni.report.v1', TP_META = ['judul_laporan', 'sub_judul', 'nama_proyek', 'penyusun', 'instansi'];
  var tpUser = null; // {name, bytes}
  function b64bytes(b64) { var s = atob(b64), u = new Uint8Array(s.length); for (var i = 0; i < s.length; i++) u[i] = s.charCodeAt(i); return u; }
  function tpSrc() { var r = document.querySelector('input[name="tpSrc"]:checked'); return r ? r.value : 'builtin'; }
  // Template bawaan selalu versi terbaru: lewat http(s) file .docx dibaca langsung dari folder template
  // (EBONI_TEMPLATE_INFO.url); lewat file:// dipakai salinan tertanam yang dibuat tools/sync_template.js.
  var tpBuiltin = null; // {bytes, from: 'file'|'embedded', saved: Date|null}
  function docSaved(bytes) {
    return window.JSZip.loadAsync(bytes).then(function (z) { var f = z.file('docProps/core.xml'); return f ? f.async('string') : ''; })
      .then(function (x) { var m = /<dcterms:modified[^>]*>([^<]+)</.exec(x || ''); return m ? new Date(m[1]) : null; }).catch(function () { return null; });
  }
  function loadBuiltin() {
    var INFO = window.EBONI_TEMPLATE_INFO || {};
    var emb = function () { return window.EBONI_TEMPLATE_DOCX ? { bytes: b64bytes(window.EBONI_TEMPLATE_DOCX), from: 'embedded' } : null; };
    var p = (/^https?:$/.test(location.protocol) && INFO.url && window.fetch)
      ? fetch(INFO.url + (INFO.url.indexOf('?') < 0 ? '?' : '&') + 't=' + Date.now(), { cache: 'no-store' })
        .then(function (r) { if (!r.ok) throw new Error('HTTP ' + r.status); return r.arrayBuffer(); })
        .then(function (ab) { var u = new Uint8Array(ab); if (u[0] !== 0x50 || u[1] !== 0x4B) throw new Error('bukan .docx'); return { bytes: u, from: 'file' }; })
        .catch(function (e) { console.warn('Template .docx tidak terbaca langsung, memakai salinan tertanam:', e.message); return emb(); })
      : Promise.resolve(emb());
    return p.then(function (t) { if (!t) return null; return docSaved(t.bytes).then(function (d) { t.saved = d; tpBuiltin = t; return t; }); });
  }
  function tpBytes() {
    if (tpSrc() === 'user') return Promise.resolve(tpUser ? tpUser.bytes : null);
    return (tpBuiltin ? Promise.resolve(tpBuiltin) : loadBuiltin()).then(function (t) { return t ? t.bytes : null; });
  }
  function builtinNote() {
    var t = tpBuiltin, INFO = window.EBONI_TEMPLATE_INFO || {};
    if (!t) return '';
    var when = t.saved ? t.saved.toLocaleString('id-ID', { day: 'numeric', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' }) : '–';
    return '<b>Template bawaan</b>, disimpan ' + esc(when) + (t.from === 'file' ? ' · dibaca langsung dari <code>' + esc(INFO.url || '') + '</code>' :
      ' · salinan tertanam di aplikasi (setelah mengedit template di Word, jalankan <code>perbarui_template.cmd</code>)') + '.<br>';
  }
  function tpScanUI() {
    var box = $('tpScan'), up = $('tpUploads');
    $('tpMsg').textContent = '';
    return tpBytes().then(function (b) {
    if (!b) { box.innerHTML = tpSrc() === 'user' ? 'Pilih file template .docx Anda.' : '<span class="warn">Template bawaan tidak ditemukan (assets/template_laporan.js).</span>'; up.innerHTML = ''; return null; }
    return TP.scan(window.JSZip, b).then(function (sc) {
      box.innerHTML = (tpSrc() === 'user' ? '<b>' + esc(tpUser.name) + '</b>: ' : builtinNote()) + sc.nilai.length + ' nilai, ' + sc.tabel.length + ' tabel, ' + sc.grafik.length + ' grafik, ' + sc.narasi.length + ' narasi, ' + sc.unggahan.length + ' peta/gambar.' +
        (sc.unknown.length ? '<br><span class="warn">Penanda tidak dikenal (akan dibiarkan apa adanya): ' + sc.unknown.map(function (x) { return '<code>{{' + esc(x) + '}}</code>'; }).join(' ') + '</span>' : '');
      up.innerHTML = sc.unggahan.length ? '<div class="hint" style="margin-top:6px">Gambar untuk penanda peta/gambar (opsional; bila kosong, penanda dan caption-nya dihapus):</div>' +
        sc.unggahan.map(function (k) { return '<label class="tp-up"><code>{{' + esc(k) + '}}</code><input type="file" accept="image/png,image/jpeg" data-ph="' + esc(k) + '"></label>'; }).join('') : '';
      return sc;
    });
    }).catch(function (e) { box.innerHTML = '<span class="warn">Template tidak bisa dibaca: ' + esc(e.message) + '</span>'; up.innerHTML = ''; return null; });
  }
  function openReport() {
    var R = S.R, sel = $('tp_scope');
    sel.innerHTML = '<option value="ALL">Seluruh data (' + R.results[0].nPlot + ' plot)</option>' + ['lokasi', 'stratum'].map(function (d) {
      var l = dimGroups(d); return l.length ? '<optgroup label="Per ' + d + '">' + l.map(function (g) { return '<option value="' + g.group.code + '">' + esc(g.group.name) + ' (' + g.nPlot + ' plot)</option>'; }).join('') + '</optgroup>' : '';
    }).join('');
    try { var sv = JSON.parse(localStorage.getItem(TP_KEY) || 'null'); if (sv) { TP_META.forEach(function (k) { if (sv[k] != null) $('tp_' + k).value = sv[k]; }); if (sv.topN != null) $('tp_topN').value = sv.topN; } } catch (e) { /* abaikan */ }
    $('tpMsg').textContent = ''; $('tpMsg').className = 'err-text';
    tpBuiltin = null; // baca ulang setiap dialog dibuka agar template yang baru disimpan langsung terpakai
    tpScanUI();
    $('tpDlg').showModal();
  }
  function scopedResult(code) {
    var R = S.R;
    if (code === 'ALL') return { R: R, name: null };
    var g = R.results.filter(function (x) { return x.group.code === code; })[0];
    var recs = R.records.filter(function (r) { return r[g.group.field] === g.group.criteria; });
    var Rs = E.analyze({ params: R.params, records: recs, issues: [], headerMap: R.headerMap }, LIB);
    return { R: Rs, name: (g.group.dim === 'lokasi' ? 'lokasi ' : 'stratum ') + g.group.name };
  }
  function readImage(file) {
    return new Promise(function (res, rej) {
      var fr = new FileReader();
      fr.onload = function () { var im = new Image(); im.onload = function () { res({ dataUrl: fr.result, width: im.naturalWidth, height: im.naturalHeight, ext: /jpe?g/i.test(file.type) ? 'jpeg' : 'png' }); }; im.onerror = function () { rej(new Error('gambar ' + file.name + ' tidak terbaca')); }; im.src = fr.result; };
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
    if (!bytes) { m.textContent = tpSrc() === 'user' ? 'Pilih file template .docx terlebih dulu.' : 'Template bawaan tidak ditemukan.'; return; }
    var meta = {}; TP_META.forEach(function (k) { meta[k] = $('tp_' + k).value.trim(); });
    var topN = +$('tp_topN').value;
    try { localStorage.setItem(TP_KEY, JSON.stringify(Object.assign({ topN: topN }, meta))); } catch (e) { /* abaikan */ }
    var sc = scopedResult($('tp_scope').value), btn = $('tpGo'), old = btn.innerHTML;
    btn.disabled = true; btn.innerHTML = '<span class="loading"></span> Menyusun laporan…'; m.textContent = '';
    var images = {}, maps = {};
    TP.scan(window.JSZip, bytes).then(function (scan) {
      var svgs = C.withLight(function () { return TP.chartSvgs(sc.R, scan.grafik, C, { scopeName: sc.name }); });
      var jobs = Object.keys(svgs).map(function (k) { return C.svgToPng(svgs[k], 2).then(function (img) { images[k] = img; }, function (e) { console.warn('Grafik dilewati:', k, e); }); });
      Array.prototype.forEach.call(document.querySelectorAll('#tpUploads input[type=file]'), function (inp) {
        if (inp.files[0]) jobs.push(readImage(inp.files[0]).then(function (img) { maps[inp.getAttribute('data-ph')] = img; }));
      });
      return Promise.all(jobs);
    }).then(function () {
      return TP.fill(window.JSZip, bytes, sc.R, { meta: meta, images: images, maps: maps, topN: topN || 0, version: X.APP.version, fileName: S.fileName, scopeName: sc.name, outputType: 'blob' });
    }).then(function (res) {
      var stamp = new Date().toISOString().slice(0, 10).replace(/-/g, ''), base_ = S.fileName.replace(/\.[^.]+$/, '').replace(/[^\w\-]+/g, '_');
      var scopeTag = $('tp_scope').value === 'ALL' ? 'semua' : sc.name.replace(/[^\w\-]+/g, '_');
      download(res.data, 'EBONI_laporan_' + base_ + '_' + scopeTag + '_' + stamp + '.docx');
      var r = res.report;
      m.className = 'ok-text';
      m.innerHTML = 'Laporan diunduh: ' + r.tables + ' tabel, ' + r.charts + ' grafik, ' + r.maps + ' peta/gambar, ' + r.scalars + ' nilai.' +
        (r.removed.length ? ' Dihapus karena tidak ada data/gambar: ' + r.removed.map(function (x) { return '{{' + esc(x) + '}}'; }).join(', ') + '.' : '') +
        (r.unknown.length ? ' <span class="err-text">Tidak dikenal: ' + r.unknown.map(function (x) { return '{{' + esc(x) + '}}'; }).join(', ') + '.</span>' : '');
    }).catch(function (e) { console.error(e); m.className = 'err-text'; m.textContent = 'Gagal membuat laporan: ' + e.message; })
      .then(function () { btn.disabled = false; btn.innerHTML = old; });
  }
  function kamusCsv() {
    var q = function (v) { return '"' + String(v).replace(/"/g, '""') + '"'; }, rows = [['penanda', 'jenis', 'kelompok', 'keterangan']];
    TP.KAMUS.forEach(function (k) { rows.push(['{{' + k.key + '}}', 'nilai', k.group, k.desc]); });
    Object.keys(TP.NARASI).forEach(function (k) { rows.push(['{{narasi:' + k + '}}', 'narasi (paragraf sendiri)', 'Narasi', TP.NARASI[k]]); });
    Object.keys(TP.TABEL).forEach(function (k) { rows.push(['{{tabel:' + k + '}}', 'tabel (paragraf sendiri)', 'Tabel', TP.TABEL[k]]); });
    Object.keys(TP.GRAFIK).forEach(function (k) { rows.push(['{{grafik:' + k + '}}', 'grafik (paragraf sendiri)', 'Grafik', TP.GRAFIK[k]]); });
    rows.push(['{{peta:nama_bebas}}', 'peta (paragraf sendiri)', 'Unggahan', 'Gambar peta yang diunggah di dialog Laporan. Bila tidak diunggah, penanda dan caption di bawahnya dihapus.']);
    rows.push(['{{gambar:nama_bebas}}', 'gambar (paragraf sendiri)', 'Unggahan', 'Foto/ilustrasi yang diunggah di dialog Laporan (mis. dokumentasi lapangan). Aturan sama dengan peta.']);
    download(new Blob(['\ufeff' + rows.map(function (r) { return r.map(q).join(','); }).join('\r\n')], { type: 'text/csv;charset=utf-8' }), 'EBONI_daftar_penanda_template.csv');
  }

  // ---------- Event ----------
  $('btnPick').addEventListener('click', function () { $('file').click(); });
  $('file').addEventListener('change', function () { readFile(this.files[0]); this.value = ''; });
  $('btnSample').addEventListener('click', function () {
    var SM = window.EBONI_SAMPLE;
    if (!SM) { msg('Data contoh tidak ditemukan (sample_dummy_persegi.js).'); return; }
    if (SM.params && SM.params.plotShape && E.PLOT_SHAPES[SM.params.plotShape]) { // desain plot data contoh
      readSizes(); PRM.shape = SM.params.plotShape;
      if (SM.params.plotSize) LEVELS.forEach(function (L) { if (SM.params.plotSize[L] > 0) PRM.sizes[PRM.shape][L] = SM.params.plotSize[L]; });
      var rd = document.querySelector('input[name="plotShape"][value="' + PRM.shape + '"]'); if (rd) rd.checked = true;
      fillSizes(); saveParams();
    }
    load(SM.csv, SM.name);
    if (S.R && SM.label) msg('Memakai data contoh: ' + esc(SM.label) + '. Parameter plot disesuaikan otomatis.', 'ok');
  });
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
  $('tpDlTpl').addEventListener('click', function () { (tpBuiltin ? Promise.resolve(tpBuiltin) : loadBuiltin()).then(function (t) { if (t) download(new Blob([t.bytes], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }), 'EBONI_template_laporan_vegetasi.docx'); }); });
  $('tpDlKamus').addEventListener('click', kamusCsv);
  $('btnLibLoad').addEventListener('click', function () { $('libFile').click(); });
  $('btnLibFmt').addEventListener('click', libFormat);
  $('btnLibClear').addEventListener('click', function () { LIB_USER = null; try { localStorage.removeItem(LIB_KEY); } catch (e) { /* abaikan */ } buildLib(); libUI(); if (S.text) load(S.text, S.fileName); });
  $('libFile').addEventListener('change', function () {
    var fl = this.files[0]; this.value = ''; if (!fl) return;
    var rd = new FileReader();
    rd.onload = function () {
      try { LIB_USER = parseLib(String(rd.result), fl.name); } catch (e) { msg('Pustaka tidak bisa dibaca: ' + esc(e.message) + '. Unduh format untuk contoh susunan kolom.'); return; }
      try { localStorage.setItem(LIB_KEY, JSON.stringify(LIB_USER)); } catch (e) { msg('Pustaka dipakai, tetapi terlalu besar untuk disimpan di browser.', 'warn'); }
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
    var lg = e.target.closest('#langSeg button'); if (lg) { S.lang = lg.getAttribute('data-lang'); renderKons(); return; }
    var cp = e.target.closest('.copy-btn'); if (cp) { var w = cp.parentNode.nextElementSibling; if (w && w.querySelector('table')) copyTable(w.querySelector('table'), cp); return; }
    var tr = e.target.closest('tr.click'); if (tr) { openTrace(tr.getAttribute('data-sp')); }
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
