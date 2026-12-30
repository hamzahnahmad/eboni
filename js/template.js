/*!
 * EBONI — template.js : mengisi template laporan Word (.docx) milik pengguna. v0.0 dev-06
 *
 * Pengguna menulis template di Word (cover, heading, caption, narasi) dan menaruh penanda:
 *   {{nama}}            nilai tunggal di tengah kalimat (format huruf penanda dipertahankan)
 *   {{narasi:nama}}     paragraf narasi otomatis EBONI (bila penanda berdiri sendiri di satu paragraf)
 *   {{tabel:nama}}      tabel (penanda harus berdiri sendiri di satu paragraf); {{tabel:inp_pohon|20}} = 20 baris teratas
 *   {{grafik:nama}}     grafik PNG; bila datanya tidak ada, penanda DAN caption di bawahnya dihapus
 *   {{peta:nama}}       gambar peta yang diunggah pengguna; bila tidak diunggah, penanda dan caption-nya dihapus
 *   {{gambar:nama}}     foto/ilustrasi yang diunggah pengguna (mis. dokumentasi lapangan); aturan sama dengan peta
 * Penomoran caption memakai field SEQ Word di template (Insert Caption), jadi Daftar Tabel/Gambar/Grafik/Peta tetap otomatis.
 *
 * Bebas pustaka XML: manipulasi string OOXML saja, sehingga sama persis di browser dan Node (untuk pengujian).
 * ZIP memakai JSZip (MIT), diberikan oleh pemanggil.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./engine.js'), require('./narrative.js'));
  else root.EBONI_TEMPLATE = factory(root.EBONI_ENGINE, root.EBONI_NARRATIVE);
})(typeof self !== 'undefined' ? self : this, function (E, N) {
  'use strict';
  var LEVELS = E.LEVELS;
  var f = function (x, d) { return E.fmt(x, d == null ? 2 : d); };
  var lc = function (s) { return String(s).toLowerCase(); };
  var PH_RE = /\{\{\s*([^{}]+?)\s*\}\}/g;
  var EMU_PX = 9525, EMU_DXA = 635;

  // ======================================================================
  // 1. KAMUS PLACEHOLDER (sumber tunggal untuk dokumentasi & validasi)
  // ======================================================================
  var LV = { Semai: 'semai', Pancang: 'pancang', Tiang: 'tiang', Pohon: 'pohon' };
  var KAMUS = [];
  function k(key, group, desc) { KAMUS.push({ key: key, group: group, desc: desc }); }
  k('judul_laporan', 'Identitas', 'Judul laporan (diisi di dialog "Laporan dari template").');
  k('sub_judul', 'Identitas', 'Sub-judul laporan.');
  k('nama_proyek', 'Identitas', 'Nama proyek/kegiatan.');
  k('penyusun', 'Identitas', 'Nama penyusun.');
  k('instansi', 'Identitas', 'Nama instansi/organisasi.');
  k('tanggal', 'Identitas', 'Tanggal laporan dibuat, mis. "29 Desember 2026".');
  k('bulan_tahun', 'Identitas', 'Bulan dan tahun, mis. "Desember 2026".');
  k('tahun', 'Identitas', 'Tahun, mis. "2026".');
  k('versi_eboni', 'Identitas', 'Versi EBONI yang menghitung.');
  k('nama_file_data', 'Identitas', 'Nama file CSV yang dianalisis.');
  k('cakupan', 'Data', 'Cakupan laporan: "seluruh area survei" atau nama lokasi/stratum yang dipilih.');
  k('daftar_lokasi', 'Data', 'Daftar lokasi dalam cakupan, dipisah koma.');
  k('daftar_stratum', 'Data', 'Daftar stratum dalam cakupan, dipisah koma.');
  k('jumlah_lokasi', 'Data', 'Jumlah lokasi.');
  k('jumlah_stratum', 'Data', 'Jumlah stratum.');
  k('jumlah_plot', 'Data', 'Jumlah plot unik.');
  k('jumlah_individu', 'Data', 'Jumlah individu hidup.');
  k('jumlah_individu_mati', 'Data', 'Jumlah individu mati (dikeluarkan dari analisis).');
  k('jumlah_spesies', 'Data', 'Jumlah spesies.');
  k('jumlah_famili', 'Data', 'Jumlah famili.');
  k('bentuk_plot', 'Desain plot', 'Bentuk plot bersarang, mis. "persegi bersarang".');
  k('desain_plot', 'Desain plot', 'Ukuran sub-plot semua tingkat dalam satu kalimat.');
  LEVELS.forEach(function (L) {
    var l = LV[L];
    k('kriteria_' + l, 'Desain plot', 'Kriteria tingkat ' + l + ' (ambang DBH/tinggi yang dipakai).');
    k('plot_' + l, 'Desain plot', 'Ukuran sub-plot tingkat ' + l + ', mis. "10 × 10 m (100 m²)".');
    k('luas_sampel_' + l, 'Desain plot', 'Luas sampel total tingkat ' + l + ' [ha].');
  });
  LEVELS.forEach(function (L) {
    var l = LV[L], g = 'Tingkat ' + l;
    k('S_' + l, g, 'Jumlah spesies tingkat ' + l + '.');
    k('N_' + l, g, 'Jumlah individu tingkat ' + l + '.');
    k('famili_' + l, g, 'Jumlah famili tingkat ' + l + '.');
    k('K_' + l, g, 'Kerapatan total tingkat ' + l + ' [ind/ha].');
    k('H_' + l, g, "Indeks Shannon-Wiener (H') tingkat " + l + '.');
    k('kategori_H_' + l, g, "Kategori H' tingkat " + l + ' (rendah/sedang/tinggi).');
    k('E_' + l, g, 'Indeks kemerataan Pielou (E) tingkat ' + l + '.');
    k('kategori_E_' + l, g, 'Kategori E tingkat ' + l + '.');
    k('Dmg_' + l, g, 'Indeks Margalef (Dmg) tingkat ' + l + '.');
    k('kategori_Dmg_' + l, g, 'Kategori Dmg tingkat ' + l + '.');
    k('inp_' + l + '_maks', g, 'INP maksimum tingkat ' + l + ' (200 atau 300).');
    [1, 2, 3].forEach(function (i) {
      k('inp_' + l + '_sp' + i, g, 'Spesies dengan INP peringkat ' + i + ' tingkat ' + l + ' (miringkan penandanya di Word).');
      k('inp_' + l + '_nilai' + i, g, 'Nilai INP (%) peringkat ' + i + ' tingkat ' + l + '.');
    });
    k('inp_' + l + '_famili1', g, 'Famili spesies INP tertinggi tingkat ' + l + '.');
    k('jumlah_inp_rendah_' + l, g, 'Jumlah spesies ber-INP < 5% tingkat ' + l + '.');
  });
  ['komunitas'].forEach(function (l) {
    k('H_komunitas', 'Komunitas', "H' semua tingkat digabung.");
    k('kategori_H_komunitas', 'Komunitas', "Kategori H' komunitas.");
    k('E_komunitas', 'Komunitas', 'E semua tingkat digabung.');
    k('kategori_E_komunitas', 'Komunitas', 'Kategori E komunitas.');
    k('Dmg_komunitas', 'Komunitas', 'Dmg semua tingkat digabung.');
    k('kategori_Dmg_komunitas', 'Komunitas', 'Kategori Dmg komunitas.');
  });
  ['H', 'E'].forEach(function (x) {
    var nm = x === 'H' ? "H'" : 'E';
    k(x + '_tertinggi_tingkat', 'Perbandingan', 'Tingkat dengan ' + nm + ' tertinggi.');
    k(x + '_tertinggi_nilai', 'Perbandingan', 'Nilai ' + nm + ' tertinggi antar tingkat.');
    k(x + '_terendah_tingkat', 'Perbandingan', 'Tingkat dengan ' + nm + ' terendah.');
    k(x + '_terendah_nilai', 'Perbandingan', 'Nilai ' + nm + ' terendah antar tingkat.');
    k(x + '_kelompok_tertinggi', 'Perbandingan', 'Lokasi/stratum dengan ' + nm + ' komunitas tertinggi.');
    k(x + '_kelompok_tertinggi_nilai', 'Perbandingan', 'Nilai ' + nm + ' komunitas tertinggi antar lokasi/stratum.');
    k(x + '_kelompok_terendah', 'Perbandingan', 'Lokasi/stratum dengan ' + nm + ' komunitas terendah.');
    k(x + '_kelompok_terendah_nilai', 'Perbandingan', 'Nilai ' + nm + ' komunitas terendah antar lokasi/stratum.');
  });
  k('famili_dominan', 'Famili', 'Famili dengan individu terbanyak.');
  k('famili_dominan_individu', 'Famili', 'Jumlah individu famili dominan.');
  k('famili_dominan_spesies', 'Famili', 'Jumlah spesies famili dominan.');
  k('nha_total', 'Struktur tegakan', 'Kerapatan individu ber-DBH (pancang–pohon) [ind/ha], dikoreksi plot bersarang.');
  k('lbds_total', 'Struktur tegakan', 'Luas bidang dasar [m²/ha].');
  k('persen_dbh_kecil', 'Struktur tegakan', 'Persentase N/ha ber-DBH < 20 cm.');
  k('nha_dbh_besar', 'Struktur tegakan', 'N/ha ber-DBH ≥ 40 cm.');
  k('kelas_dbh_dominan', 'Struktur tegakan', 'Kelas DBH dengan N/ha terbesar, mis. "10–20".');
  k('persen_kelas_dominan', 'Struktur tegakan', 'Persentase N/ha kelas DBH dominan.');
  k('pola_struktur', 'Struktur tegakan', 'Pola sebaran: "J terbalik" atau "tidak berpola J terbalik".');
  k('jml_CR', 'Konservasi', 'Jumlah spesies IUCN Kritis (CR).');
  k('jml_EN', 'Konservasi', 'Jumlah spesies IUCN Genting (EN).');
  k('jml_VU', 'Konservasi', 'Jumlah spesies IUCN Rentan (VU).');
  k('jml_NT', 'Konservasi', 'Jumlah spesies IUCN Hampir Terancam (NT).');
  k('jml_terancam', 'Konservasi', 'Jumlah spesies terancam IUCN (CR + EN + VU).');
  k('jml_cites_I', 'Konservasi', 'Jumlah spesies Apendiks I CITES.');
  k('jml_cites_II', 'Konservasi', 'Jumlah spesies Apendiks II CITES.');
  k('jml_cites_III', 'Konservasi', 'Jumlah spesies Apendiks III CITES.');
  k('jml_cites', 'Konservasi', 'Jumlah spesies yang masuk Apendiks CITES mana pun.');
  k('jml_p106', 'Konservasi', 'Jumlah spesies dilindungi P.106/2018.');
  k('jml_rte', 'Konservasi', 'Jumlah spesies berstatus RTE (IUCN CR/EN/VU, CITES, atau P.106).');
  k('jml_status_diketahui', 'Konservasi', 'Jumlah spesies yang status konservasinya tersedia.');
  k('jml_status_belum', 'Konservasi', 'Jumlah spesies yang statusnya belum tersedia (perlu dicek manual).');
  k('sumber_status', 'Konservasi', 'Sumber status konservasi (pustaka / kolom data / belum tersedia).');
  k('daftar_terancam', 'Konservasi', 'Nama spesies terancam IUCN, dipisah koma; "tidak ada" bila kosong.');
  k('daftar_cites', 'Konservasi', 'Nama spesies CITES, dipisah koma; "tidak ada" bila kosong.');
  k('daftar_p106', 'Konservasi', 'Nama spesies dilindungi P.106/2018, dipisah koma; "tidak ada" bila kosong.');

  var NARASI = {
    ringkasan: 'Ringkasan komunitas (jumlah plot, individu, spesies, indeks).',
    temuan: 'Ringkasan temuan spesies dan status konservasi.',
    konservasi: 'Narasi spesies berstatus RTE.',
    famili: 'Famili paling melimpah.',
    shannon: "Tafsiran Shannon-Wiener (H') per tingkat dan komunitas.",
    pielou: 'Tafsiran kemerataan Pielou (E).',
    margalef: 'Tafsiran kekayaan jenis Margalef (Dmg).',
    struktur: 'Tafsiran struktur tegakan (kelas diameter).'
  };
  LEVELS.forEach(function (L) { NARASI['inp_' + LV[L]] = 'Tafsiran INP tingkat ' + LV[L] + ' (3 kalimat).'; });
  var TABEL = {
    ringkasan_eksekutif: 'Ringkasan per tingkat: S, N, K, spesies ber-INP tertinggi, INP, H\', E.',
    jumlah_spesies: 'Jumlah spesies, famili, individu, dan plot terisi per tingkat.',
    temuan: 'Temuan spesies & status konservasi (CR, EN, VU, App I, App II, P.106) per cakupan dan per lokasi/stratum.',
    iucn: 'Daftar spesies berstatus IUCN EX–NT dan tempat ditemukan.',
    cites: 'Daftar spesies Apendiks CITES dan tempat ditemukan.',
    p106: 'Daftar spesies dilindungi P.106/2018 dan tempat ditemukan.',
    shannon: "H' per tingkat untuk cakupan dan tiap lokasi/stratum.",
    pielou: 'E per tingkat untuk cakupan dan tiap lokasi/stratum.',
    margalef: 'Dmg per tingkat untuk cakupan dan tiap lokasi/stratum.',
    struktur: 'Sebaran kelas diameter (N/ha, LBDS).',
    daftar_spesies: 'Daftar lengkap spesies dan jumlah individu per tingkat.',
    desain_plot: 'Ukuran sub-plot dan kriteria tingkat pertumbuhan.'
  };
  LEVELS.forEach(function (L) { TABEL['inp_' + LV[L]] = 'INP tingkat ' + LV[L] + ' (10 teratas; tulis |20 atau |semua untuk mengubah).'; });
  var GRAFIK = {
    shannon: "Batang H' per tingkat (cakupan dan tiap lokasi/stratum), garis batas kategori 1 dan 3.",
    pielou: 'Batang E per tingkat, garis batas kategori 0,3 dan 0,6.',
    struktur: 'Sebaran kelas diameter (N/ha).',
    famili: '10 famili dengan individu terbanyak.',
    iucn: 'Jumlah spesies per kategori IUCN (warna resmi IUCN).'
  };
  LEVELS.forEach(function (L) { GRAFIK['inp_' + LV[L]] = 'Batang bertumpuk KR/FR/DR 10 spesies ber-INP tertinggi tingkat ' + LV[L] + '.'; });

  // ======================================================================
  // 2. NILAI
  // ======================================================================
  function scopeLabel(R, opts) {
    if (opts && opts.scopeName) return opts.scopeName;
    var n = R.results[0].group.name;
    return n === 'Semua Data' ? 'seluruh area survei' : n;
  }
  function cmpGroups(R) { return R.results.slice(1); }
  function groupLabel(R, g, opts) {
    if (g.group.dim === 'all') { var sl = scopeLabel(R, opts); return sl.charAt(0).toUpperCase() + sl.slice(1); }
    var both = R.results.some(function (x) { return x.group.dim === 'lokasi'; }) && R.results.some(function (x) { return x.group.dim === 'stratum'; });
    return (both ? (g.group.dim === 'lokasi' ? 'Lokasi ' : 'Stratum ') : '') + g.group.name;
  }
  function joinId(a) {
    if (a.length <= 1) return a.join('');
    return a.slice(0, -1).join(', ') + (a.length > 2 ? ', dan ' : ' dan ') + a[a.length - 1];
  }
  function famCount(l) { return E.uniq(l.rows.map(function (x) { return x.family || '(Tanpa famili)'; })).length; }
  function isRJ(g) { return g.diamTot.n > 0 && g.diam.every(function (b, i) { return i === 0 || b.nha <= g.diam[i - 1].nha + 1e-9; }); }

  function values(R, opts) {
    opts = opts || {};
    var meta = opts.meta || {}, g = R.results[0], P = R.params, o = g.overall, v = {};
    var now = opts.date ? new Date(opts.date) : new Date();
    v.judul_laporan = meta.judul_laporan || 'Laporan Analisis Vegetasi';
    v.sub_judul = meta.sub_judul || '';
    v.nama_proyek = meta.nama_proyek || '';
    v.penyusun = meta.penyusun || '';
    v.instansi = meta.instansi || '';
    v.tanggal = now.toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });
    v.bulan_tahun = now.toLocaleDateString('id-ID', { month: 'long', year: 'numeric' });
    v.tahun = String(now.getFullYear());
    v.versi_eboni = opts.version || '';
    v.nama_file_data = opts.fileName || '';
    v.cakupan = scopeLabel(R, opts);
    v.daftar_lokasi = joinId(R.lokasiList); v.daftar_stratum = joinId(R.stratumList);
    v.jumlah_lokasi = R.lokasiList.length; v.jumlah_stratum = R.stratumList.length;
    v.jumlah_plot = g.nPlot; v.jumlah_individu = o.N.toLocaleString('id-ID'); v.jumlah_individu_mati = R.totals.dead;
    v.jumlah_spesies = o.S; v.jumlah_famili = o.families;
    var SH = E.PLOT_SHAPES[P.plotShape];
    v.bentuk_plot = SH.name;
    v.desain_plot = LEVELS.map(function (L) { return lc(L) + ' ' + E.plotDesc(P, L, 0); }).join('; ');
    LEVELS.forEach(function (L) {
      var l = g.levels[L], s = LV[L], r = l.rows || [];
      v['kriteria_' + s] = E.levelCriteria(P, L, true);
      v['plot_' + s] = E.plotDesc(P, L, 0);
      v['luas_sampel_' + s] = f(l.area, 4);
      v['S_' + s] = l.S; v['N_' + s] = l.N; v['famili_' + s] = l.S ? famCount(l) : 0;
      v['K_' + s] = l.S ? f(l.Ktot, 1) : '0';
      v['H_' + s] = l.S ? f(l.H) : '–'; v['kategori_H_' + s] = l.S ? lc(l.Hcat) : '–';
      v['E_' + s] = l.S ? f(l.E) : '–'; v['kategori_E_' + s] = l.S ? lc(l.Ecat) : '–';
      v['Dmg_' + s] = l.S ? f(l.Dmg) : '–'; v['kategori_Dmg_' + s] = l.S ? lc(l.Dmgcat) : '–';
      v['inp_' + s + '_maks'] = l.maxINPpossible;
      [0, 1, 2].forEach(function (i) {
        v['inp_' + s + '_sp' + (i + 1)] = r[i] ? r[i].name : '–';
        v['inp_' + s + '_nilai' + (i + 1)] = r[i] ? f(r[i].INP) : '–';
      });
      v['inp_' + s + '_famili1'] = r[0] ? (r[0].family || '–') : '–';
      v['jumlah_inp_rendah_' + s] = l.lowINP || 0;
    });
    v.H_komunitas = f(o.H); v.kategori_H_komunitas = lc(o.Hcat);
    v.E_komunitas = f(o.E); v.kategori_E_komunitas = lc(o.Ecat);
    v.Dmg_komunitas = f(o.Dmg); v.kategori_Dmg_komunitas = lc(o.Dmgcat);
    var pr = LEVELS.filter(function (L) { return g.levels[L].S > 0; });
    ['H', 'E'].forEach(function (x) {
      var s = pr.slice().sort(function (a, b) { return g.levels[b][x] - g.levels[a][x]; });
      v[x + '_tertinggi_tingkat'] = s.length ? lc(s[0]) : '–'; v[x + '_tertinggi_nilai'] = s.length ? f(g.levels[s[0]][x]) : '–';
      v[x + '_terendah_tingkat'] = s.length ? lc(s[s.length - 1]) : '–'; v[x + '_terendah_nilai'] = s.length ? f(g.levels[s[s.length - 1]][x]) : '–';
      var cg = cmpGroups(R).filter(function (c) { return c.overall.S > 0; }).sort(function (a, b) { return b.overall[x] - a.overall[x]; });
      if (!cg.length) cg = [g];
      var lb = function (c) { return c === g ? v.cakupan : groupLabel(R, c, opts); };
      v[x + '_kelompok_tertinggi'] = lb(cg[0]); v[x + '_kelompok_tertinggi_nilai'] = f(cg[0].overall[x]);
      v[x + '_kelompok_terendah'] = lb(cg[cg.length - 1]); v[x + '_kelompok_terendah_nilai'] = f(cg[cg.length - 1].overall[x]);
    });
    var fm = g.families[0];
    v.famili_dominan = fm ? fm.family : '–'; v.famili_dominan_individu = fm ? fm.ni : 0; v.famili_dominan_spesies = fm ? fm.S : 0;
    var t = g.diamTot, d = g.diam;
    v.nha_total = f(t.nha, 0); v.lbds_total = f(t.ba, 2);
    v.persen_dbh_kecil = t.nha ? f((d[0].nha + d[1].nha) / t.nha * 100, 1) : '0';
    v.nha_dbh_besar = f(d[4].nha + d[5].nha, 1);
    var dm = d.slice().sort(function (a, b) { return b.nha - a.nha; })[0];
    v.kelas_dbh_dominan = t.n ? dm.label : '–'; v.persen_kelas_dominan = t.nha ? f(dm.nha / t.nha * 100, 1) : '0';
    v.pola_struktur = !t.n ? 'tidak dapat ditentukan' : (isRJ(g) ? 'J terbalik' : 'tidak berpola J terbalik');
    // Konservasi (cakupan = seluruh R)
    var L_ = R.speciesList, cnt = function (fn) { return L_.filter(fn).length; };
    ['CR', 'EN', 'VU', 'NT'].forEach(function (c) { v['jml_' + c] = cnt(function (s) { return s.iucn === c; }); });
    v.jml_terancam = v.jml_CR + v.jml_EN + v.jml_VU;
    ['I', 'II', 'III'].forEach(function (a) { v['jml_cites_' + a] = cnt(function (s) { return s.citesApp === a; }); });
    v.jml_cites = cnt(function (s) { return !!s.citesApp; });
    v.jml_p106 = cnt(function (s) { return s.p106 === 'P'; });
    v.jml_rte = cnt(function (s) { return s.rte; });
    v.jml_status_diketahui = cnt(function (s) { return s.inLibrary; });
    v.jml_status_belum = L_.length - v.jml_status_diketahui;
    v.sumber_status = statusSource(R);
    var names = function (fn) { var a = L_.filter(fn).map(function (s) { return s.name; }); return a.length ? joinId(a) : 'tidak ada'; };
    v.daftar_terancam = names(function (s) { return ['CR', 'EN', 'VU'].indexOf(s.iucn) >= 0; });
    v.daftar_cites = names(function (s) { return !!s.citesApp; });
    v.daftar_p106 = names(function (s) { return s.p106 === 'P'; });
    Object.keys(v).forEach(function (key) { v[key] = v[key] == null ? '' : String(v[key]); });
    return v;
  }
  function statusSource(R) {
    var si = R.statusInfo || { known: 0, fromData: 0, fromLib: 0 }, S = R.speciesList.length;
    if (!si.known) return 'belum tersedia (tidak ada pustaka status maupun kolom status di data)';
    var p = [];
    if (si.fromLib) p.push('pustaka status konservasi (' + si.fromLib + ' spesies)');
    if (si.fromData) p.push('kolom status pada data lapangan (' + si.fromData + ' spesies)');
    return p.join(' dan ') + (S - si.known ? '; ' + (S - si.known) + ' spesies belum memiliki status' : '');
  }
  function narrative(R, key) {
    var g = R.results[0], m;
    if (key === 'ringkasan') return N.summary(g);
    if (key === 'temuan') return N.esc(N.findingsText(E.findings(R, null, null), 'id'));
    if (key === 'konservasi') return N.conservation(R, null, null);
    if (key === 'famili') return N.families(g);
    if (key === 'shannon') return N.shannon(g);
    if (key === 'pielou') return N.pielou(g);
    if (key === 'margalef') return N.margalef(g);
    if (key === 'struktur') return N.structure(g);
    if ((m = /^inp_(semai|pancang|tiang|pohon)$/.exec(key))) return N.inp(g, m[1].charAt(0).toUpperCase() + m[1].slice(1));
    return null;
  }

  // ======================================================================
  // 3. TABEL (model kolom/baris -> OOXML)
  // ======================================================================
  // kolom: {h, w(bobot), a:'l'|'c'|'r', i(miring)} ; sel: nilai | {t, b, i, fill, color, span, a}
  function tables(R, name, arg, opts) {
    var g = R.results[0], P = R.params, statusNA = !(R.statusInfo && R.statusInfo.known);
    var TOT = { b: true, fill: 'EAF4EE' }, m;
    var lvRow = function (cells, o) { return { cells: cells, opt: o }; };
    var where = function (s) {
      var st = R.stratumList.filter(function (x) { return s.byStratum[x]; }), lk = R.lokasiList.filter(function (x) { return s.byLokasi[x]; });
      return (R.lokasiList.length > 1 ? 'Lokasi: ' + lk.join(', ') + '; stratum: ' : '') + st.join(', ');
    };
    var one = function (cols, text) { return { cols: cols, rows: [lvRow([{ t: text, span: cols.length, a: 'c', i: false }])] }; };
    if (name === 'ringkasan_eksekutif') {
      var cols = [{ h: 'Tingkat', w: .95 }, { h: 'S', w: .45, a: 'c' }, { h: 'N', w: .6, a: 'c' }, { h: 'K (ind/ha)', w: .95, a: 'r' }, { h: 'Spesies INP tertinggi', w: 2.05, i: true }, { h: 'INP (%)', w: 1.1, a: 'r' }, { h: "H'", w: .6, a: 'r' }, { h: 'E', w: .6, a: 'r' }];
      var rows = LEVELS.map(function (L) {
        var l = g.levels[L];
        return l.S ? [L, l.S, l.N, f(l.Ktot, 1), l.dominant, f(l.maxINP) + ' / ' + l.maxINPpossible, f(l.H), f(l.E)] : [L, 0, 0, '–', { t: '–', i: false }, '–', '–', '–'];
      });
      rows.push(lvRow(['Komunitas', g.overall.S, g.overall.N, '', { t: '', i: false }, '', f(g.overall.H), f(g.overall.E)], TOT));
      return { cols: cols, rows: rows, note: 'S = jumlah spesies; N = jumlah individu hidup; K = kerapatan; INP ditulis "nilai / maksimum"; H\' = Shannon-Wiener; E = Pielou. Baris "Komunitas" menggabungkan semua tingkat.' };
    }
    if (name === 'jumlah_spesies') {
      return { cols: [{ h: 'Tingkat', w: 1.2 }, { h: 'Jumlah spesies', w: 1, a: 'c' }, { h: 'Jumlah famili', w: 1, a: 'c' }, { h: 'Jumlah individu', w: 1, a: 'c' }, { h: 'Plot terisi', w: 1, a: 'c' }, { h: 'Kerapatan (ind/ha)', w: 1.1, a: 'r' }],
        rows: LEVELS.map(function (L) { var l = g.levels[L]; return [L, l.S, l.S ? famCount(l) : 0, l.N, l.filledPlots + ' / ' + g.nPlot, l.S ? f(l.Ktot, 1) : '0']; })
          .concat([lvRow(['Komunitas', g.overall.S, g.overall.families, g.overall.N, g.nPlot + ' plot', ''], TOT)]),
        note: 'Plot terisi = plot yang memuat minimal satu individu tingkat tersebut. Satu spesies bisa tercatat di beberapa tingkat, sehingga jumlah spesies komunitas lebih kecil dari penjumlahan per tingkat.' };
    }
    if (name === 'temuan') {
      var gs = [g].concat(cmpGroups(R));
      var cols2 = [{ h: 'Cakupan', w: 2 }, { h: 'Jumlah spesies', w: 1, a: 'c' }, { h: 'CR', w: .6, a: 'c' }, { h: 'EN', w: .6, a: 'c' }, { h: 'VU', w: .6, a: 'c' }, { h: 'App. I', w: .7, a: 'c' }, { h: 'App. II', w: .7, a: 'c' }, { h: 'P.106/2018', w: 1, a: 'c' }];
      return { cols: cols2, rows: gs.map(function (x, i) {
        var F = E.findings(R, x.group.field, x.group.criteria), z = function (n) { return statusNA ? '–' : n; };
        var c = [groupLabel(R, x, opts), F.total, z(F.CR), z(F.EN), z(F.VU), z(F.AppI), z(F.AppII), z(F.P106)];
        return i === 0 ? lvRow(c, { b: true }) : c;
      }), note: statusNA ? 'Status konservasi belum tersedia: unggah pustaka status konservasi (CSV) di EBONI atau tambahkan kolom iucn, cites, dan p106 pada data.' : 'CR = Kritis; EN = Genting; VU = Rentan (IUCN Red List); App. = Apendiks CITES; P.106/2018 = dilindungi menurut Permen LHK P.106/2018. Sumber status: ' + statusSource(R) + '.' };
    }
    if (name === 'iucn' || name === 'cites' || name === 'p106') {
      var spec = {
        iucn: { h: 'Kategori IUCN', sel: function (s) { return ['EX', 'EW', 'CR', 'EN', 'VU', 'NT'].indexOf(s.iucn) >= 0; }, cell: function (s) { var c = N.IUCN[s.iucn]; return { t: s.iucn, b: true, a: 'c', fill: c.bg.slice(1), color: c.fg.slice(1) }; }, none: 'Tidak ada spesies berstatus terancam atau hampir terancam (IUCN EX–NT)' },
        cites: { h: 'Apendiks CITES', sel: function (s) { return !!s.citesApp; }, cell: function (s) { return { t: 'Apendiks ' + s.citesApp, a: 'c' }; }, none: 'Tidak ada spesies yang masuk Apendiks CITES' },
        p106: { h: 'P.106/2018', sel: function (s) { return s.p106 === 'P'; }, cell: function () { return { t: 'Dilindungi', a: 'c' }; }, none: 'Tidak ada spesies yang dilindungi menurut P.106/2018' }
      }[name];
      var cols3 = [{ h: 'No', w: .4, a: 'c' }, { h: 'Nama ilmiah', w: 1.8, i: true }, { h: 'Famili', w: 1.5 }, { h: 'Nama lokal', w: 1.15 }, { h: spec.h, w: name === 'iucn' ? .8 : 1, a: 'c' }, { h: 'Ind.', w: .5, a: 'r' }, { h: 'Ditemukan di', w: 2.35 }];
      if (statusNA) return Object.assign(one(cols3, 'Status belum tersedia: tidak ada pustaka status konservasi maupun kolom ' + name + ' pada data'), { sz: 16, note: 'Unggah pustaka status (CSV) di EBONI atau tambahkan kolom status pada data, lalu buat ulang laporan.' });
      var list = R.speciesList.filter(spec.sel);
      if (name === 'iucn') list.sort(function (a, b) { return N.IUCN_ORDER.indexOf(a.iucn) - N.IUCN_ORDER.indexOf(b.iucn) || a.name.localeCompare(b.name); });
      if (!list.length) return Object.assign(one(cols3, spec.none + ' di ' + scopeLabel(R, opts)), { sz: 16, note: 'Sumber status: ' + statusSource(R) + '.' });
      return { cols: cols3, sz: 16, rows: list.map(function (s, i) { return [i + 1, s.name, s.family || '–', s.nama_lokal || '–', spec.cell(s), s.ni, where(s)]; }),
        note: (name === 'iucn' ? 'EX = Punah; EW = Punah di Alam; CR = Kritis; EN = Genting; VU = Rentan; NT = Hampir Terancam (IUCN Red List v3.1, warna resmi IUCN). ' : '') + 'Ind. = jumlah individu. Sumber status: ' + statusSource(R) + '. Periksa ulang status terbaru sebelum laporan final.' };
    }
    if ((m = /^inp_(semai|pancang|tiang|pohon)$/.exec(name))) {
      var L = m[1].charAt(0).toUpperCase() + m[1].slice(1), l = g.levels[L];
      var c4 = l.useDR
        ? [{ h: 'No', w: .4, a: 'c' }, { h: 'Nama ilmiah', w: 1.9, i: true }, { h: 'Famili', w: 1.55 }, { h: 'ni', w: .45, a: 'r' }, { h: 'K (ind/ha)', w: .75, a: 'r' }, { h: 'KR (%)', w: .72, a: 'r' }, { h: 'F', w: .6, a: 'r' }, { h: 'FR (%)', w: .72, a: 'r' }, { h: 'D (m²/ha)', w: .78, a: 'r' }, { h: 'DR (%)', w: .72, a: 'r' }, { h: 'INP (%)', w: .78, a: 'r' }]
        : [{ h: 'No', w: .45, a: 'c' }, { h: 'Nama ilmiah', w: 2.0, i: true }, { h: 'Famili', w: 1.55 }, { h: 'ni', w: .45, a: 'r' }, { h: 'K (ind/ha)', w: .85, a: 'r' }, { h: 'KR (%)', w: .75, a: 'r' }, { h: 'F', w: .7, a: 'r' }, { h: 'FR (%)', w: .75, a: 'r' }, { h: 'INP (%)', w: .8, a: 'r' }];
      if (!l.S) return one(c4, 'Tidak ada individu hidup tingkat ' + lc(L) + ' di ' + scopeLabel(R, opts));
      var topN = /^(semua|all)$/i.test(arg) ? 0 : (/^\d+$/.test(arg) ? parseInt(arg, 10) : (opts.topN != null ? +opts.topN : 10));
      var top = topN > 0 ? l.rows.slice(0, topN) : l.rows;
      var rr = top.map(function (x, i) {
        var r = [i + 1, x.name, x.family || '–', x.ni, f(x.K, 1), f(x.KR), f(x.F), f(x.FR)];
        if (l.useDR) r.push(f(x.D, 3), f(x.DR));
        r.push({ t: f(x.INP), b: i < 3 });
        return r;
      });
      if (top.length < l.rows.length) {
        var rest = l.rows.slice(top.length), sum = function (k2) { return rest.reduce(function (a, x) { return a + x[k2]; }, 0); };
        var r2 = ['', { t: rest.length + ' spesies lainnya', i: false }, '', sum('ni'), f(sum('K'), 1), f(sum('KR')), f(sum('F')), f(sum('FR'))];
        if (l.useDR) r2.push(f(sum('D'), 3), f(sum('DR')));
        r2.push(f(sum('INP')));
        rr.push(lvRow(r2, { fill: 'F3F3F3' }));
      }
      var t2 = ['', { t: 'Total', i: false }, l.S + ' spesies', l.N, f(l.Ktot, 1), f(100), f(l.Ftot), f(100)];
      if (l.useDR) t2.push(f(l.Dtot, 3), f(100));
      t2.push(f(l.maxINPpossible));
      rr.push(lvRow(t2, TOT));
      return { cols: c4, rows: rr, sz: l.useDR ? 16 : null, note: 'ni = jumlah individu; K = kerapatan; KR = kerapatan relatif; F = frekuensi; FR = frekuensi relatif' + (l.useDR ? '; D = dominansi; DR = dominansi relatif; INP = KR + FR + DR (maks. 300%).' : '; INP = KR + FR (maks. 200%).') + ' Luas sampel ' + f(l.area, 4) + ' ha (' + g.nPlot + ' plot, sub-plot ' + E.plotDesc(P, L, 0) + ').' };
    }
    if (name === 'shannon' || name === 'pielou' || name === 'margalef') {
      var key = { shannon: ['H', 'Hcat'], pielou: ['E', 'Ecat'], margalef: ['Dmg', 'Dmgcat'] }[name];
      var gs2 = [g].concat(cmpGroups(R));
      var c5 = [{ h: 'Cakupan', w: 2.1 }].concat(LEVELS.map(function (L) { return { h: L, w: .8, a: 'r' }; })).concat([{ h: 'Komunitas', w: .95, a: 'r' }, { h: 'Kategori komunitas', w: 1.35 }]);
      return { cols: c5, rows: gs2.map(function (x, i) {
        var c = [groupLabel(R, x, opts)].concat(LEVELS.map(function (L) { return x.levels[L].S ? f(x.levels[L][key[0]]) : '–'; })).concat([{ t: f(x.overall[key[0]]), b: true }, x.overall[key[1]]]);
        return i === 0 ? lvRow(c, { b: true }) : c;
      }), note: { shannon: "H' = −Σ pᵢ ln pᵢ. Kategori: rendah < 1; sedang 1–3; tinggi > 3 (Magurran 2004).", pielou: "E = H' / ln S. Kategori: rendah ≤ 0,3 (tertekan); sedang 0,3–0,6 (labil); tinggi > 0,6 (stabil).", margalef: 'Dmg = (S − 1) / ln N. Kategori: rendah < 2,5; sedang 2,5–4; tinggi > 4.' }[name] + ' "–" = tidak ada individu pada tingkat tersebut.' };
    }
    if (name === 'struktur') {
      var tot = g.diamTot, sumL = function (L) { return g.diam.reduce(function (a, d) { return a + d.nByLevel[L]; }, 0); };
      return { cols: [{ h: 'Kelas DBH (cm)', w: 1.2 }, { h: 'n pancang', w: 1, a: 'r' }, { h: 'n tiang', w: 1, a: 'r' }, { h: 'n pohon', w: 1, a: 'r' }, { h: 'N/ha', w: 1, a: 'r' }, { h: 'LBDS (m²/ha)', w: 1.1, a: 'r' }, { h: '% N/ha', w: .9, a: 'r' }],
        rows: g.diam.map(function (d) { return [d.label, d.nByLevel.Pancang, d.nByLevel.Tiang, d.nByLevel.Pohon, f(d.nha, 1), f(d.ba, 3), f(tot.nha ? d.nha / tot.nha * 100 : 0, 1)]; })
          .concat([lvRow(['Total', sumL('Pancang'), sumL('Tiang'), sumL('Pohon'), f(tot.nha, 1), f(tot.ba, 3), f(100, 1)], TOT)]),
        note: 'n = individu hidup ber-DBH; N/ha = Σ (n per tingkat ÷ luas sampel tingkat); LBDS = luas bidang dasar. Semai tidak dimasukkan.' };
    }
    if (name === 'daftar_spesies') {
      var iu = function (s) { var c = N.IUCN[s.iucn]; return c ? { t: s.iucn, b: true, a: 'c', fill: c.bg.slice(1), color: c.fg.slice(1) } : { t: s.inLibrary ? '–' : '?', a: 'c' }; };
      return { cols: [{ h: 'No', w: .5, a: 'c' }, { h: 'Nama ilmiah', w: 2.3, i: true }, { h: 'Famili', w: 1.6 }, { h: 'Nama lokal', w: 1.3 }, { h: 'IUCN', w: .6, a: 'c' }, { h: 'Semai', w: .65, a: 'r' }, { h: 'Pancang', w: .75, a: 'r' }, { h: 'Tiang', w: .6, a: 'r' }, { h: 'Pohon', w: .65, a: 'r' }, { h: 'Total', w: .65, a: 'r' }],
        rows: R.speciesList.map(function (s, i) { return [i + 1, s.name, s.family || '–', s.nama_lokal || '–', iu(s), s.byLevel.Semai || '', s.byLevel.Pancang || '', s.byLevel.Tiang || '', s.byLevel.Pohon || '', { t: s.ni, b: true }]; }),
        note: '? = status belum tersedia (perlu dicek manual).' };
    }
    if (name === 'desain_plot') {
      var SH = E.PLOT_SHAPES[P.plotShape];
      return { cols: [{ h: 'Tingkat', w: .9 }, { h: 'Kriteria', w: 3.4 }, { h: SH.sizeLabel + ' (' + SH.unit + ')', w: 1, a: 'r' }, { h: 'Luas sub-plot (m²)', w: 1.1, a: 'r' }, { h: 'Rumus INP', w: 1.1 }],
        rows: LEVELS.map(function (L) { return [L, E.levelCriteria(P, L), f(P.plotSize[L]), f(E.plotArea(P, L), 1), E.LEVEL_USES_DR[L] ? 'KR + FR + DR' : 'KR + FR']; }) };
    }
    return null;
  }

  // ======================================================================
  // 4. GRAFIK (SVG; dirender ke PNG oleh pemanggil)
  // ======================================================================
  function chartSvgs(R, keys, C, opts) {
    var g = R.results[0], out = {}, m;
    keys.forEach(function (key) {
      var svg = null;
      if ((m = /^inp_(semai|pancang|tiang|pohon)$/.exec(key))) {
        var l = g.levels[m[1].charAt(0).toUpperCase() + m[1].slice(1)];
        if (l.S) svg = C.inpBars(l.rows, l.useDR, { width: 760 });
      } else if (key === 'shannon' || key === 'pielou' || key === 'margalef') {
        var k2 = { shannon: 'H', pielou: 'E', margalef: 'Dmg' }[key];
        var thr = { H: [{ v: 1, label: 'batas rendah 1,0' }, { v: 3, label: 'batas tinggi 3,0' }], E: [{ v: 0.3, label: '0,30' }, { v: 0.6, label: '0,60' }], Dmg: [{ v: 2.5, label: 'batas rendah 2,5' }, { v: 4, label: 'batas tinggi 4,0' }] }[k2];
        var gs = cmpGroups(R).length ? cmpGroups(R) : [g];
        if (gs.length > 8) gs = gs.slice(0, 8);
        var cats = LEVELS.concat(['Komunitas']);
        svg = C.groupedBars(cats, gs.map(function (x, i) {
          return { name: groupLabel(R, x, opts), color: C.SERIES[i % 8], values: LEVELS.map(function (L) { return x.levels[L].S ? x.levels[L][k2] : null; }).concat([x.overall[k2]]) };
        }), { width: 640, height: 320, label: k2 === 'H' ? "H'" : k2, thresholds: thr, minMax: k2 === 'E' ? 1 : undefined });
      } else if (key === 'struktur') {
        if (g.diamTot.n) svg = C.vbar(g.diam.map(function (d) { return { label: d.label, v: d.nha }; }), { xLabel: 'Kelas DBH [cm]', unit: 'cm', valueUnit: 'ind/ha', width: 560, left: 52, dec: 1 });
      } else if (key === 'famili') {
        if (g.families.length) svg = C.hbar(g.families.slice(0, 10).map(function (x) { return { label: x.family, v: x.ni }; }), { width: 560, unit: 'individu' });
      } else if (key === 'iucn') {
        var known = R.speciesList.filter(function (s) { return N.IUCN[s.iucn]; });
        if (known.length) {
          var items = N.IUCN_ORDER.map(function (c) { return { label: c, v: known.filter(function (s) { return s.iucn === c; }).length, color: N.IUCN[c].bg, stroke: c === 'NE' ? '#777777' : null }; }).filter(function (x) { return x.v > 0; });
          var unk = R.speciesList.length - known.length;
          if (unk) items.push({ label: 'Belum ada', v: unk, color: '#BDBDBD' });
          svg = C.vbar(items, { xLabel: 'Kategori IUCN Red List', valueUnit: 'spesies', width: 520 });
        }
      }
      if (svg) out[key] = svg;
    });
    return out;
  }

  // ======================================================================
  // 5. OOXML
  // ======================================================================
  function xesc(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  function xdec(s) {
    return String(s).replace(/&#x([0-9a-fA-F]+);/g, function (_, h) { return String.fromCharCode(parseInt(h, 16)); }).replace(/&#(\d+);/g, function (_, d) { return String.fromCharCode(+d); })
      .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
  }
  // rPr dengan b/i disisipkan pada urutan skema yang benar (setelah rStyle/rFonts/b/bCs)
  function rPrWith(inner, b, i) {
    inner = String(inner || '').replace(/<w:i\/>|<w:i [^>]*\/>|<w:iCs\/>|<w:iCs [^>]*\/>/g, '');
    if (b) inner = inner.replace(/<w:b\/>|<w:b [^>]*\/>|<w:bCs\/>|<w:bCs [^>]*\/>/g, '');
    var m = /^((?:<w:rStyle[^>]*\/>|<w:rFonts[^>]*\/>|<w:b\/>|<w:b [^>]*\/>|<w:bCs\/>|<w:bCs [^>]*\/>)*)/.exec(inner);
    var head = m[1], tail = inner.slice(head.length), rf = /^((?:<w:rStyle[^>]*\/>|<w:rFonts[^>]*\/>)*)/.exec(head)[1];
    if (b) head = rf + '<w:b/><w:bCs/>' + head.slice(rf.length);
    return '<w:rPr>' + head + (i ? '<w:i/><w:iCs/>' : '') + tail + '</w:rPr>';
  }
  function run(text, o) {
    o = o || {};
    var rp = '';
    if (o.b) rp += '<w:b/><w:bCs/>';
    if (o.i) rp += '<w:i/><w:iCs/>';
    if (o.color) rp += '<w:color w:val="' + o.color + '"/>';
    if (o.sz) rp += '<w:sz w:val="' + o.sz + '"/><w:szCs w:val="' + o.sz + '"/>';
    return '<w:r>' + (rp ? '<w:rPr>' + rp + '</w:rPr>' : '') + '<w:t xml:space="preserve">' + xesc(text) + '</w:t></w:r>';
  }
  // HTML sederhana (<i>, <b>) dari narrative.js -> runs dengan rPr dasar
  function htmlRuns(html, baseRPr) {
    var out = '', it = 0, bd = 0, re = /<(\/?)(i|em|b|strong)\b[^>]*>|<\/?[a-zA-Z][^>]*>|[^<]+|</g, m;
    while ((m = re.exec(String(html)))) {
      if (m[2]) { var d = m[1] ? -1 : 1; if (/^(i|em)$/.test(m[2])) it += d; else bd += d; continue; }
      if (m[0].charAt(0) === '<' && m[0].length > 1) continue;
      out += '<w:r>' + rPrWith(baseRPr, bd > 0, it > 0) + '<w:t xml:space="preserve">' + xesc(xdec(m[0])) + '</w:t></w:r>';
    }
    return out;
  }
  var BRD = '<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>';
  var CELL_P = '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/>';
  var AL = { l: 'left', c: 'center', r: 'right' };
  // dev-05 rev: lebar kolom mengikuti isi. Kolom angka/rata tengah (a: 'r'/'c') diberi ruang agar angkanya tidak
  // terlipat; kolom teks minimal selebar kata terpanjangnya bila muat, sisa ruang dibagi menurut bobot c.w.
  // Bila tidak muat, ukuran huruf tabel turun per setengah poin sampai 7 pt. fm = metrik huruf dokumen (lihat fontMetrics).
  function longestWord(t) { return String(t == null ? '' : t).split(/\s+/).reduce(function (a, w) { return Math.max(a, w.length); }, 0); }
  function fitColumns(T, W, sz, fm) {
    var cw = fm.cw, hcw = fm.hcw, n = T.cols.length, maxLen = [], word = [];
    T.cols.forEach(function (c, i) { maxLen[i] = 0; word[i] = 0; });
    T.rows.forEach(function (r) {
      var vals = (r && r.cells) ? r.cells : r, ci = 0;
      vals.forEach(function (v) {
        var span = (v && typeof v === 'object' && v.span) || 1, t = (v && typeof v === 'object') ? v.t : v;
        t = t == null ? '' : String(t);
        if (span === 1 && ci < n) { maxLen[ci] = Math.max(maxLen[ci], t.length); word[ci] = Math.max(word[ci], longestWord(t)); }
        ci += span;
      });
    });
    function attempt(s) {
      var mar = (s < 18 ? 100 : 140) + 40, k = cw * s * 10, fixed = 0, pref = [], prefT = 0, wsF = [];
      T.cols.forEach(function (c, i) {
        var hw = Math.ceil(longestWord(c.h) * hcw * s * 10) + mar;
        if (c.a === 'r' || c.a === 'c') { wsF[i] = Math.max(hw, Math.ceil(maxLen[i] * k) + mar); fixed += wsF[i]; }
        else { wsF[i] = null; pref[i] = Math.max(hw, Math.ceil(word[i] * k) + mar); prefT += pref[i]; }
      });
      return { s: s, fixed: fixed, pref: pref, prefT: prefT, wsF: wsF };
    }
    var a = null, minS = Math.min(sz, 14);
    for (var s = sz; s >= minS; s--) { a = attempt(s); if (a.fixed + a.prefT <= W) break; }
    if (a.fixed > W * 0.85) return null; // tidak wajar: pakai bobot bawaan
    var rest = W - a.fixed, totW = 0;
    T.cols.forEach(function (c, i) { if (a.wsF[i] == null) totW += (c.w || 1); });
    var ws = T.cols.map(function (c, i) {
      if (a.wsF[i] != null) return totW ? a.wsF[i] : Math.floor(a.wsF[i] * W / a.fixed);
      return a.prefT <= rest ? a.pref[i] + Math.floor((rest - a.prefT) * (c.w || 1) / totW) : Math.floor(rest * a.pref[i] / a.prefT);
    });
    ws[ws.length - 1] += W - ws.reduce(function (x, y) { return x + y; }, 0);
    return { ws: ws, sz: a.s };
  }
  function tableXml(T, W, sz, fm) {
    sz = T.sz || sz || 18;
    var fit = fm ? fitColumns(T, W, sz, fm) : null, ws;
    if (fit) { ws = fit.ws; sz = fit.sz; } else {
      var tot = T.cols.reduce(function (a, c) { return a + (c.w || 1); }, 0);
      ws = T.cols.map(function (c) { return Math.floor(W * (c.w || 1) / tot); });
      ws[ws.length - 1] += W - ws.reduce(function (a, b) { return a + b; }, 0);
    }
    function cell(v, ci, head, ro, kn) {
      var c = (v && typeof v === 'object') ? v : { t: v }, span = c.span || 1, w = 0;
      for (var j = ci; j < ci + span && j < ws.length; j++) w += ws[j];
      var fill = head ? '000000' : (c.fill || (ro && ro.fill) || null);
      var col = T.cols[ci] || {}, txt = c.t == null ? '' : String(c.t);
      var ital = c.i != null ? c.i : !!(col.i && !head && txt && !/^Indet\./.test(txt));
      var al = AL[(head ? (col.a === 'r' ? 'c' : col.a) : (c.a || col.a)) || 'l'];
      return '<w:tc><w:tcPr><w:tcW w:w="' + w + '" w:type="dxa"/>' + (span > 1 ? '<w:gridSpan w:val="' + span + '"/>' : '') +
        (fill ? '<w:shd w:val="clear" w:color="auto" w:fill="' + fill + '"/>' : '') + '<w:vAlign w:val="center"/></w:tcPr>' +
        '<w:p><w:pPr>' + (kn ? '<w:keepNext/>' : '') + CELL_P + '<w:jc w:val="' + al + '"/></w:pPr>' +
        run(txt, { b: head || c.b || (ro && ro.b), i: ital, color: head ? 'FFFFFF' : (c.color || null), sz: sz }) + '</w:p></w:tc>';
    }
    var x = '<w:tbl><w:tblPr><w:tblW w:w="' + W + '" w:type="dxa"/><w:jc w:val="center"/><w:tblBorders>' + BRD + '</w:tblBorders><w:tblLayout w:type="fixed"/>' +
      '<w:tblCellMar><w:top w:w="28" w:type="dxa"/><w:left w:w="' + (sz < 18 ? 50 : 70) + '" w:type="dxa"/><w:bottom w:w="28" w:type="dxa"/><w:right w:w="' + (sz < 18 ? 50 : 70) + '" w:type="dxa"/></w:tblCellMar>' +
      '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr><w:tblGrid>' +
      ws.map(function (w) { return '<w:gridCol w:w="' + w + '"/>'; }).join('') + '</w:tblGrid>';
    x += '<w:tr><w:trPr><w:cantSplit/><w:tblHeader/></w:trPr>' + T.cols.map(function (c, i) { return cell(c.h, i, true); }).join('') + '</w:tr>';
    T.rows.forEach(function (r, ri) {
      var ro = (r && r.cells) ? r.opt : null, vals = (r && r.cells) ? r.cells : r, ci = 0, cs = '', kn = ri === T.rows.length - 1 && !!T.note; // baris terakhir tetap bersama keterangan
      vals.forEach(function (v) { cs += cell(v, ci, false, ro, kn); ci += (v && v.span) || 1; });
      x += '<w:tr><w:trPr><w:cantSplit/></w:trPr>' + cs + '</w:tr>';
    });
    x += '</w:tbl>';
    var note = T.note ? run('Keterangan: ' + T.note, { sz: 16, color: '555555' }) : '';
    return x + '<w:p><w:pPr><w:spacing w:before="40" w:after="160"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="left"/></w:pPr>' + note + '</w:p>';
  }
  function imageXml(rid, id, cx, cy, name, pPr) {
    var A = 'http://schemas.openxmlformats.org/drawingml/2006/main', PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
    return '<w:p>' + (pPr || '<w:pPr><w:keepNext/><w:spacing w:before="120" w:after="40"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="center"/></w:pPr>') +
      '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="' + cx + '" cy="' + cy + '"/><wp:effectExtent l="0" t="0" r="0" b="0"/>' +
      '<wp:docPr id="' + id + '" name="' + xesc(name) + '"/><wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="' + A + '" noChangeAspect="1"/></wp:cNvGraphicFramePr>' +
      '<a:graphic xmlns:a="' + A + '"><a:graphicData uri="' + PIC + '"><pic:pic xmlns:pic="' + PIC + '"><pic:nvPicPr><pic:cNvPr id="' + id + '" name="' + xesc(name) + '"/><pic:cNvPicPr/></pic:nvPicPr>' +
      '<pic:blipFill><a:blip r:embed="' + rid + '"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
  }

  // ======================================================================
  // 6. PENGISIAN
  // ======================================================================
  var PARA_RE = /<w:p\b[^>]*>(?:(?!<w:p\b)[\s\S])*?<\/w:p>|<w:p\b[^>]*\/>/g;
  var T_RE = /<w:t(\s[^>]*)?>([^<]*)<\/w:t>/g;
  function paraText(p) { var s = '', m; T_RE.lastIndex = 0; while ((m = T_RE.exec(p))) s += xdec(m[2]); return s; }
  function isCaption(p) { return /<w:pStyle w:val="(Caption|Keterangan|Beschriftung|Legende)"\/>/.test(p) || /<w:instrText[^>]*>\s*SEQ\s/.test(p) || /w:instr="\s*SEQ\s/.test(p); }

  /** Cari semua penanda di XML (untuk dialog: peta apa saja yang perlu diunggah, grafik apa yang perlu dirender). */
  function scanXml(xml) {
    var out = [], seen = {}, m, pm;
    PARA_RE.lastIndex = 0;
    while ((pm = PARA_RE.exec(xml))) {
      var t = paraText(pm[0]);
      PH_RE.lastIndex = 0;
      while ((m = PH_RE.exec(t))) { var k2 = m[1].replace(/\s+/g, ''); if (!seen[k2]) { seen[k2] = 1; out.push(k2); } }
    }
    return out;
  }
  function parsePh(raw) {
    var s = raw.replace(/\s+/g, ''), m = /^(tabel|grafik|peta|gambar|narasi):([^|]+)(?:\|(.*))?$/i.exec(s);
    return m ? { kind: m[1].toLowerCase(), name: m[2].toLowerCase(), arg: m[3] || '' } : { kind: 'nilai', name: s, arg: '' };
  }

  // Ganti penanda nilai di dalam satu paragraf, lintas run (Word sering memecah teks ke beberapa <w:t>).
  function replaceScalars(p, lookup, report) {
    var nodes = [], m;
    T_RE.lastIndex = 0;
    while ((m = T_RE.exec(p))) nodes.push({ attr: m[1] || '', text: xdec(m[2]) });
    if (!nodes.length) return p;
    var full = nodes.map(function (n) { return n.text; }).join('');
    if (full.indexOf('{{') < 0) return p;
    var idx = [], pos = 0;
    nodes.forEach(function (n, i) { for (var c = 0; c < n.text.length; c++) idx.push([i, c]); pos += n.text.length; });
    var matches = [];
    PH_RE.lastIndex = 0;
    while ((m = PH_RE.exec(full))) matches.push({ s: m.index, e: m.index + m[0].length - 1, key: m[1] });
    var changed = false;
    for (var j = matches.length - 1; j >= 0; j--) {
      var mt = matches[j], val = lookup(mt.key);
      if (val == null) { report.unknown[mt.key.replace(/\s+/g, '')] = 1; continue; }
      var a = idx[mt.s], b = idx[mt.e];
      var na = nodes[a[0]], nb = nodes[b[0]];
      if (a[0] === b[0]) na.text = na.text.slice(0, a[1]) + val + na.text.slice(b[1] + 1);
      else {
        var tailB = nb.text.slice(b[1] + 1);
        na.text = na.text.slice(0, a[1]) + val;
        for (var q = a[0] + 1; q < b[0]; q++) nodes[q].text = '';
        nb.text = tailB;
      }
      changed = true;
    }
    if (!changed) return p;
    var ni = 0;
    T_RE.lastIndex = 0;
    return p.replace(T_RE, function () { var n = nodes[ni++]; return '<w:t xml:space="preserve">' + xesc(n.text) + '</w:t>'; });
  }

  function contentWidth(xml) {
    var sp = xml.lastIndexOf('<w:sectPr'), s = sp >= 0 ? xml.slice(sp) : xml;
    var w = /<w:pgSz\b[^>]*w:w="(\d+)"/.exec(s), h = /<w:pgSz\b[^>]*w:h="(\d+)"/.exec(s), orient = /<w:pgSz\b[^>]*w:orient="landscape"/.test(s);
    var l = /<w:pgMar\b[^>]*w:left="(-?\d+)"/.exec(s), r = /<w:pgMar\b[^>]*w:right="(-?\d+)"/.exec(s);
    var pw = w ? +w[1] : 11906; if (orient && h && +h[1] > pw) pw = +h[1];
    return Math.max(3000, pw - (l ? +l[1] : 1440) - (r ? +r[1] : 1440));
  }
  function b64of(dataUrl) { return String(dataUrl).split(',')[1]; }

  /**
   * fill(JSZip, templateBytes, R, opts) -> Promise<{ data, report }>
   * opts: { meta, images: {grafikKey: {dataUrl,width,height}}, maps: {'peta:nama' | 'gambar:nama': {dataUrl,width,height,ext}}, topN, version, fileName, scopeName, outputType }
   */
  // Perkiraan lebar karakter (fraksi em) dari huruf bawaan template: huruf monospace (Courier, Consolas, …) 0,6 em.
  function fontMetrics(stylesXml) {
    var x = stylesXml || '', name = '';
    var nm = /<w:style\b[^>]*w:styleId="Normal"[^>]*>[\s\S]*?<\/w:style>/.exec(x), rf = nm && /<w:rFonts\b[^>]*w:ascii="([^"]+)"/.exec(nm[0]);
    if (!rf) { var dd = /<w:rPrDefault>[\s\S]*?<\/w:rPrDefault>/.exec(x); rf = dd && /<w:rFonts\b[^>]*w:ascii="([^"]+)"/.exec(dd[0]); }
    name = rf ? rf[1] : '';
    var mono = /courier|mono|consol|typewriter|lucida console|prime code|fixedsys/i.test(name);
    return { font: name, mono: mono, cw: mono ? 0.6 : 0.55, hcw: mono ? 0.6 : 0.62 };
  }
  function fill(JSZip, bytes, R, opts) {
    opts = opts || {};
    var report = { unknown: {}, used: {}, removed: [], tables: 0, charts: 0, maps: 0, narratives: 0, scalars: 0 };
    var V = values(R, opts), images = opts.images || {}, maps = opts.maps || {}, media = [], seq = 0;
    return JSZip.loadAsync(bytes).then(function (zip) {
      var docFile = zip.file('word/document.xml');
      if (!docFile) throw new Error('File ini bukan dokumen Word (.docx) yang valid.');
      return Promise.all([docFile.async('string'), zip.file('word/_rels/document.xml.rels').async('string'), zip.file('[Content_Types].xml').async('string'),
        zip.file('word/settings.xml') ? zip.file('word/settings.xml').async('string') : Promise.resolve(null),
        zip.file('word/styles.xml') ? zip.file('word/styles.xml').async('string') : Promise.resolve('')]).then(function (a) {
        var xml = a[0], rels = a[1], ctypes = a[2], settings = a[3], W = contentWidth(xml), maxId = 0, FM = fontMetrics(a[4]);
        report.font = FM.font;
        (xml.match(/\bid="(\d+)"/g) || []).forEach(function (s) { var n = +/(\d+)/.exec(s)[1]; if (n > maxId && n < 1e9) maxId = n; });
        function addImage(img, name, frac, pPr) {
          seq++;
          var ext = (img.ext || (/^data:image\/jpe?g/.test(img.dataUrl) ? 'jpeg' : 'png')).replace('jpg', 'jpeg');
          var file = 'eboni_' + seq + '.' + (ext === 'jpeg' ? 'jpg' : 'png'), rid = 'rIdEboni' + seq;
          media.push({ path: 'word/media/' + file, b64: b64of(img.dataUrl), ext: ext, rid: rid, target: 'media/' + file });
          var maxEmu = Math.round(W * EMU_DXA * (frac || 1)), cx = img.fit ? maxEmu : Math.min(maxEmu, Math.round(img.width * EMU_PX));
          var cy = Math.round(cx * img.height / img.width);
          return imageXml(rid, maxId + 1000 + seq, cx, cy, name, pPr);
        }
        function lookup(key) {
          var ph = parsePh(key);
          if (ph.kind !== 'nilai') return null;
          if (Object.prototype.hasOwnProperty.call(V, ph.name)) { report.used[ph.name] = 1; report.scalars++; return V[ph.name]; }
          return null;
        }
        function inlineNarr(key) { // {{narasi:x}} di tengah kalimat -> teks polos
          var ph = parsePh(key);
          if (ph.kind === 'narasi') { var h = narrative(R, ph.name); if (h != null) { report.used['narasi:' + ph.name] = 1; report.narratives++; return N.plain(h); } }
          return lookup(key);
        }
        xml = xml.replace(PARA_RE, function (p) {
          var t = paraText(p);
          if (t.indexOf('{{') < 0) return p;
          var mm = /^\s*\{\{\s*([^{}]+?)\s*\}\}\s*$/.exec(t);
          if (mm) {
            var ph = parsePh(mm[1]), pPrM = /<w:pPr>[\s\S]*?<\/w:pPr>/.exec(p), pPr = pPrM ? pPrM[0] : '';
            if (ph.kind === 'tabel') {
              var T = tables(R, ph.name, ph.arg, opts);
              if (!T) { report.unknown[mm[1].replace(/\s+/g, '')] = 1; return p; }
              report.used['tabel:' + ph.name] = 1; report.tables++;
              return tableXml(T, W, opts.tableFontHalfPt || 18, opts.autoWidth === false ? null : FM);
            }
            if (ph.kind === 'grafik') {
              if (!GRAFIK[ph.name]) { report.unknown[mm[1].replace(/\s+/g, '')] = 1; return p; }
              var img = images[ph.name];
              if (!img) { report.removed.push('grafik:' + ph.name); return '<!--EBONI_RM-->'; }
              report.used['grafik:' + ph.name] = 1; report.charts++;
              return addImage(img, 'Grafik ' + ph.name, ph.name === 'shannon' || ph.name === 'pielou' || ph.name === 'margalef' || ph.name.indexOf('inp_') === 0 ? 1 : 0.85, pPr || null);
            }
            if (ph.kind === 'peta' || ph.kind === 'gambar') {
              var mp = maps[ph.kind + ':' + ph.name];
              if (!mp) { report.removed.push(ph.kind + ':' + ph.name); return '<!--EBONI_RM-->'; }
              report.used[ph.kind + ':' + ph.name] = 1; report.maps++;
              return addImage(Object.assign({ fit: ph.kind === 'peta' }, mp), (ph.kind === 'peta' ? 'Peta ' : 'Gambar ') + ph.name, ph.kind === 'peta' ? 1 : 0.8, pPr || null);
            }
            if (ph.kind === 'narasi') {
              var h = narrative(R, ph.name);
              if (h == null) { report.unknown[mm[1].replace(/\s+/g, '')] = 1; return p; }
              report.used['narasi:' + ph.name] = 1; report.narratives++;
              var rPrM = /<w:r\b[^>]*>\s*<w:rPr>([\s\S]*?)<\/w:rPr>/.exec(p);
              return '<w:p>' + pPr + htmlRuns(h, rPrM ? rPrM[1] : '') + '</w:p>';
            }
          }
          return replaceScalars(p, inlineNarr, report);
        });
        // Hapus caption milik grafik/peta yang tidak ada (caption di bawah; bila tidak ada, caption di atas)
        var guard = 0;
        while (xml.indexOf('<!--EBONI_RM-->') >= 0 && guard++ < 500) {
          var at = xml.indexOf('<!--EBONI_RM-->'), after = xml.slice(at + 15), before = xml.slice(0, at);
          var nx = /^\s*(<w:p\b[^>]*>(?:(?!<w:p\b)[\s\S])*?<\/w:p>)/.exec(after);
          if (nx && isCaption(nx[1])) { xml = before + after.slice(nx[0].length); continue; }
          var ps = Math.max(before.lastIndexOf('<w:p>'), before.lastIndexOf('<w:p '));
          if (ps >= 0 && /<\/w:p>\s*$/.test(before) && isCaption(before.slice(ps))) { xml = before.slice(0, ps) + after; continue; }
          xml = before + after;
        }
        // Gambar: relasi + tipe konten
        media.forEach(function (m) {
          zip.file(m.path, m.b64, { base64: true });
          rels = rels.replace('</Relationships>', '<Relationship Id="' + m.rid + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="' + m.target + '"/></Relationships>');
          var ext = m.ext === 'jpeg' ? 'jpg' : 'png';
          if (!new RegExp('<Default\\b[^>]*\\bExtension="' + ext + '"', 'i').test(ctypes)) ctypes = ctypes.replace(/(<Types[^>]*>)/, '$1<Default Extension="' + ext + '" ContentType="image/' + m.ext + '"/>');
        });
        if (!/xmlns:wp="/.test(xml.slice(0, 3000))) xml = xml.replace('<w:document ', '<w:document xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ');
        if (!/xmlns:r="/.test(xml.slice(0, 3000))) xml = xml.replace('<w:document ', '<w:document xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ');
        zip.file('word/document.xml', xml);
        zip.file('word/_rels/document.xml.rels', rels);
        zip.file('[Content_Types].xml', ctypes);
        // Minta Word memperbarui field (Daftar Isi/Tabel/Gambar, nomor caption) saat dibuka
        if (settings && !/<w:updateFields\b/.test(settings)) {
          var AFTER = ['w:hdrShapeDefaults', 'w:footnotePr', 'w:endnotePr', 'w:compat', 'w:docVars', 'w:rsids', 'm:mathPr', 'w:attachedSchema', 'w:themeFontLang', 'w:clrSchemeMapping', 'w:doNotIncludeSubdocsInStats', 'w:doNotAutoCompressPictures', 'w:forceUpgrade', 'w:captions', 'w:readModeInkLockDown', 'w:smartTagType', 'sl:schemaLibrary', 'w:shapeDefaults', 'w:doNotEmbedSmartTags', 'w:decimalSymbol', 'w:listSeparator'];
          var at2 = -1;
          AFTER.forEach(function (tg) { var i = settings.indexOf('<' + tg); if (i >= 0 && (at2 < 0 || i < at2)) at2 = i; });
          if (at2 < 0) at2 = settings.indexOf('</w:settings>');
          settings = settings.slice(0, at2) + '<w:updateFields w:val="true"/>' + settings.slice(at2);
          zip.file('word/settings.xml', settings);
        }
        // Header/footer: hanya penanda nilai
        var hf = Object.keys(zip.files).filter(function (n) { return /^word\/(header|footer)\d*\.xml$/.test(n); });
        return Promise.all(hf.map(function (n) {
          return zip.file(n).async('string').then(function (s) { zip.file(n, s.replace(PARA_RE, function (p) { return replaceScalars(p, inlineNarr, report); })); });
        })).then(function () {
          Object.keys(zip.files).forEach(function (n) { if (zip.files[n].dir) delete zip.files[n]; }); // tanpa entri folder (sebagian layanan menolak docx berentri folder)
          return zip.generateAsync({ type: opts.outputType || 'uint8array', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
        });
      }).then(function (data) {
        report.unknown = Object.keys(report.unknown);
        report.used = Object.keys(report.used);
        return { data: data, report: report };
      });
    });
  }

  /** Baca template, kembalikan daftar penanda (dipakai dialog untuk menyiapkan grafik & input peta). */
  function scan(JSZip, bytes) {
    return JSZip.loadAsync(bytes).then(function (zip) {
      var f2 = zip.file('word/document.xml');
      if (!f2) throw new Error('File ini bukan dokumen Word (.docx) yang valid.');
      return f2.async('string');
    }).then(function (xml) {
      var all = scanXml(xml).map(parsePh);
      return {
        grafik: all.filter(function (p) { return p.kind === 'grafik'; }).map(function (p) { return p.name; }),
        unggahan: all.filter(function (p) { return p.kind === 'peta' || p.kind === 'gambar'; }).map(function (p) { return p.kind + ':' + p.name; }),
        tabel: all.filter(function (p) { return p.kind === 'tabel'; }).map(function (p) { return p.name; }),
        narasi: all.filter(function (p) { return p.kind === 'narasi'; }).map(function (p) { return p.name; }),
        nilai: all.filter(function (p) { return p.kind === 'nilai'; }).map(function (p) { return p.name; }),
        unknown: all.filter(function (p) {
          return p.kind === 'nilai' ? !KAMUS.some(function (x) { return x.key === p.name; }) : p.kind === 'tabel' ? !TABEL[p.name] : p.kind === 'grafik' ? !GRAFIK[p.name] : p.kind === 'narasi' ? !NARASI[p.name] : false;
        }).map(function (p) { return (p.kind === 'nilai' ? '' : p.kind + ':') + p.name; })
      };
    });
  }

  return { fill: fill, scan: scan, values: values, tables: tables, chartSvgs: chartSvgs, narrative: narrative, KAMUS: KAMUS, NARASI: NARASI, TABEL: TABEL, GRAFIK: GRAFIK, parsePh: parsePh, scanXml: scanXml, statusSource: statusSource };
});
