/*!
 * EBONI — narrative.js : narasi otomatis 2–3 kalimat per analisis.
 * Kategori & tafsiran mengikuti dokumen referensi
 * (Analisis_Ekologi_Komunitas_Hutan-v2.docx: Sørensen, INP, Shannon-Wiener, Margalef, Pielou).
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./engine.js'));
  else root.EBONI_NARRATIVE = factory(root.EBONI_ENGINE);
})(typeof self !== 'undefined' ? self : this, function (E) {
  'use strict';
  var f = function (x, d) { return E.fmt(x, d == null ? 2 : d); };
  var lc = function (s) { return String(s).toLowerCase(); };
  var it = function (s) { return '<i>' + esc(s) + '</i>'; };
  function esc(s) { return String(s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
  function sp(name) { return /^Indet\./.test(name) ? esc(name) : it(name); } // nama ilmiah dimiringkan



  // Kategori Daftar Merah IUCN v3.1 — warna resmi IUCN Red List. fg = warna teks yang kontras.
  var IUCN_ORDER = ['EX', 'EW', 'CR', 'EN', 'VU', 'NT', 'LC', 'DD', 'NE'];
  var IUCN = {
    EX: { name: 'Extinct', id: 'Punah', bg: '#000000', fg: '#FFFFFF' },
    EW: { name: 'Extinct in the Wild', id: 'Punah di Alam', bg: '#542344', fg: '#FFFFFF' },
    CR: { name: 'Critically Endangered', id: 'Kritis', bg: '#D81E05', fg: '#FFFFFF' },
    EN: { name: 'Endangered', id: 'Genting', bg: '#FC7F3F', fg: '#000000' },
    VU: { name: 'Vulnerable', id: 'Rentan', bg: '#F9E814', fg: '#000000' },
    NT: { name: 'Near Threatened', id: 'Hampir Terancam', bg: '#CCE226', fg: '#000000' },
    LC: { name: 'Least Concern', id: 'Risiko Rendah', bg: '#60C659', fg: '#000000' },
    DD: { name: 'Data Deficient', id: 'Kurang Data', bg: '#D1D1C6', fg: '#000000' },
    NE: { name: 'Not Evaluated', id: 'Belum Dievaluasi', bg: '#FFFFFF', fg: '#000000' }
  };

  // Teks bantuan untuk tanda (?) di judul kolom (dashboard) dan catatan sel (XLSX).
  var HELP = {
    S: 'Kekayaan jenis (S): jumlah spesies yang ditemukan.',
    N: 'Jumlah individu hidup (N) yang tercatat. Individu mati tidak dihitung.',
    H: "Indeks keanekaragaman Shannon-Wiener: H' = −Σ pi·ln pi. Kategori: < 1 rendah, 1–3 sedang, > 3 tinggi.",
    E: "Indeks kemerataan Pielou: E = H' / ln S (0–1). Kategori: ≤ 0,30 rendah (tertekan), 0,30–0,60 sedang (labil), > 0,60 tinggi (stabil).",
    Dmg: 'Indeks kekayaan jenis Margalef: Dmg = (S − 1) / ln N. Kategori: < 2,5 rendah, 2,5–4 sedang, > 4 tinggi.',
    cat: 'Kategori mengikuti dokumen referensi analisis ekologi komunitas hutan.',
    K: 'Kerapatan: K = ni / luas sampel tingkat ini [ind/ha].',
    KR: 'Kerapatan relatif: KR = K spesies / ΣK × 100%.',
    F: 'Frekuensi: F = jumlah plot tempat spesies ditemukan / jumlah plot.',
    FR: 'Frekuensi relatif: FR = F / ΣF × 100%.',
    D: 'Dominansi: D = Σ luas bidang dasar (LBDS) / luas sampel [m²/ha].',
    DR: 'Dominansi relatif: DR = D / ΣD × 100%. Hanya untuk tiang dan pohon.',
    INP: 'Indeks Nilai Penting = KR + FR (+ DR untuk tiang dan pohon). Maksimum 200% (semai, pancang) atau 300% (tiang, pohon).',
    INP1: 'INP spesies paling dominan, dibandingkan dengan nilai maksimum yang mungkin.',
    ni: 'Jumlah individu spesies i pada tingkat ini.',
    plotSp: 'Jumlah plot tempat spesies ini ditemukan.',
    pi: 'Proporsi individu spesies i: pi = ni / N.',
    hcomp: "Sumbangan spesies terhadap H': −pi × ln pi. Jumlah kolom ini = H'.",
    LBDS: 'Luas bidang dasar batang = ¼π(DBH/100)² [m²], dijumlahkan per spesies.',
    r: 'Jari-jari sub-plot lingkaran untuk tingkat ini [m]. Luas = π × r².',
    s: 'Panjang sisi sub-plot persegi untuk tingkat ini [m]. Luas = s × s.',
    Ain: 'Luas sub-plot untuk tingkat ini, diisi langsung [m²] (mis. persegi panjang p × l).',
    plotA: 'Luas satu sub-plot untuk tingkat ini [m²], dari bentuk dan ukuran plot di Parameter.',
    area: 'Luas sampel = luas sub-plot × jumlah plot [ha].',
    filled: 'Jumlah plot yang memuat ≥ 1 individu tingkat ini, dibanding seluruh plot.',
    plot: 'Jumlah plot unik di kelompok ini, termasuk plot tanpa individu hidup.',
    a: 'a = jumlah spesies di kelompok A.',
    b: 'b = jumlah spesies di kelompok B.',
    c: 'c = jumlah spesies yang hadir di kedua kelompok.',
    IS: 'Indeks kesamaan Sørensen: IS = 2c / (a + b) × 100%. Berbasis kehadiran jenis. < 25 sangat rendah, 25–50 rendah-sedang, 50–75 tinggi, ≥ 75 sangat tinggi.',
    MH: 'Indeks Morisita-Horn (0–1): kesamaan berbasis kelimpahan tiap spesies. Relatif tahan terhadap perbedaan ukuran sampel. Dihitung pada tingkat pertumbuhan yang sama.',
    MHref: 'Morisita-Horn pada tingkat acuan: tingkat tertinggi (pohon → tiang → pancang → semai) yang terisi di kedua kelompok.',
    dec: 'Rekomendasi perhitungan INP. Beda tipe ekosistem: selalu dipisah. Tipe sama beda lokasi: digabung bila IS ≥ 50%, Morisita-Horn ≥ 0,5, dan tiap lokasi ≥ 3 plot.',
    nha: 'Kerapatan per hektar setelah koreksi plot bersarang: individu tiap tingkat dibagi luas sampel tingkatnya.',
    ba: 'Luas bidang dasar per hektar [m²/ha], dikoreksi luas plot tiap tingkat.',
    rj: 'Pola J terbalik: kerapatan terus menurun dari kelas diameter kecil ke besar, ciri tegakan tidak seumur yang beregenerasi normal.',
    iucn: 'Kategori Daftar Merah IUCN (Categories & Criteria v3.1).',
    cites: 'Lampiran CITES (pengaturan perdagangan internasional).',
    p106: 'Status perlindungan menurut Permen LHK P.106/2018 (P = dilindungi, NP = tidak dilindungi).',
    stratum: 'Stratum baku EBONI: Hutan Lahan Kering, Hutan Rawa, Hutan Mangrove, Semak/Belukar, Semak/Belukar Rawa, Perkebunan Campuran, Lahan Terbuka.'
  };

  function cat(s) { return lc(s).replace(' (', '/').replace(')', ''); } // "Tinggi (Stabil)" -> "tinggi/stabil"
  function present(g) { return E.LEVELS.filter(function (L) { return g.levels[L].S > 0; }); }

  var H_TXT = {
    Rendah: 'tergolong rendah: komunitas didominasi kuat oleh satu-dua spesies, mencerminkan tekanan ekologis, lahan terbuka, atau tahap suksesi awal',
    Sedang: 'tergolong sedang: struktur vegetasi cukup beragam dengan kestabilan menengah, khas hutan sekunder yang sedang pulih secara alami',
    Tinggi: 'tergolong tinggi: kaya spesies dengan sebaran individu yang seimbang, menandakan ekosistem yang stabil, produktif, dan berdaya lenting tinggi'
  };
  var DMG_TXT = {
    Rendah: 'jumlah spesies yang mampu bertahan di habitat ini masih terbatas, misalnya karena kondisi biofisik yang ekstrem atau gangguan',
    Sedang: 'habitat menampung variasi spesies dalam jumlah moderat dan mulai mendukung masuknya spesies-spesies sekunder',
    Tinggi: 'habitat memiliki daya dukung dan heterogenitas relung yang sangat baik, khas hutan primer atau hutan sekunder tua'
  };
  var E_TXT = {
    'Rendah (Tertekan)': 'individu sangat timpang dan terpusat pada satu atau beberapa spesies dominan, sehingga komunitas cenderung tidak stabil',
    'Sedang (Labil)': 'individu cukup berimbang namun masih terlihat kecenderungan dominansi oleh kelompok spesies tertentu',
    'Tinggi (Stabil)': 'individu tersebar merata di hampir semua spesies tanpa dominansi berlebihan, sehingga struktur komunitas seimbang'
  };
  var IS_TXT = {
    'Sangat Rendah': 'komposisi floristiknya sangat berbeda, menandakan perbedaan habitat yang tajam, sejarah gangguan yang berbeda, atau regenerasi yang terputus',
    'Rendah - Sedang': 'hanya sebagian kecil spesies (umumnya toleran/generalis) yang hadir di keduanya, sementara penyusun utamanya masih khas masing-masing',
    'Tinggi': 'komposisi jenisnya mirip kuat dan berada pada asosiasi vegetasi atau tahap suksesi yang serupa',
    'Sangat Tinggi': 'komposisi spesiesnya hampir seragam dan kemungkinan merupakan satu asosiasi vegetasi'
  };

  function summary(g) {
    var o = g.overall, P = g.levels.Pohon;
    var ctx = g.group.dim === 'stratum' ? ' (stratum, tersebar di ' + g.lokasi.length + ' lokasi)' : (g.strata.length > 1 ? ' (gabungan ' + g.strata.length + ' stratum: ' + g.strata.map(esc).join(', ') + ')' : ' (stratum ' + esc(g.strata[0] || '-') + ')');
    var s1 = 'Inventarisasi di <b>' + esc(g.group.name) + '</b>' + ctx + ' mencakup ' + g.nPlot + ' plot dengan ' + o.N.toLocaleString('id-ID') +
      ' individu hidup dari ' + o.S + ' spesies dan ' + o.families + ' famili' + (g.dead ? ' (' + g.dead + ' individu mati dikeluarkan dari analisis)' : '') + '.';
    var s2 = 'Secara keseluruhan keanekaragamannya ' + lc(o.Hcat) + ' (H\' = ' + f(o.H) + '), kemerataannya ' + cat(o.Ecat) +
      ' (E = ' + f(o.E) + '), dan kekayaan jenisnya ' + lc(o.Dmgcat) + ' (Dmg = ' + f(o.Dmg) + ').';
    var top = P.S ? P : (g.levels.Tiang.S ? g.levels.Tiang : (g.levels.Pancang.S ? g.levels.Pancang : g.levels.Semai));
    var s3 = top.S ? 'Spesies kunci pada tingkat ' + lc(top.level) + ' adalah ' + sp(top.dominant) + ' dengan INP ' + f(top.maxINP) + '% dari maksimum ' + top.maxINPpossible + '%.' : '';
    return [s1, s2, s3].filter(Boolean).join(' ');
  }

  function inp(g, L) {
    var l = g.levels[L];
    if (!l.S) return 'Tidak ditemukan individu tingkat ' + lc(L) + ' di ' + esc(g.group.name) + ', sehingga INP tidak dapat dihitung. ' +
      'Kosongnya satu tingkat pertumbuhan perlu dicermati karena dapat menandakan regenerasi yang terputus atau tingkat tersebut belum tercatat di lapangan.';
    var r = l.rows, a = r[0];
    var comp = 'KR ' + f(a.KR) + '%, FR ' + f(a.FR) + '%' + (l.useDR ? ', DR ' + f(a.DR) + '%' : '');
    var follow = r.length > 2 ? ', diikuti ' + sp(r[1].name) + ' (' + f(r[1].INP) + '%) dan ' + sp(r[2].name) + ' (' + f(r[2].INP) + '%)'
      : (r.length === 2 ? ', diikuti ' + sp(r[1].name) + ' (' + f(r[1].INP) + '%)' : '');
    var s1 = 'Pada tingkat ' + lc(L) + ', ' + sp(a.name) + ' paling dominan dengan INP ' + f(a.INP) + '% dari maksimum ' + l.maxINPpossible + '% (' + comp + ')' + follow + '.';
    var s2;
    if (l.useDR) {
      if (a.DR > a.KR * 1.3 && a.DR >= a.FR) s2 = 'Dominansinya terutama ditopang oleh dominansi relatif (luas bidang dasar) yang besar, artinya individunya berdiameter besar walau jumlahnya relatif sedikit (pohon tua/klimaks).';
      else if (a.KR > a.DR * 1.3) s2 = 'Dominansinya lebih banyak berasal dari jumlah individu dan sebarannya daripada ukuran batang, artinya spesies ini beregenerasi melimpah tetapi diameternya masih relatif kecil.';
      else s2 = 'Ketiga komponennya (kerapatan, frekuensi, dan dominansi) relatif seimbang, sehingga spesies ini kuat secara jumlah, sebaran, maupun ukuran.';
    } else {
      if (a.KR > a.FR * 1.5) s2 = 'Kerapatannya jauh lebih tinggi daripada frekuensinya, jadi individunya cenderung mengelompok di sedikit plot.';
      else s2 = 'Kerapatan dan frekuensinya seimbang, jadi spesies ini tersebar cukup merata di antara plot.';
    }
    var s3 = l.lowINP ? l.lowINP + ' dari ' + l.S + ' spesies (' + f(l.lowINP / l.S * 100, 0) + '%) ber-INP < 5% dan tergolong spesies penyerta/langka yang perlu diperhatikan status konservasinya.' : 'Tidak ada spesies dengan INP < 5%, artinya setiap spesies punya peran yang cukup nyata pada tingkat ini.';
    return [s1, s2, s3].join(' ');
  }

  function rangeSentence(g, key, label, catKey) {
    var pr = present(g);
    if (!pr.length) return 'Belum ada individu hidup untuk dihitung.';
    var sorted = pr.slice().sort(function (x, y) { return g.levels[y][key] - g.levels[x][key]; });
    var hi = g.levels[sorted[0]], lo = g.levels[sorted[sorted.length - 1]];
    if (pr.length === 1) return label + ' hanya dapat dihitung pada tingkat ' + lc(hi.level) + ' (' + f(hi[key]) + ', ' + cat(hi[catKey]) + ').';
    return label + ' di ' + esc(g.group.name) + ' tertinggi pada tingkat ' + lc(hi.level) + ' (' + f(hi[key]) + ', ' + cat(hi[catKey]) +
      ') dan terendah pada tingkat ' + lc(lo.level) + ' (' + f(lo[key]) + ', ' + cat(lo[catKey]) + ').';
  }

  function shannon(g) {
    var o = g.overall;
    return rangeSentence(g, 'H', 'Indeks keanekaragaman Shannon-Wiener (H\')', 'Hcat') + ' ' +
      'Untuk komunitas secara utuh (semua tingkat digabung), nilai H\' = ' + f(o.H) + ' ' + H_TXT[o.Hcat] + '.';
  }
  function margalef(g) {
    var o = g.overall;
    return rangeSentence(g, 'Dmg', 'Indeks kekayaan jenis Margalef (Dmg)', 'Dmgcat') + ' ' +
      'Untuk komunitas secara utuh, Dmg = ' + f(o.Dmg) + ' (' + lc(o.Dmgcat) + ') menunjukkan bahwa ' + DMG_TXT[o.Dmgcat] + '.';
  }
  function pielou(g) {
    var o = g.overall;
    return rangeSentence(g, 'E', 'Indeks kemerataan Pielou (E)', 'Ecat') + ' ' +
      'Untuk komunitas secara utuh, E = ' + f(o.E) + ' (' + cat(o.Ecat) + ') menunjukkan sebaran ' + E_TXT[o.Ecat] + '.';
  }

  function pairTxt(p) { return esc(p.a) + ' × ' + esc(p.b); }
  function mhTxt(p) { return p.primaryMH == null ? 'Morisita-Horn tidak terhitung' : 'Morisita-Horn tingkat ' + lc(p.primaryLevel) + ' ' + f(p.primaryMH); }

  // Antar stratum: jawaban atas "perlukah INP mangrove/rawa/lahan kering dipisah?"
  function sorensenStrata(R) {
    var p = R.stratumPairs;
    if (!p.length) return 'Data hanya memiliki satu stratum (' + esc(R.stratumList[0] || '-') + '), jadi tidak ada perbandingan antar stratum. INP cukup dihitung sekali untuk stratum ini.';
    var forest = p.filter(function (x) { return E.stratumInfo(x.a).forest && E.stratumInfo(x.b).forest; });
    var base = forest.length ? forest : p;
    var s = base.slice().sort(function (x, y) { return (y.IS || 0) - (x.IS || 0); }), hi = s[0], lo = s[s.length - 1];
    var s1 = (forest.length ? 'Antar stratum hutan, ' : 'Antar stratum, ') + 'kemiripan tertinggi ada pada ' + pairTxt(hi) + ' (IS ' + f(hi.IS, 1) + '%, ' + lc(hi.cat) + '; ' + mhTxt(hi) + ')' +
      (base.length > 1 ? ' dan terendah pada ' + pairTxt(lo) + ' (IS ' + f(lo.IS, 1) + '%; ' + mhTxt(lo) + ')' : '') + '.';
    var s2 = 'Karena tiap stratum adalah tipe ekosistem yang berbeda, INP direkomendasikan dihitung terpisah per stratum. Nilai IS dan Morisita-Horn di sini menjadi bukti pendukung, bukan penentu.';
    var sim = p.filter(function (x) { return x.IS >= R.pooling.IS && x.primaryMH != null && x.primaryMH >= R.pooling.MH; });
    var s3 = sim.length ? 'Pasangan ' + sim.map(pairTxt).join(', ') + ' memang tampak mirip, tetapi kemiripan seperti ini biasanya karena jenis generalis atau sampel kecil (' +
      sim.map(function (x) { return x.plotsA + ' vs ' + x.plotsB + ' plot'; }).join('; ') + '), sehingga tetap tidak digabung.' : '';
    return [s1, s2, s3].filter(Boolean).join(' ');
  }

  // Dalam satu stratum, antar lokasi: tempat uji "gabung atau pisah" yang sah.
  function withinStratum(R) {
    var w = R.withinStratum.filter(function (x) { return x.pairs.length; });
    if (!w.length) return 'Belum ada stratum yang dijumpai di dua lokasi atau lebih, jadi uji gabung antar lokasi dalam satu stratum belum bisa dilakukan. Setiap stratum di setiap lokasi dihitung apa adanya.';
    var parts = w.map(function (x) {
      var g = x.pairs.filter(function (p) { return p.decision.code === 'GABUNG'; }).length, k = x.pairs.filter(function (p) { return p.decision.code === 'KURANG'; }).length;
      return '<b>' + esc(x.stratum) + '</b> (' + x.cells.length + ' lokasi): ' + g + ' pasangan boleh digabung, ' + (x.pairs.length - g - k) + ' perlu dipisah' + (k ? ', ' + k + ' datanya belum cukup' : '');
    });
    return 'Uji gabung antar lokasi di dalam stratum yang sama: ' + parts.join('; ') + '. Lokasi digabung hanya bila IS ≥ ' + R.pooling.IS + '%, Morisita-Horn ≥ ' + f(R.pooling.MH, 1) +
      ', dan tiap lokasi punya ≥ ' + R.pooling.minPlots + ' plot.';
  }

  function sorensenGroups(R) {
    var p = R.groupPairs;
    if (!p.length) return '';
    var s = p.slice().sort(function (x, y) { return y.IS - x.IS; }), hi = s[0], lo = s[s.length - 1];
    var s1 = 'Antar lokasi, kemiripan komposisi spesies tertinggi terdapat antara ' + esc(hi.a) + ' dan ' + esc(hi.b) + ' (IS = ' + f(hi.IS) + '%, ' + lc(hi.cat) + ')' +
      (p.length > 1 ? ', sedangkan yang terendah antara ' + esc(lo.a) + ' dan ' + esc(lo.b) + ' (' + f(lo.IS) + '%, ' + lc(lo.cat) + ')' : '') + '.';
    return s1 + ' Karena tiap lokasi berisi campuran stratum, angka ini ikut dipengaruhi komposisi stratumnya. Untuk memutuskan pemisahan perhitungan INP, gunakan perbandingan antar stratum di atas.';
  }

  function structure(g) {
    var d = g.diam, t = g.diamTot;
    if (!t.n) return 'Tidak ada individu ber-DBH di ' + esc(g.group.name) + ' untuk menyusun sebaran kelas diameter.';
    var small = d[0].nha + d[1].nha, pct = small / t.nha * 100, big = d[4].nha + d[5].nha;
    var mono = d.every(function (b, i) { return i === 0 || b.nha <= d[i - 1].nha + 1e-9; });
    var s1 = 'Setelah dikoreksi luas plot bersarang, kerapatan individu ber-DBH di ' + esc(g.group.name) + ' adalah ' + f(t.nha, 0) + ' ind/ha dengan luas bidang dasar ' + f(t.ba, 2) +
      ' m²/ha; ' + f(pct, 1) + '% di antaranya ber-DBH < 20 cm dan hanya ' + f(big, 1) + ' ind/ha ber-DBH ≥ 40 cm.';
    var s2 = mono ? 'Kerapatan terus menurun seiring bertambahnya diameter (pola J terbalik), ciri tegakan tidak seumur dengan regenerasi yang berjalan normal.'
      : 'Sebarannya tidak sepenuhnya mengikuti pola J terbalik, jadi ada kelas diameter yang kekurangan individu, misalnya akibat penebangan selektif, gangguan masa lalu, atau sampel yang kecil.';
    return s1 + ' ' + s2;
  }

  // Perbandingan struktur antar kelompok satu dimensi (lokasi / stratum)
  function structureCompare(list, dimLabel) {
    list = list.filter(function (g) { return g.diamTot.n > 0; });
    if (list.length < 2) return '';
    var byN = list.slice().sort(function (a, b) { return b.diamTot.nha - a.diamTot.nha; });
    var byBA = list.slice().sort(function (a, b) { return b.diamTot.ba - a.diamTot.ba; });
    var rj = list.filter(function (g) { return g.diam.every(function (b, i) { return i === 0 || b.nha <= g.diam[i - 1].nha + 1e-9; }); }).map(function (g) { return esc(g.group.name); });
    var noBig = list.filter(function (g) { return g.diam[4].nha + g.diam[5].nha === 0; }).map(function (g) { return esc(g.group.name); });
    var s1 = 'Antar ' + dimLabel + ', kerapatan tertinggi ada di ' + esc(byN[0].group.name) + ' (' + f(byN[0].diamTot.nha, 0) + ' ind/ha) dan terendah di ' + esc(byN[byN.length - 1].group.name) +
      ' (' + f(byN[byN.length - 1].diamTot.nha, 0) + ' ind/ha), sedangkan luas bidang dasar terbesar ada di ' + esc(byBA[0].group.name) + ' (' + f(byBA[0].diamTot.ba, 2) + ' m²/ha).';
    var s2 = (rj.length ? 'Pola J terbalik terlihat di ' + rj.join(', ') + '.' : 'Tidak ada ' + dimLabel + ' yang sebarannya mengikuti pola J terbalik penuh.') +
      (noBig.length ? ' ' + noBig.join(', ') + ' tidak memiliki pohon ber-DBH ≥ 40 cm.' : '');
    return s1 + ' ' + s2;
  }

  function families(g) {
    var fm = g.families;
    if (!fm.length) return '';
    var t = fm.slice(0, 3).map(function (x) { return '<b>' + esc(x.family) + '</b> (' + x.ni + ' individu, ' + x.S + ' spesies)'; });
    return 'Famili yang paling melimpah adalah ' + t.join(', ') + '. Total ada ' + fm.length + ' famili; dominannya beberapa famili mencerminkan kesesuaian habitat bagi kelompok taksonomi tersebut.';
  }

  // field: 'lokasi' | 'stratum' | null ; crit: nilai kelompok
  function conservation(R, field, crit) {
    var list = R.speciesList.filter(function (s) { return s.rte && (!field || (field === 'lokasi' ? s.byLokasi[crit] : s.byStratum[crit])); });
    var notLib = R.speciesList.filter(function (s) { return !s.inLibrary && !/^Indet\./.test(s.name); }).length;
    if (!list.length) return 'Tidak ditemukan spesies berstatus RTE (IUCN CR/EN/VU, CITES, atau dilindungi P.106/2018) menurut pustaka EBONI.' + (notLib ? ' ' + notLib + ' spesies belum ada di pustaka sehingga statusnya perlu dicek manual.' : '');
    var cr = list.filter(function (s) { return s.iucn === 'CR'; });
    var s1 = 'Ditemukan ' + list.length + ' spesies berstatus RTE (Rare, Threatened, Endangered)' + (cr.length ? ', termasuk ' + cr.length + ' berstatus Kritis (CR): ' + cr.map(function (s) { return sp(s.name); }).join(', ') : '') + '.';
    var s2 = 'Keberadaan spesies ini menjadikan area sampel bernilai konservasi tinggi (indikasi NKT/HCV 1) dan perlu diprioritaskan dalam rencana perlindungan.';
    var s3 = notLib ? notLib + ' spesies belum ada di pustaka EBONI sehingga statusnya perlu dicek manual di IUCN Red List/CITES.' : '';
    return [s1, s2, s3].filter(Boolean).join(' ');
  }

  // ---------- dev-03: ringkasan temuan tumbuhan (tabel laporan) ----------
  var FIND_COLS = {
    id: ['Jumlah Spesies', 'CR', 'EN', 'VU', 'App I', 'App II', 'P.106/2018'],
    en: ['Total Species', 'CR', 'EN', 'VU', 'App I', 'App II', 'P.106/2018']
  };
  var FIND_KEYS = ['total', 'CR', 'EN', 'VU', 'AppI', 'AppII', 'P106'];
  function findingsCaption(place, lang) {
    if (lang === 'en') return 'Plants findings summary in ' + (place || 'all sites');
    return 'Ringkasan temuan tumbuhan di ' + (place || 'seluruh lokasi');
  }
  function joinList(a, lang) {
    if (a.length <= 1) return a.join('');
    if (a.length === 2) return a[0] + (lang === 'en' ? ' and ' : ' dan ') + a[1];
    return a.slice(0, -1).join(', ') + (lang === 'en' ? ' and ' : ', dan ') + a[a.length - 1];
  }
  // F: hasil EBONI_ENGINE.findings ; teks polos (tanpa HTML) agar bisa dipakai di DOCX & salin
  function findingsText(F, lang) {
    var en = lang === 'en', thr = F.CR + F.EN + F.VU, parts = [], app = [];
    ['CR', 'EN', 'VU'].forEach(function (k) { if (F[k]) parts.push(F[k] + ' ' + k); });
    [['AppI', 'I'], ['AppII', 'II'], ['AppIII', 'III']].forEach(function (x) { if (F[x[0]]) app.push([F[x[0]], x[1]]); });
    var out;
    if (en) {
      var be = function (n) { return n === 1 ? 'is' : 'are'; };
      out = 'A total of ' + F.total + ' plant species ' + (F.total === 1 ? 'was' : 'were') + ' recorded ' + (F.place ? 'in ' + F.place : 'across all sites') + '. ' +
        (thr ? 'Of these, ' + thr + ' ' + be(thr) + ' threatened on the IUCN Red List (' + joinList(parts, 'en') + ')' : 'None of them is threatened on the IUCN Red List (CR, EN or VU)') + ', ' +
        (app.length === 1 ? app[0][0] + ' ' + be(app[0][0]) + ' listed in CITES Appendix ' + app[0][1]
          : app.length ? joinList(app.map(function (x) { return x[0] + ' in Appendix ' + x[1]; }), 'en') + ' of CITES' : 'none is listed in the CITES Appendices') + ', and ' +
        (F.P106 ? F.P106 + ' ' + be(F.P106) : 'none is') + ' protected under Minister of Environment and Forestry Regulation P.106/2018.';
      if (F.notInLib) out += ' ' + F.notInLib + ' species ' + be(F.notInLib) + ' not yet in the EBONI reference library, so ' + (F.notInLib === 1 ? 'its' : 'their') + ' status should be checked manually.';
    } else {
      out = 'Di ' + (F.place || 'seluruh lokasi') + ' ditemukan ' + F.total + ' spesies tumbuhan. ' +
        (thr ? 'Sebanyak ' + thr + ' spesies di antaranya terancam menurut IUCN Red List (' + joinList(parts, 'id') + ')' : 'Tidak ada yang berstatus terancam menurut IUCN Red List (CR, EN, atau VU)') + ', ' +
        (app.length ? joinList(app.map(function (x) { return x[0] + ' spesies masuk Apendiks ' + x[1]; }), 'id') + ' CITES' : 'tidak ada yang masuk Apendiks CITES') + ', dan ' +
        (F.P106 ? F.P106 + ' spesies dilindungi' : 'tidak ada yang dilindungi') + ' berdasarkan Permen LHK P.106/2018.';
      if (F.notInLib) out += ' ' + F.notInLib + ' spesies belum ada di pustaka EBONI sehingga statusnya perlu dicek manual.';
    }
    return out;
  }

  return { FIND_COLS: FIND_COLS, FIND_KEYS: FIND_KEYS, findingsCaption: findingsCaption, findingsText: findingsText, HELP: HELP, IUCN: IUCN, IUCN_ORDER: IUCN_ORDER, summary: summary, inp: inp, shannon: shannon, margalef: margalef, pielou: pielou, sorensenStrata: sorensenStrata, withinStratum: withinStratum,
    sorensenGroups: sorensenGroups, structure: structure, structureCompare: structureCompare, families: families, conservation: conservation, esc: esc,
    plain: function (html) { return String(html).replace(/<[^>]+>/g, '').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"'); } };
});
