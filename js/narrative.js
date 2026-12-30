/*!
 * EBONI — narrative.js : narasi otomatis 2–3 kalimat per analisis.
 * Kategori & tafsiran mengikuti dokumen referensi
 * (Analisis_Ekologi_Komunitas_Hutan-v2.docx: Sørensen, INP, Shannon-Wiener, Margalef, Pielou).
 * dev-07: semua fungsi teks menerima parameter terakhir opsional lang ('id' | 'en');
 * bila kosong memakai bahasa antarmuka saat ini (EBONI_I18N.lang).
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./engine.js'), require('./i18n.js'));
  else root.EBONI_NARRATIVE = factory(root.EBONI_ENGINE, root.EBONI_I18N);
})(typeof self !== 'undefined' ? self : this, function (E, I18N) {
  'use strict';
  function LG(lang) { return (lang || (I18N && I18N.lang)) === 'en' ? 'en' : 'id'; }
  var f = function (x, d, lang) { return E.fmt(x, d == null ? 2 : d, lang); };
  var lc = function (s) { return String(s).toLowerCase(); };
  var it = function (s) { return '<i>' + esc(s) + '</i>'; };
  function esc(s) { return String(s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
  function sp(name) { return /^Indet\./.test(name) ? esc(name) : it(name); } // nama ilmiah dimiringkan
  // Bantu tampilan bahasa Inggris (bahasa Indonesia tidak melewati fungsi-fungsi ini)
  function tm(s) { return E.term(s, 'en'); }                       // istilah kanonik -> Inggris
  function lvE(L) { return lc(I18N.term(L, 'en')); }                // 'Pohon' -> 'tree'
  function gnE(g) { return esc(tm(g.group.name)); }                 // nama kelompok (stratum/'Semua Data' diterjemahkan)
  function pl(n, one, many) { return n === 1 ? one : many; }
  function joinEn(a) { return a.length <= 1 ? a.join('') : (a.length === 2 ? a[0] + ' and ' + a[1] : a.slice(0, -1).join(', ') + ' and ' + a[a.length - 1]); }
  var P106_EN = 'Minister of Environment and Forestry Regulation P.106/2018';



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
  // dev-07: nama kategori IUCN sesuai bahasa ('id' -> nama Indonesia, 'en' -> nama resmi Inggris)
  function iucnName(code, lang) { var c = IUCN[code]; return c ? (LG(lang) === 'en' ? c.name : c.id) : (code || ''); }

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
  // dev-07: padanan Inggris HELP (kunci sama). Pakai helpText(key, lang).
  var HELP_EN = {
    S: 'Species richness (S): number of species recorded.',
    N: 'Number of live individuals (N) recorded. Dead individuals are not counted.',
    H: "Shannon-Wiener diversity index: H' = −Σ pi·ln pi. Categories: < 1 low, 1–3 moderate, > 3 high.",
    E: "Pielou evenness index: E = H' / ln S (0–1). Categories: ≤ 0.30 low (depressed), 0.30–0.60 moderate (unstable), > 0.60 high (stable).",
    Dmg: 'Margalef richness index: Dmg = (S − 1) / ln N. Categories: < 2.5 low, 2.5–4 moderate, > 4 high.',
    cat: 'Categories follow the reference document on forest community ecology analysis.',
    K: 'Density: D = ni / sample area of this growth level [ind/ha].',
    KR: 'Relative density: RD = D of the species / ΣD × 100%.',
    F: 'Frequency: F = number of plots in which the species occurs / number of plots.',
    FR: 'Relative frequency: RF = F / ΣF × 100%.',
    D: 'Dominance: Do = Σ basal area (BA) / sample area [m²/ha].',
    DR: 'Relative dominance: RDo = Do / ΣDo × 100%. Poles and trees only.',
    INP: 'Importance Value Index (IVI) = RD + RF (+ RDo for poles and trees). Maximum 200% (seedlings, saplings) or 300% (poles, trees).',
    INP1: 'IVI of the most dominant species, compared with the maximum possible value.',
    ni: 'Number of individuals of species i at this growth level.',
    plotSp: 'Number of plots in which this species occurs.',
    pi: 'Proportion of individuals of species i: pi = ni / N.',
    hcomp: "Contribution of the species to H': −pi × ln pi. The sum of this column = H'.",
    LBDS: 'Stem basal area = ¼π(DBH/100)² [m²], summed per species.',
    r: 'Radius of the circular sub-plot for this growth level [m]. Area = π × r².',
    s: 'Side length of the square sub-plot for this growth level [m]. Area = s × s.',
    Ain: 'Sub-plot area for this growth level, entered directly [m²] (e.g. a rectangle, length × width).',
    plotA: 'Area of one sub-plot for this growth level [m²], from the plot shape and size under Parameters.',
    area: 'Sample area = sub-plot area × number of plots [ha].',
    filled: 'Number of plots containing ≥ 1 individual of this growth level, out of all plots.',
    plot: 'Number of unique plots in this group, including plots without live individuals.',
    a: 'a = number of species in group A.',
    b: 'b = number of species in group B.',
    c: 'c = number of species present in both groups.',
    IS: 'Sørensen similarity index: IS = 2c / (a + b) × 100%. Based on species presence. < 25 very low, 25–50 low to moderate, 50–75 high, ≥ 75 very high.',
    MH: 'Morisita-Horn index (0–1): similarity based on the abundance of each species. Relatively robust to differences in sample size. Calculated within the same growth level.',
    MHref: 'Morisita-Horn at the reference level: the highest growth level (tree → pole → sapling → seedling) present in both groups.',
    dec: 'Recommendation for IVI calculation. Different ecosystem types: always separate. Same type at different sites: pooled if IS ≥ 50%, Morisita-Horn ≥ 0.5, and each site has ≥ 3 plots.',
    nha: 'Density per hectare after nested-plot correction: individuals of each growth level divided by the sample area of that level.',
    ba: 'Basal area per hectare [m²/ha], corrected for the plot area of each growth level.',
    rj: 'Reverse-J pattern: density declines steadily from small to large diameter classes, characteristic of an uneven-aged stand with normal regeneration.',
    iucn: 'IUCN Red List category (Categories & Criteria v3.1).',
    cites: 'CITES Appendix (regulation of international trade).',
    p106: 'Protection status under ' + P106_EN + ' (P = protected, NP = not protected).',
    stratum: 'EBONI standard strata: Dryland Forest, Swamp Forest, Mangrove Forest, Shrubland, Swamp Shrubland, Mixed Plantation, Open Land.'
  };
  function helpText(key, lang) { return LG(lang) === 'en' ? (HELP_EN[key] || HELP[key] || '') : (HELP[key] || ''); }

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
  // Padanan Inggris (kunci = kategori kanonik mesin)
  var H_TXT_EN = {
    Rendah: 'is low: the community is strongly dominated by one or two species, reflecting ecological pressure, open land or an early successional stage',
    Sedang: 'is moderate: the vegetation structure is fairly diverse with intermediate stability, typical of secondary forest recovering naturally',
    Tinggi: 'is high: the community is species-rich with a balanced distribution of individuals, indicating a stable, productive and highly resilient ecosystem'
  };
  var DMG_TXT_EN = {
    Rendah: 'the number of species able to persist in this habitat is still limited, for example due to extreme biophysical conditions or disturbance',
    Sedang: 'the habitat supports a moderate variety of species and is beginning to allow secondary species to establish',
    Tinggi: 'the habitat has excellent carrying capacity and niche heterogeneity, typical of primary or old secondary forest'
  };
  var E_TXT_EN = {
    'Rendah (Tertekan)': 'individuals are very unevenly distributed and concentrated in one or a few dominant species, so the community tends to be unstable',
    'Sedang (Labil)': 'individuals are fairly evenly distributed, although a tendency towards dominance by certain groups of species is still visible',
    'Tinggi (Stabil)': 'individuals are evenly distributed across almost all species without excessive dominance, so the community structure is balanced'
  };
  var IS_TXT_EN = {
    'Sangat Rendah': 'the floristic composition is very different, indicating sharp habitat differences, different disturbance histories or interrupted regeneration',
    'Rendah - Sedang': 'only a small share of species (generally tolerant/generalist) occurs in both, while the main constituents remain distinct to each',
    'Tinggi': 'the species composition is strongly similar and belongs to a similar vegetation association or successional stage',
    'Sangat Tinggi': 'the species composition is nearly uniform and probably represents a single vegetation association'
  };
  // Tafsiran kategori (dipakai laporan bila perlu). kind: 'H' | 'Dmg' | 'E' | 'IS'
  function categoryText(kind, catValue, lang) {
    var en = LG(lang) === 'en';
    var m = { H: en ? H_TXT_EN : H_TXT, Dmg: en ? DMG_TXT_EN : DMG_TXT, E: en ? E_TXT_EN : E_TXT, IS: en ? IS_TXT_EN : IS_TXT }[kind];
    return m ? (m[catValue] || '') : '';
  }

  function summary(g, lang) {
    var o = g.overall, P = g.levels.Pohon, top;
    if (LG(lang) === 'en') {
      var ctxE = g.group.dim === 'stratum' ? ' (stratum, spread across ' + g.lokasi.length + pl(g.lokasi.length, ' site)', ' sites)')
        : (g.strata.length > 1 ? ' (combining ' + g.strata.length + ' strata: ' + g.strata.map(function (s) { return esc(tm(s)); }).join(', ') + ')' : ' (stratum ' + esc(tm(g.strata[0] || '-')) + ')');
      var e1 = 'The inventory in <b>' + gnE(g) + '</b>' + ctxE + ' covers ' + g.nPlot + pl(g.nPlot, ' plot', ' plots') + ' with ' + I18N.int(o.N, 'en') +
        pl(o.N, ' live individual', ' live individuals') + ' of ' + o.S + pl(o.S, ' species', ' species') + ' and ' + o.families + pl(o.families, ' family', ' families') +
        (g.dead ? ' (' + g.dead + pl(g.dead, ' dead individual was', ' dead individuals were') + ' excluded from the analysis)' : '') + '.';
      var e2 = 'Overall, diversity is ' + lc(tm(o.Hcat)) + ' (H\' = ' + f(o.H, 2, 'en') + '), evenness is ' + cat(tm(o.Ecat)) +
        ' (E = ' + f(o.E, 2, 'en') + '), and species richness is ' + lc(tm(o.Dmgcat)) + ' (Dmg = ' + f(o.Dmg, 2, 'en') + ').';
      top = P.S ? P : (g.levels.Tiang.S ? g.levels.Tiang : (g.levels.Pancang.S ? g.levels.Pancang : g.levels.Semai));
      var e3 = top.S ? 'The key species at the ' + lvE(top.level) + ' level is ' + sp(top.dominant) + ', with an IVI of ' + f(top.maxINP, 2, 'en') + '% out of a maximum of ' + top.maxINPpossible + '%.' : '';
      return [e1, e2, e3].filter(Boolean).join(' ');
    }
    var ctx = g.group.dim === 'stratum' ? ' (stratum, tersebar di ' + g.lokasi.length + ' lokasi)' : (g.strata.length > 1 ? ' (gabungan ' + g.strata.length + ' stratum: ' + g.strata.map(esc).join(', ') + ')' : ' (stratum ' + esc(g.strata[0] || '-') + ')');
    var s1 = 'Inventarisasi di <b>' + esc(g.group.name) + '</b>' + ctx + ' mencakup ' + g.nPlot + ' plot dengan ' + o.N.toLocaleString('id-ID') +
      ' individu hidup dari ' + o.S + ' spesies dan ' + o.families + ' famili' + (g.dead ? ' (' + g.dead + ' individu mati dikeluarkan dari analisis)' : '') + '.';
    var s2 = 'Secara keseluruhan keanekaragamannya ' + lc(o.Hcat) + ' (H\' = ' + f(o.H, 2, 'id') + '), kemerataannya ' + cat(o.Ecat) +
      ' (E = ' + f(o.E, 2, 'id') + '), dan kekayaan jenisnya ' + lc(o.Dmgcat) + ' (Dmg = ' + f(o.Dmg, 2, 'id') + ').';
    top = P.S ? P : (g.levels.Tiang.S ? g.levels.Tiang : (g.levels.Pancang.S ? g.levels.Pancang : g.levels.Semai));
    var s3 = top.S ? 'Spesies kunci pada tingkat ' + lc(top.level) + ' adalah ' + sp(top.dominant) + ' dengan INP ' + f(top.maxINP, 2, 'id') + '% dari maksimum ' + top.maxINPpossible + '%.' : '';
    return [s1, s2, s3].filter(Boolean).join(' ');
  }

  function inp(g, L, lang) {
    var l = g.levels[L], en = LG(lang) === 'en', F = function (x, d) { return f(x, d, en ? 'en' : 'id'); };
    if (en) {
      if (!l.S) return 'No individuals at the ' + lvE(L) + ' level were found in ' + gnE(g) + ', so the IVI cannot be calculated. ' +
        'A missing growth level deserves attention because it may indicate interrupted regeneration or that the level was not recorded in the field.';
    } else if (!l.S) return 'Tidak ditemukan individu tingkat ' + lc(L) + ' di ' + esc(g.group.name) + ', sehingga INP tidak dapat dihitung. ' +
      'Kosongnya satu tingkat pertumbuhan perlu dicermati karena dapat menandakan regenerasi yang terputus atau tingkat tersebut belum tercatat di lapangan.';
    var r = l.rows, a = r[0], s1, s2, s3;
    if (en) {
      var compE = 'RD ' + F(a.KR) + '%, RF ' + F(a.FR) + '%' + (l.useDR ? ', RDo ' + F(a.DR) + '%' : '');
      var followE = r.length > 2 ? ', followed by ' + sp(r[1].name) + ' (' + F(r[1].INP) + '%) and ' + sp(r[2].name) + ' (' + F(r[2].INP) + '%)'
        : (r.length === 2 ? ', followed by ' + sp(r[1].name) + ' (' + F(r[1].INP) + '%)' : '');
      s1 = 'At the ' + lvE(L) + ' level, ' + sp(a.name) + ' is the most dominant species with an IVI of ' + F(a.INP) + '% out of a maximum of ' + l.maxINPpossible + '% (' + compE + ')' + followE + '.';
      if (l.useDR) {
        if (a.DR > a.KR * 1.3 && a.DR >= a.FR) s2 = 'Its dominance is supported mainly by a high relative dominance (basal area), meaning its individuals have large diameters even though they are relatively few (old/climax trees).';
        else if (a.KR > a.DR * 1.3) s2 = 'Its dominance comes more from the number and distribution of individuals than from stem size, meaning the species regenerates abundantly but its diameters are still relatively small.';
        else s2 = 'All three components (density, frequency and dominance) are relatively balanced, so the species is strong in terms of numbers, distribution and size.';
      } else {
        if (a.KR > a.FR * 1.5) s2 = 'Its density is much higher than its frequency, so its individuals tend to be clustered in a few plots.';
        else s2 = 'Its density and frequency are balanced, so the species is fairly evenly distributed among plots.';
      }
      s3 = l.lowINP ? l.lowINP + ' of ' + l.S + ' species (' + F(l.lowINP / l.S * 100, 0) + '%) ' + pl(l.lowINP, 'has', 'have') + ' an IVI < 5% and ' + pl(l.lowINP, 'is', 'are') + ' classed as associated/rare species whose conservation status deserves attention.' : 'No species has an IVI < 5%, meaning every species plays a substantial role at this level.';
      return [s1, s2, s3].join(' ');
    }
    var comp = 'KR ' + F(a.KR) + '%, FR ' + F(a.FR) + '%' + (l.useDR ? ', DR ' + F(a.DR) + '%' : '');
    var follow = r.length > 2 ? ', diikuti ' + sp(r[1].name) + ' (' + F(r[1].INP) + '%) dan ' + sp(r[2].name) + ' (' + F(r[2].INP) + '%)'
      : (r.length === 2 ? ', diikuti ' + sp(r[1].name) + ' (' + F(r[1].INP) + '%)' : '');
    s1 = 'Pada tingkat ' + lc(L) + ', ' + sp(a.name) + ' paling dominan dengan INP ' + F(a.INP) + '% dari maksimum ' + l.maxINPpossible + '% (' + comp + ')' + follow + '.';
    if (l.useDR) {
      if (a.DR > a.KR * 1.3 && a.DR >= a.FR) s2 = 'Dominansinya terutama ditopang oleh dominansi relatif (luas bidang dasar) yang besar, artinya individunya berdiameter besar walau jumlahnya relatif sedikit (pohon tua/klimaks).';
      else if (a.KR > a.DR * 1.3) s2 = 'Dominansinya lebih banyak berasal dari jumlah individu dan sebarannya daripada ukuran batang, artinya spesies ini beregenerasi melimpah tetapi diameternya masih relatif kecil.';
      else s2 = 'Ketiga komponennya (kerapatan, frekuensi, dan dominansi) relatif seimbang, sehingga spesies ini kuat secara jumlah, sebaran, maupun ukuran.';
    } else {
      if (a.KR > a.FR * 1.5) s2 = 'Kerapatannya jauh lebih tinggi daripada frekuensinya, jadi individunya cenderung mengelompok di sedikit plot.';
      else s2 = 'Kerapatan dan frekuensinya seimbang, jadi spesies ini tersebar cukup merata di antara plot.';
    }
    s3 = l.lowINP ? l.lowINP + ' dari ' + l.S + ' spesies (' + F(l.lowINP / l.S * 100, 0) + '%) ber-INP < 5% dan tergolong spesies penyerta/langka yang perlu diperhatikan status konservasinya.' : 'Tidak ada spesies dengan INP < 5%, artinya setiap spesies punya peran yang cukup nyata pada tingkat ini.';
    return [s1, s2, s3].join(' ');
  }

  function rangeSentence(g, key, label, catKey, lang) {
    var pr = present(g), en = lang === 'en';
    var lv = function (x) { return en ? lvE(x) : lc(x); }, ct = function (x) { return en ? cat(tm(x)) : cat(x); }, F = function (x) { return f(x, 2, lang); };
    if (!pr.length) return en ? 'No live individuals are available for calculation yet.' : 'Belum ada individu hidup untuk dihitung.';
    var sorted = pr.slice().sort(function (x, y) { return g.levels[y][key] - g.levels[x][key]; });
    var hi = g.levels[sorted[0]], lo = g.levels[sorted[sorted.length - 1]];
    if (en) {
      if (pr.length === 1) return label + ' could only be calculated at the ' + lv(hi.level) + ' level (' + F(hi[key]) + ', ' + ct(hi[catKey]) + ').';
      return label + ' in ' + gnE(g) + ' is highest at the ' + lv(hi.level) + ' level (' + F(hi[key]) + ', ' + ct(hi[catKey]) +
        ') and lowest at the ' + lv(lo.level) + ' level (' + F(lo[key]) + ', ' + ct(lo[catKey]) + ').';
    }
    if (pr.length === 1) return label + ' hanya dapat dihitung pada tingkat ' + lv(hi.level) + ' (' + F(hi[key]) + ', ' + ct(hi[catKey]) + ').';
    return label + ' di ' + esc(g.group.name) + ' tertinggi pada tingkat ' + lv(hi.level) + ' (' + F(hi[key]) + ', ' + ct(hi[catKey]) +
      ') dan terendah pada tingkat ' + lv(lo.level) + ' (' + F(lo[key]) + ', ' + ct(lo[catKey]) + ').';
  }

  function shannon(g, lang) {
    var o = g.overall; lang = LG(lang);
    if (lang === 'en') return rangeSentence(g, 'H', 'The Shannon-Wiener diversity index (H\')', 'Hcat', lang) + ' ' +
      'For the community as a whole (all growth levels combined), H\' = ' + f(o.H, 2, lang) + ', which ' + H_TXT_EN[o.Hcat] + '.';
    return rangeSentence(g, 'H', 'Indeks keanekaragaman Shannon-Wiener (H\')', 'Hcat', lang) + ' ' +
      'Untuk komunitas secara utuh (semua tingkat digabung), nilai H\' = ' + f(o.H, 2, lang) + ' ' + H_TXT[o.Hcat] + '.';
  }
  function margalef(g, lang) {
    var o = g.overall; lang = LG(lang);
    if (lang === 'en') return rangeSentence(g, 'Dmg', 'The Margalef richness index (Dmg)', 'Dmgcat', lang) + ' ' +
      'For the community as a whole, Dmg = ' + f(o.Dmg, 2, lang) + ' (' + lc(tm(o.Dmgcat)) + ') indicates that ' + DMG_TXT_EN[o.Dmgcat] + '.';
    return rangeSentence(g, 'Dmg', 'Indeks kekayaan jenis Margalef (Dmg)', 'Dmgcat', lang) + ' ' +
      'Untuk komunitas secara utuh, Dmg = ' + f(o.Dmg, 2, lang) + ' (' + lc(o.Dmgcat) + ') menunjukkan bahwa ' + DMG_TXT[o.Dmgcat] + '.';
  }
  function pielou(g, lang) {
    var o = g.overall; lang = LG(lang);
    if (lang === 'en') return rangeSentence(g, 'E', 'The Pielou evenness index (E)', 'Ecat', lang) + ' ' +
      'For the community as a whole, E = ' + f(o.E, 2, lang) + ' (' + cat(tm(o.Ecat)) + ') indicates that ' + E_TXT_EN[o.Ecat] + '.';
    return rangeSentence(g, 'E', 'Indeks kemerataan Pielou (E)', 'Ecat', lang) + ' ' +
      'Untuk komunitas secara utuh, E = ' + f(o.E, 2, lang) + ' (' + cat(o.Ecat) + ') menunjukkan sebaran ' + E_TXT[o.Ecat] + '.';
  }

  function pairTxt(p, lang) { return lang === 'en' ? esc(tm(p.a)) + ' × ' + esc(tm(p.b)) : esc(p.a) + ' × ' + esc(p.b); }
  function mhTxt(p, lang) {
    if (lang === 'en') return p.primaryMH == null ? 'Morisita-Horn not calculable' : 'Morisita-Horn at ' + lvE(p.primaryLevel) + ' level ' + f(p.primaryMH, 2, lang);
    return p.primaryMH == null ? 'Morisita-Horn tidak terhitung' : 'Morisita-Horn tingkat ' + lc(p.primaryLevel) + ' ' + f(p.primaryMH, 2, lang);
  }

  // Antar stratum: jawaban atas "perlukah INP mangrove/rawa/lahan kering dipisah?"
  function sorensenStrata(R, lang) {
    var p = R.stratumPairs, en = LG(lang) === 'en'; lang = en ? 'en' : 'id';
    var pt = function (x) { return pairTxt(x, lang); };
    if (!p.length) return en ? 'The data contain only one stratum (' + esc(tm(R.stratumList[0] || '-')) + '), so there is no comparison between strata. The IVI only needs to be calculated once for this stratum.'
      : 'Data hanya memiliki satu stratum (' + esc(R.stratumList[0] || '-') + '), jadi tidak ada perbandingan antar stratum. INP cukup dihitung sekali untuk stratum ini.';
    var forest = p.filter(function (x) { return E.stratumInfo(x.a).forest && E.stratumInfo(x.b).forest; });
    var base = forest.length ? forest : p;
    var s = base.slice().sort(function (x, y) { return (y.IS || 0) - (x.IS || 0); }), hi = s[0], lo = s[s.length - 1];
    var sim = p.filter(function (x) { return x.IS >= R.pooling.IS && x.primaryMH != null && x.primaryMH >= R.pooling.MH; });
    var s1, s2, s3;
    if (en) {
      s1 = (forest.length ? 'Among forest strata, ' : 'Among strata, ') + 'the highest similarity is between ' + pt(hi) + ' (IS ' + f(hi.IS, 1, lang) + '%, ' + lc(tm(hi.cat)) + '; ' + mhTxt(hi, lang) + ')' +
        (base.length > 1 ? ' and the lowest between ' + pt(lo) + ' (IS ' + f(lo.IS, 1, lang) + '%; ' + mhTxt(lo, lang) + ')' : '') + '.';
      s2 = 'Because each stratum is a different ecosystem type, the IVI is recommended to be calculated separately for each stratum. The IS and Morisita-Horn values here serve as supporting evidence, not as the deciding factor.';
      s3 = sim.length ? (sim.length === 1 ? 'The pair ' : 'The pairs ') + joinEn(sim.map(pt)) + ' do appear similar, but such similarity is usually due to generalist species or small samples (' +
        sim.map(function (x) { return x.plotsA + ' vs ' + x.plotsB + ' plots'; }).join('; ') + '), so they are still not pooled.' : '';
      return [s1, s2, s3].filter(Boolean).join(' ');
    }
    s1 = (forest.length ? 'Antar stratum hutan, ' : 'Antar stratum, ') + 'kemiripan tertinggi ada pada ' + pt(hi) + ' (IS ' + f(hi.IS, 1, lang) + '%, ' + lc(hi.cat) + '; ' + mhTxt(hi, lang) + ')' +
      (base.length > 1 ? ' dan terendah pada ' + pt(lo) + ' (IS ' + f(lo.IS, 1, lang) + '%; ' + mhTxt(lo, lang) + ')' : '') + '.';
    s2 = 'Karena tiap stratum adalah tipe ekosistem yang berbeda, INP direkomendasikan dihitung terpisah per stratum. Nilai IS dan Morisita-Horn di sini menjadi bukti pendukung, bukan penentu.';
    s3 = sim.length ? 'Pasangan ' + sim.map(pt).join(', ') + ' memang tampak mirip, tetapi kemiripan seperti ini biasanya karena jenis generalis atau sampel kecil (' +
      sim.map(function (x) { return x.plotsA + ' vs ' + x.plotsB + ' plot'; }).join('; ') + '), sehingga tetap tidak digabung.' : '';
    return [s1, s2, s3].filter(Boolean).join(' ');
  }

  // Dalam satu stratum, antar lokasi: tempat uji "gabung atau pisah" yang sah.
  function withinStratum(R, lang) {
    var w = R.withinStratum.filter(function (x) { return x.pairs.length; }), en = LG(lang) === 'en'; lang = en ? 'en' : 'id';
    if (!w.length) return en ? 'No stratum occurs at two or more sites yet, so the pooling test between sites within a stratum cannot be performed. Each stratum at each site is calculated as is.'
      : 'Belum ada stratum yang dijumpai di dua lokasi atau lebih, jadi uji gabung antar lokasi dalam satu stratum belum bisa dilakukan. Setiap stratum di setiap lokasi dihitung apa adanya.';
    var parts = w.map(function (x) {
      var g = x.pairs.filter(function (p) { return p.decision.code === 'GABUNG'; }).length, k = x.pairs.filter(function (p) { return p.decision.code === 'KURANG'; }).length;
      if (en) return '<b>' + esc(tm(x.stratum)) + '</b> (' + x.cells.length + ' sites): ' + g + pl(g, ' pair', ' pairs') + ' can be pooled, ' + (x.pairs.length - g - k) + ' must be separated' + (k ? ', ' + k + pl(k, ' has', ' have') + ' insufficient data' : '');
      return '<b>' + esc(x.stratum) + '</b> (' + x.cells.length + ' lokasi): ' + g + ' pasangan boleh digabung, ' + (x.pairs.length - g - k) + ' perlu dipisah' + (k ? ', ' + k + ' datanya belum cukup' : '');
    });
    if (en) return 'Pooling test between sites within the same stratum: ' + parts.join('; ') + '. Sites are pooled only if IS ≥ ' + R.pooling.IS + '%, Morisita-Horn ≥ ' + f(R.pooling.MH, 1, lang) +
      ', and each site has ≥ ' + R.pooling.minPlots + ' plots.';
    return 'Uji gabung antar lokasi di dalam stratum yang sama: ' + parts.join('; ') + '. Lokasi digabung hanya bila IS ≥ ' + R.pooling.IS + '%, Morisita-Horn ≥ ' + f(R.pooling.MH, 1, lang) +
      ', dan tiap lokasi punya ≥ ' + R.pooling.minPlots + ' plot.';
  }

  function sorensenGroups(R, lang) {
    var p = R.groupPairs, en = LG(lang) === 'en'; lang = en ? 'en' : 'id';
    if (!p.length) return '';
    var s = p.slice().sort(function (x, y) { return y.IS - x.IS; }), hi = s[0], lo = s[s.length - 1];
    if (en) {
      var e1 = 'Among sites, the highest similarity in species composition is between ' + esc(tm(hi.a)) + ' and ' + esc(tm(hi.b)) + ' (IS = ' + f(hi.IS, 2, lang) + '%, ' + lc(tm(hi.cat)) + ')' +
        (p.length > 1 ? ', while the lowest is between ' + esc(tm(lo.a)) + ' and ' + esc(tm(lo.b)) + ' (' + f(lo.IS, 2, lang) + '%, ' + lc(tm(lo.cat)) + ')' : '') + '.';
      return e1 + ' Because each site contains a mix of strata, this value is also influenced by its stratum composition. To decide whether the IVI should be calculated separately, use the comparison between strata above.';
    }
    var s1 = 'Antar lokasi, kemiripan komposisi spesies tertinggi terdapat antara ' + esc(hi.a) + ' dan ' + esc(hi.b) + ' (IS = ' + f(hi.IS, 2, lang) + '%, ' + lc(hi.cat) + ')' +
      (p.length > 1 ? ', sedangkan yang terendah antara ' + esc(lo.a) + ' dan ' + esc(lo.b) + ' (' + f(lo.IS, 2, lang) + '%, ' + lc(lo.cat) + ')' : '') + '.';
    return s1 + ' Karena tiap lokasi berisi campuran stratum, angka ini ikut dipengaruhi komposisi stratumnya. Untuk memutuskan pemisahan perhitungan INP, gunakan perbandingan antar stratum di atas.';
  }

  function structure(g, lang) {
    var d = g.diam, t = g.diamTot, en = LG(lang) === 'en'; lang = en ? 'en' : 'id';
    if (!t.n) return en ? 'There are no individuals with a measured DBH in ' + gnE(g) + ' to build a diameter-class distribution.'
      : 'Tidak ada individu ber-DBH di ' + esc(g.group.name) + ' untuk menyusun sebaran kelas diameter.';
    var small = d[0].nha + d[1].nha, pct = small / t.nha * 100, big = d[4].nha + d[5].nha;
    var mono = d.every(function (b, i) { return i === 0 || b.nha <= d[i - 1].nha + 1e-9; });
    if (en) {
      var e1 = 'After correction for nested plot area, the density of individuals with a measured DBH in ' + gnE(g) + ' is ' + f(t.nha, 0, lang) + ' ind/ha with a basal area of ' + f(t.ba, 2, lang) +
        ' m²/ha; ' + f(pct, 1, lang) + '% of them have DBH < 20 cm and only ' + f(big, 1, lang) + ' ind/ha have DBH ≥ 40 cm.';
      var e2 = mono ? 'Density decreases steadily with increasing diameter (reverse-J pattern), characteristic of an uneven-aged stand with normal regeneration.'
        : 'The distribution does not fully follow a reverse-J pattern, so some diameter classes lack individuals, for example due to selective logging, past disturbance or a small sample.';
      return e1 + ' ' + e2;
    }
    var s1 = 'Setelah dikoreksi luas plot bersarang, kerapatan individu ber-DBH di ' + esc(g.group.name) + ' adalah ' + f(t.nha, 0, lang) + ' ind/ha dengan luas bidang dasar ' + f(t.ba, 2, lang) +
      ' m²/ha; ' + f(pct, 1, lang) + '% di antaranya ber-DBH < 20 cm dan hanya ' + f(big, 1, lang) + ' ind/ha ber-DBH ≥ 40 cm.';
    var s2 = mono ? 'Kerapatan terus menurun seiring bertambahnya diameter (pola J terbalik), ciri tegakan tidak seumur dengan regenerasi yang berjalan normal.'
      : 'Sebarannya tidak sepenuhnya mengikuti pola J terbalik, jadi ada kelas diameter yang kekurangan individu, misalnya akibat penebangan selektif, gangguan masa lalu, atau sampel yang kecil.';
    return s1 + ' ' + s2;
  }

  // Perbandingan struktur antar kelompok satu dimensi (lokasi / stratum)
  // dimLabel: label dimensi apa adanya (id), mis. 'lokasi' | 'stratum'; untuk 'en' diterjemahkan otomatis.
  var DIM_EN = { lokasi: ['site', 'sites'], stratum: ['stratum', 'strata'] };
  function structureCompare(list, dimLabel, lang) {
    var en = LG(lang) === 'en'; lang = en ? 'en' : 'id';
    list = list.filter(function (g) { return g.diamTot.n > 0; });
    if (list.length < 2) return '';
    var byN = list.slice().sort(function (a, b) { return b.diamTot.nha - a.diamTot.nha; });
    var byBA = list.slice().sort(function (a, b) { return b.diamTot.ba - a.diamTot.ba; });
    var nm = function (g) { return en ? gnE(g) : esc(g.group.name); };
    var rj = list.filter(function (g) { return g.diam.every(function (b, i) { return i === 0 || b.nha <= g.diam[i - 1].nha + 1e-9; }); }).map(nm);
    var noBig = list.filter(function (g) { return g.diam[4].nha + g.diam[5].nha === 0; }).map(nm);
    if (en) {
      var dk = DIM_EN[lc(dimLabel)] || [lc(I18N.term(dimLabel, 'en')), lc(I18N.term(dimLabel, 'en'))];
      var e1 = 'Among ' + dk[1] + ', the highest density is in ' + nm(byN[0]) + ' (' + f(byN[0].diamTot.nha, 0, lang) + ' ind/ha) and the lowest in ' + nm(byN[byN.length - 1]) +
        ' (' + f(byN[byN.length - 1].diamTot.nha, 0, lang) + ' ind/ha), while the largest basal area is in ' + nm(byBA[0]) + ' (' + f(byBA[0].diamTot.ba, 2, lang) + ' m²/ha).';
      var e2 = (rj.length ? 'A reverse-J pattern is seen in ' + joinEn(rj) + '.' : 'No ' + dk[0] + ' has a distribution that fully follows a reverse-J pattern.') +
        (noBig.length ? ' ' + joinEn(noBig) + ' ' + pl(noBig.length, 'has', 'have') + ' no trees with DBH ≥ 40 cm.' : '');
      return e1 + ' ' + e2;
    }
    var s1 = 'Antar ' + dimLabel + ', kerapatan tertinggi ada di ' + nm(byN[0]) + ' (' + f(byN[0].diamTot.nha, 0, lang) + ' ind/ha) dan terendah di ' + nm(byN[byN.length - 1]) +
      ' (' + f(byN[byN.length - 1].diamTot.nha, 0, lang) + ' ind/ha), sedangkan luas bidang dasar terbesar ada di ' + nm(byBA[0]) + ' (' + f(byBA[0].diamTot.ba, 2, lang) + ' m²/ha).';
    var s2 = (rj.length ? 'Pola J terbalik terlihat di ' + rj.join(', ') + '.' : 'Tidak ada ' + dimLabel + ' yang sebarannya mengikuti pola J terbalik penuh.') +
      (noBig.length ? ' ' + noBig.join(', ') + ' tidak memiliki pohon ber-DBH ≥ 40 cm.' : '');
    return s1 + ' ' + s2;
  }

  function families(g, lang) {
    var fm = g.families, en = LG(lang) === 'en';
    if (!fm.length) return '';
    if (en) {
      var te = fm.slice(0, 3).map(function (x) { return '<b>' + esc(tm(x.family)) + '</b> (' + x.ni + pl(x.ni, ' individual, ', ' individuals, ') + x.S + ' species)'; });
      return (te.length === 1 ? 'The most abundant family is ' : 'The most abundant families are ') + joinEn(te) + '. There ' + pl(fm.length, 'is ', 'are ') + fm.length + pl(fm.length, ' family', ' families') +
        ' in total; the dominance of a few families reflects the suitability of the habitat for these taxonomic groups.';
    }
    var t = fm.slice(0, 3).map(function (x) { return '<b>' + esc(x.family) + '</b> (' + x.ni + ' individu, ' + x.S + ' spesies)'; });
    return 'Famili yang paling melimpah adalah ' + t.join(', ') + '. Total ada ' + fm.length + ' famili; dominannya beberapa famili mencerminkan kesesuaian habitat bagi kelompok taksonomi tersebut.';
  }

  // field: 'lokasi' | 'stratum' | null ; crit: nilai kelompok
  function conservation(R, field, crit, lang) {
    var list = R.speciesList.filter(function (s) { return s.rte && (!field || (field === 'lokasi' ? s.byLokasi[crit] : s.byStratum[crit])); });
    var notLib = R.speciesList.filter(function (s) { return !s.inLibrary && !/^Indet\./.test(s.name); }).length;
    var cr = list.filter(function (s) { return s.iucn === 'CR'; });
    if (LG(lang) === 'en') {
      if (!list.length) return 'According to the EBONI library, no species with RTE status (IUCN CR/EN/VU, CITES, or protected under ' + P106_EN + ') were found.' +
        (notLib ? ' ' + notLib + ' species ' + pl(notLib, 'is', 'are') + ' not yet in the library, so ' + pl(notLib, 'its', 'their') + ' status should be checked manually.' : '');
      var e1 = list.length + ' species with RTE status (Rare, Threatened, Endangered) ' + pl(list.length, 'was', 'were') + ' found' +
        (cr.length ? ', including ' + cr.length + ' Critically Endangered (CR): ' + cr.map(function (s) { return sp(s.name); }).join(', ') : '') + '.';
      var e2 = 'The presence of ' + pl(list.length, 'this species', 'these species') + ' gives the sampled area high conservation value (an indication of HCV 1), and ' + pl(list.length, 'it', 'they') + ' should be prioritised in protection planning.';
      var e3 = notLib ? notLib + ' species ' + pl(notLib, 'is', 'are') + ' not yet in the EBONI library, so ' + pl(notLib, 'its', 'their') + ' status should be checked manually on the IUCN Red List/CITES.' : '';
      return [e1, e2, e3].filter(Boolean).join(' ');
    }
    if (!list.length) return 'Tidak ditemukan spesies berstatus RTE (IUCN CR/EN/VU, CITES, atau dilindungi P.106/2018) menurut pustaka EBONI.' + (notLib ? ' ' + notLib + ' spesies belum ada di pustaka sehingga statusnya perlu dicek manual.' : '');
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
  function findCols(lang) { return FIND_COLS[LG(lang)]; }
  function findingsCaption(place, lang) {
    if (LG(lang) === 'en') return (place ? 'Summary of plant findings in ' + tm(place) : 'Summary of plant findings across all sites');
    return 'Ringkasan temuan tumbuhan di ' + (place || 'seluruh lokasi');
  }
  function joinList(a, lang) {
    if (a.length <= 1) return a.join('');
    if (a.length === 2) return a[0] + (lang === 'en' ? ' and ' : ' dan ') + a[1];
    return a.slice(0, -1).join(', ') + (lang === 'en' ? ' and ' : ', dan ') + a[a.length - 1];
  }
  // F: hasil EBONI_ENGINE.findings ; teks polos (tanpa HTML) agar bisa dipakai di DOCX & salin
  function findingsText(F, lang) {
    var en = LG(lang) === 'en', thr = F.CR + F.EN + F.VU, parts = [], app = [];
    ['CR', 'EN', 'VU'].forEach(function (k) { if (F[k]) parts.push(F[k] + ' ' + k); });
    [['AppI', 'I'], ['AppII', 'II'], ['AppIII', 'III']].forEach(function (x) { if (F[x[0]]) app.push([F[x[0]], x[1]]); });
    var out;
    if (en) {
      var be = function (n) { return n === 1 ? 'is' : 'are'; };
      out = 'A total of ' + F.total + ' plant species ' + (F.total === 1 ? 'was' : 'were') + ' recorded ' + (F.place ? 'in ' + tm(F.place) : 'across all sites') + '. ' +
        (thr ? 'Of these, ' + thr + ' ' + be(thr) + ' threatened on the IUCN Red List (' + joinList(parts, 'en') + ')' : 'None of them is threatened on the IUCN Red List (CR, EN or VU)') + ', ' +
        (app.length === 1 ? app[0][0] + ' ' + be(app[0][0]) + ' listed in CITES Appendix ' + app[0][1]
          : app.length ? joinList(app.map(function (x) { return x[0] + ' in Appendix ' + x[1]; }), 'en') + ' of CITES' : 'none is listed in the CITES Appendices') + ', and ' +
        (F.P106 ? F.P106 + ' ' + be(F.P106) : 'none is') + ' protected under ' + P106_EN + '.';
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

  return { FIND_COLS: FIND_COLS, FIND_KEYS: FIND_KEYS, findCols: findCols, findingsCaption: findingsCaption, findingsText: findingsText, HELP: HELP, HELP_EN: HELP_EN, helpText: helpText,
    IUCN: IUCN, IUCN_ORDER: IUCN_ORDER, iucnName: iucnName, categoryText: categoryText, summary: summary, inp: inp, shannon: shannon, margalef: margalef, pielou: pielou, sorensenStrata: sorensenStrata, withinStratum: withinStratum,
    sorensenGroups: sorensenGroups, structure: structure, structureCompare: structureCompare, families: families, conservation: conservation, esc: esc,
    plain: function (html) { return String(html).replace(/<[^>]+>/g, '').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"'); } };
});
