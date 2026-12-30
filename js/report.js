/*!
 * EBONI — report.js : lampiran laporan format DOCX (Word) yang bisa diatur. v0.0 dev-07
 * Memakai pustaka "docx" (MIT, vendor/docx.min.js). Bisa dijalankan di browser dan Node (untuk pengujian).
 * Cakupan: semua data, per lokasi, atau per stratum. Isi bagian dipilih pengguna.
 * dev-07: dwibahasa. options.lang 'id' | 'en' (kosong = bahasa antarmuka I18N.lang). Keluaran 'id' sama persis dengan dev-06.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./engine.js'), require('./narrative.js'), require('./i18n.js'));
  else root.EBONI_REPORT = factory(root.EBONI_ENGINE, root.EBONI_NARRATIVE, root.EBONI_I18N);
})(typeof self !== 'undefined' ? self : this, function (E, N, I18N) {
  'use strict';
  var FONT = 'Arial';
  var BODY = 21, SMALL = 17, CAP = 19; // setengah-poin: 10,5 pt · 8,5 pt · 9,5 pt
  var DEFAULTS = {
    title: 'Lampiran Hasil Analisis Vegetasi', prefix: 'L-', scope: 'all', units: null, includeAll: false,
    sections: { find: true, idx: true, inp: true, div: true, str: true, sim: true, rte: true, spp: false, met: true },
    topN: 10, charts: true, narr: true, landscape: false, lang: '', fileName: '', version: '', images: {}, date: null
  };
  // dev-07: judul & awalan nomor bawaan versi Inggris. Dipakai bila lang 'en' dan judul/awalan tidak diisi
  // atau masih sama dengan bawaan Indonesia.
  var DEFAULTS_EN = { title: 'Appendix: Vegetation Analysis Results', prefix: 'A-' };

  function decode(s) { return String(s).replace(/&nbsp;/g, ' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&amp;/g, '&'); }
  function bytes(dataUrl) {
    var b = String(dataUrl).split(',')[1];
    if (typeof Buffer !== 'undefined') return Buffer.from(b, 'base64');
    var s = atob(b), u = new Uint8Array(s.length);
    for (var i = 0; i < s.length; i++) u[i] = s.charCodeAt(i);
    return u;
  }

  function build(D, R, options) {
    var o = {}, k;
    for (k in DEFAULTS) o[k] = DEFAULTS[k];
    for (k in (options || {})) if (options[k] !== undefined) o[k] = options[k];
    o.sections = Object.assign({}, DEFAULTS.sections, (options || {}).sections || {});
    var lang = o.lang === 'en' || o.lang === 'id' ? o.lang : ((I18N && I18N.lang) === 'en' ? 'en' : 'id');
    var en = lang === 'en';
    o.lang = lang;
    if (en) {
      if (!o.title || o.title === DEFAULTS.title) o.title = DEFAULTS_EN.title;
      if (o.prefix == null || o.prefix === DEFAULTS.prefix) o.prefix = DEFAULTS_EN.prefix;
    }
    var T = function (id, eng) { return en ? eng : id; };
    var tm = function (s) { return E.term(s, lang); };                       // nilai mesin -> teks tampilan
    var lvl = function (L) { return en ? String(E.term(L, 'en')).toLowerCase() : L.toLowerCase(); }; // 'Pohon' -> 'pohon' | 'tree'
    var P = R.params, LEVELS = E.LEVELS, images = o.images || {};
    var W = o.landscape ? 16838 - 2 * 1418 : 11906 - 2 * 1418; // lebar isi (DXA), margin 2,5 cm
    var nT = 0, nF = 0;
    var f = function (x, d) { return E.fmt(x, d == null ? 2 : d, lang); };
    var LEVEL_DEF = function (L) { return E.levelCriteria(P, L, true, lang) + '; sub-plot ' + E.plotDesc(P, L, 0, lang); };
    var CAPLBL = { Tabel: T('Tabel', 'Table'), Gambar: T('Gambar', 'Figure') };

    // ---------- Pembangun elemen ----------
    function runs(html, base) {
      base = base || {};
      var out = [], it = 0, bd = 0, re = /<(\/?)(i|em|b|strong)\b[^>]*>|<\/?[a-zA-Z][^>]*>|<|[^<]+/g, m;
      while ((m = re.exec(String(html)))) {
        if (m[2]) { var d = m[1] ? -1 : 1; if (/^(i|em)$/.test(m[2])) it += d; else bd += d; continue; }
        if (m[0] !== '<' && m[0].charAt(0) === '<') continue;
        out.push(new D.TextRun({ text: decode(m[0]), italics: it > 0 || !!base.italics, bold: bd > 0 || !!base.bold, size: base.size, color: base.color, font: FONT }));
      }
      return out.length ? out : [new D.TextRun({ text: '', size: base.size })];
    }
    function para(html, opt) {
      opt = opt || {};
      return new D.Paragraph({ children: runs(html, opt), alignment: opt.align || D.AlignmentType.JUSTIFIED, spacing: { before: opt.before || 0, after: opt.after == null ? 120 : opt.after, line: 276 }, keepNext: !!opt.keepNext });
    }
    function narr(html) { return o.narr && html ? para(html, { after: 160 }) : null; }
    function h(level, text, opt) {
      opt = opt || {};
      return new D.Paragraph({ heading: [D.HeadingLevel.HEADING_1, D.HeadingLevel.HEADING_2, D.HeadingLevel.HEADING_3][level - 1], children: runs(text), pageBreakBefore: !!opt.pageBreak, keepNext: true });
    }
    function caption(kind, text, label) {
      var num = kind === 'Tabel' ? ++nT : ++nF;
      return new D.Paragraph({ style: 'Caption', keepNext: kind === 'Tabel', alignment: D.AlignmentType.CENTER,
        children: [new D.TextRun({ text: (label || CAPLBL[kind] || kind) + ' ' + o.prefix + num + '. ', bold: true, font: FONT, size: CAP })].concat(runs(text, { size: CAP })) });
    }
    function note(text) { return para(text, { size: SMALL, color: '555555', after: 200, align: D.AlignmentType.LEFT }); }
    var BORDER = { style: D.BorderStyle.SINGLE, size: 4, color: '000000' };
    // cols: [{h, w(bobot), align:'l'|'c'|'r'}] ; rows: [[nilai | {t, i, b, fill, color, html}]]
    function table(cols, rows, opt) {
      opt = opt || {};
      var tot = cols.reduce(function (a, c) { return a + (c.w || 1); }, 0);
      var widths = cols.map(function (c) { return Math.floor(W * (c.w || 1) / tot); });
      widths[widths.length - 1] += W - widths.reduce(function (a, b) { return a + b; }, 0);
      var AL = { l: D.AlignmentType.LEFT, c: D.AlignmentType.CENTER, r: D.AlignmentType.RIGHT };
      var margins = { top: 30, bottom: 30, left: 55, right: 55 };
      function cell(v, i, head, rowOpt) {
        var c = (v && typeof v === 'object') ? v : { t: v };
        var txt = c.html != null ? c.html : (c.t == null || c.t === '' ? '' : String(c.t).replace(/&/g, '&amp;').replace(/</g, '&lt;'));
        var fill = head ? '000000' : (c.fill || (rowOpt && rowOpt.fill) || null);
        return new D.TableCell({
          width: { size: widths[i], type: D.WidthType.DXA }, margins: margins, verticalAlign: D.VerticalAlign.CENTER,
          columnSpan: c.span || undefined,
          shading: fill ? { type: D.ShadingType.CLEAR, color: 'auto', fill: fill } : undefined,
          children: [new D.Paragraph({ alignment: head ? AL[cols[i].ha || cols[i].align || 'l'] : AL[c.align || cols[i].align || 'l'], spacing: { before: 0, after: 0 },
            children: runs(txt, { size: opt.size || SMALL, bold: head || c.b || (rowOpt && rowOpt.b), italics: c.i != null ? c.i : !!(cols[i].i && !head && !/^Indet\./.test(String(c.t == null ? '' : c.t))), color: head ? 'FFFFFF' : (c.color || undefined) }) })]
        });
      }
      var trs = [new D.TableRow({ tableHeader: true, cantSplit: true, children: cols.map(function (c, i) { return cell(c.h, i, true); }) })];
      rows.forEach(function (r) {
        var rowOpt = r.opt || null, vals = r.opt ? r.cells : r, kids = [], ci = 0;
        vals.forEach(function (v) { kids.push(cell(v, ci, false, rowOpt)); ci += (v && v.span) || 1; });
        trs.push(new D.TableRow({ cantSplit: true, children: kids }));
      });
      return new D.Table({ width: { size: W, type: D.WidthType.DXA }, columnWidths: widths, rows: trs, layout: D.TableLayoutType.FIXED,
        borders: { top: BORDER, bottom: BORDER, left: BORDER, right: BORDER, insideHorizontal: BORDER, insideVertical: BORDER } });
    }
    function spacer() { return new D.Paragraph({ children: [], spacing: { before: 0, after: 80 } }); }
    function figure(key, text, maxFrac) {
      var img = images[key];
      if (!o.charts || !img) return [];
      var maxW = Math.round(W / 15 * (maxFrac || 1)), w = Math.min(maxW, img.width), hgt = Math.round(img.height * w / img.width);
      return [new D.Paragraph({ alignment: D.AlignmentType.CENTER, keepNext: true, spacing: { before: 120, after: 40 },
        children: [new D.ImageRun({ type: 'png', data: bytes(img.dataUrl), transformation: { width: w, height: hgt } })] }), caption('Gambar', text)];
    }
    function rowsTotal(cells) { return { opt: { b: true, fill: 'EAF4EE' }, cells: cells }; }

    // ---------- Bagian per kelompok ----------
    function placeName(g) { return g.group.dim === 'all' ? null : g.group.name; }
    // " di seluruh lokasi" / " di <nama>"  |  " across all sites" / " in <name>"
    function at(g) { return en ? (g.group.dim === 'all' ? ' across all sites' : ' in ' + tm(g.group.name)) : ' di ' + (g.group.dim === 'all' ? 'seluruh lokasi' : g.group.name); }
    function unit(g, idx) {
      var out = [], s = o.sections;
      var head = en ? (g.group.dim === 'all' ? 'All data' : (g.group.dim === 'lokasi' ? 'Site: ' : 'Stratum: ') + tm(g.group.name))
        : (g.group.dim === 'all' ? 'Semua data' : (g.group.dim === 'lokasi' ? 'Lokasi ' : 'Stratum ') + g.group.name);
      out.push(h(1, (idx + 1) + '. ' + head, { pageBreak: idx > 0 }));
      var ctx = en
        ? g.nPlot + (g.nPlot === 1 ? ' plot' : ' plots') + ' · ' + (g.group.dim === 'stratum' ? (g.lokasi.length === 1 ? 'site: ' : 'sites: ') + g.lokasi.map(tm).join(', ') : (g.strata.length === 1 ? 'stratum: ' : 'strata: ') + g.strata.map(tm).join(', ')) +
          ' · ' + g.overall.S + ' species · ' + I18N.int(g.overall.N, 'en') + (g.overall.N === 1 ? ' live individual' : ' live individuals')
        : g.nPlot + ' plot · ' + (g.group.dim === 'stratum' ? 'lokasi: ' + g.lokasi.join(', ') : 'stratum: ' + g.strata.join(', ')) + ' · ' + g.overall.S + ' spesies · ' + g.overall.N + ' individu hidup';
      out.push(para(ctx, { size: SMALL, color: '555555', align: D.AlignmentType.LEFT, after: 160 }));
      var sec = 0, n2 = function (t) { sec++; return h(2, (idx + 1) + '.' + sec + ' ' + t); };

      if (s.find) {
        var F = E.findings(R, g.group.field, g.group.criteria);
        out.push(n2(T('Ringkasan temuan tumbuhan', 'Plant findings summary')));
        out.push(caption('Tabel', N.findingsCaption(placeName(g), lang)));
        out.push(table(N.findCols(lang).map(function (c) { return { h: c, w: 1, align: 'l' }; }), [N.FIND_KEYS.map(function (k) { return { t: F[k], b: true }; })], { size: BODY - 2 }));
        out.push(spacer());
        out.push(para(N.findingsText(F, lang), { after: 160 }));
      }
      if (s.idx) {
        out.push(n2(T('Ringkasan indeks komunitas per tingkat pertumbuhan', 'Community index summary by growth level')));
        out.push(caption('Tabel', T('Kekayaan, kerapatan, dan indeks keanekaragaman per tingkat pertumbuhan', 'Species richness, density, and diversity indices by growth level') + at(g)));
        var rows = LEVELS.map(function (L) {
          var l = g.levels[L];
          return l.S ? [tm(L), l.S, l.N, f(l.Ktot, 1), f(l.H, 3), tm(l.Hcat), f(l.E, 3), tm(l.Ecat), f(l.Dmg, 3), tm(l.Dmgcat)] : [tm(L), 0, 0, '–', '–', '–', '–', '–', '–', '–'];
        });
        var ov = g.overall;
        rows.push(rowsTotal([T('Komunitas', 'Community'), ov.S, ov.N, '', f(ov.H, 3), tm(ov.Hcat), f(ov.E, 3), tm(ov.Ecat), f(ov.Dmg, 3), tm(ov.Dmgcat)]));
        out.push(table([{ h: T('Tingkat', 'Level'), w: 1.25 }, { h: 'S', w: .6, align: 'c' }, { h: 'N', w: .7, align: 'c' }, { h: T('K (ind/ha)', 'D (ind/ha)'), w: 1.05, align: 'r' }, { h: "H'", w: .8, align: 'r' }, { h: T("Kategori H'", "H' class"), w: 1.05 },
          { h: 'E', w: .8, align: 'r' }, { h: T('Kategori E', 'E class'), w: 1.35 }, { h: 'Dmg', w: .8, align: 'r' }, { h: T('Kategori Dmg', 'Dmg class'), w: 1.05 }], rows));
        out.push(note(T('S = jumlah spesies; N = jumlah individu hidup; K = kerapatan; H\' = Shannon-Wiener; E = Pielou; Dmg = Margalef. Baris "Komunitas" menggabungkan semua tingkat (K tidak dijumlahkan karena luas plot tiap tingkat berbeda).',
          'S = number of species; N = number of live individuals; D = density; H\' = Shannon-Wiener; E = Pielou; Dmg = Margalef. The "Community" row combines all growth levels (D is not summed because the plot area differs between levels).')));
        var nar = narr(N.summary(g, lang)); if (nar) out.push(nar);
      }
      if (s.inp) {
        out.push(n2(T('Indeks Nilai Penting (INP)', 'Importance Value Index (IVI)')));
        LEVELS.forEach(function (L) {
          var l = g.levels[L];
          out.push(h(3, T('Tingkat ' + lvl(L), E.term(L, 'en') + ' level') + ' (' + LEVEL_DEF(L) + ')'));
          if (!l.S) { out.push(para(T('Tidak ada individu hidup tingkat ' + lvl(L) + ' pada kelompok ini.', 'There are no live individuals at the ' + lvl(L) + ' level in this group.'), { after: 160 })); return; }
          var top = o.topN > 0 ? l.rows.slice(0, o.topN) : l.rows;
          out.push(caption('Tabel', T('Indeks Nilai Penting tingkat ' + lvl(L), 'Importance Value Index of ' + lvl(L) + 's') + at(g) +
            (top.length < l.rows.length ? T(' (' + top.length + ' spesies teratas dari ' + l.rows.length + ')', ' (top ' + top.length + ' of ' + l.rows.length + ' species)') : '')));
          var cols = [{ h: 'No', w: .45, align: 'c' }, { h: T('Nama ilmiah', 'Scientific name'), w: 2.1, i: true }, { h: T('Famili', 'Family'), w: 1.7 }, { h: 'ni', w: .45, align: 'r' }, { h: T('K (ind/ha)', 'D (ind/ha)'), w: .85, align: 'r' }, { h: T('KR (%)', 'RD (%)'), w: .78, align: 'r' }, { h: 'F', w: .55, align: 'r' }, { h: T('FR (%)', 'RF (%)'), w: .78, align: 'r' }];
          if (l.useDR) cols.push({ h: T('D (m²/ha)', 'Do (m²/ha)'), w: .8, align: 'r' }, { h: T('DR (%)', 'RDo (%)'), w: .78, align: 'r' });
          cols.push({ h: T('INP (%)', 'IVI (%)'), w: .82, align: 'r' });
          var rr = top.map(function (x, i) {
            var r = [i + 1, x.name, tm(x.family), x.ni, f(x.K, 1), f(x.KR, 2), f(x.F, 2), f(x.FR, 2)];
            if (l.useDR) r.push(f(x.D, 3), f(x.DR, 2));
            r.push({ t: f(x.INP, 2), b: i < 3 });
            return r;
          });
          if (top.length < l.rows.length) {
            var rest = l.rows.slice(top.length), sum = function (k) { return rest.reduce(function (a, x) { return a + x[k]; }, 0); };
            var r2 = ['', { t: T(rest.length + ' spesies lainnya', rest.length + ' other species'), i: false }, '', sum('ni'), f(sum('K'), 1), f(sum('KR'), 2), f(sum('F'), 2), f(sum('FR'), 2)];
            if (l.useDR) r2.push(f(sum('D'), 3), f(sum('DR'), 2));
            r2.push(f(sum('INP'), 2));
            rr.push({ opt: { fill: 'F3F3F3' }, cells: r2 });
          }
          var t2 = ['', { t: 'Total', i: false }, l.S + T(' spesies', ' species'), l.N, f(l.Ktot, 1), f(100, 2), f(l.Ftot, 2), f(100, 2)];
          if (l.useDR) t2.push(f(l.Dtot, 3), f(100, 2));
          t2.push(f(l.useDR ? 300 : 200, 2));
          rr.push(rowsTotal(t2));
          out.push(table(cols, rr));
          out.push(note(en
            ? 'ni = number of individuals; D = density; RD = relative density; F = frequency; RF = relative frequency' + (l.useDR ? '; Do = dominance (basal area per hectare); RDo = relative dominance; IVI = RD + RF + RDo (max. 300%).' : '; IVI = RD + RF (max. 200%).') + ' Sample area ' + f(l.area, 4) + ' ha (' + g.nPlot + (g.nPlot === 1 ? ' plot' : ' plots') + ').'
            : 'ni = jumlah individu; K = kerapatan; KR = kerapatan relatif; F = frekuensi; FR = frekuensi relatif' + (l.useDR ? '; D = dominansi (luas bidang dasar per hektar); DR = dominansi relatif; INP = KR + FR + DR (maks. 300%).' : '; INP = KR + FR (maks. 200%).') + ' Luas sampel ' + f(l.area, 4) + ' ha (' + g.nPlot + ' plot).'));
          var nr = narr(N.inp(g, L, lang)); if (nr) out.push(nr);
          figure(g.group.code + '_' + L, T('Spesies dengan INP tertinggi tingkat ' + lvl(L), 'Species with the highest IVI at the ' + lvl(L) + ' level') + at(g)).forEach(function (x) { out.push(x); });
        });
      }
      if (s.div && o.narr) {
        out.push(n2(T('Keanekaragaman, kekayaan, dan kemerataan jenis', 'Species diversity, richness, and evenness')));
        [["Shannon-Wiener (H')", N.shannon(g, lang)], ['Margalef (Dmg)', N.margalef(g, lang)], ['Pielou (E)', N.pielou(g, lang)]].forEach(function (x) {
          if (x[1]) out.push(para('<b>' + x[0] + '.</b> ' + x[1], { after: 120 }));
        });
        if (g.group.dim === 'all') ['stratum', 'lokasi'].forEach(function (dim) {
          figure('sum_' + dim + '_H', T("Indeks Shannon-Wiener (H') per tingkat pertumbuhan dan per " + dim, "Shannon-Wiener index (H') by growth level and by " + (dim === 'lokasi' ? 'site' : 'stratum')), .8).forEach(function (x) { out.push(x); });
        });
      }
      if (s.str) {
        out.push(n2(T('Struktur tegakan', 'Stand structure')));
        out.push(caption('Tabel', T('Sebaran kelas diameter (individu per hektar, dikoreksi luas plot bersarang)', 'Diameter class distribution (individuals per hectare, corrected for nested plot area)') + at(g)));
        var tot = g.diamTot, sr = g.diam.map(function (d) {
          return [d.label, d.nByLevel.Pancang, d.nByLevel.Tiang, d.nByLevel.Pohon, f(d.nha, 1), f(d.ba, 3), f(tot.nha ? d.nha / tot.nha * 100 : 0, 1)];
        });
        sr.push(rowsTotal(['Total', g.diam.reduce(function (a, d) { return a + d.nByLevel.Pancang; }, 0), g.diam.reduce(function (a, d) { return a + d.nByLevel.Tiang; }, 0), g.diam.reduce(function (a, d) { return a + d.nByLevel.Pohon; }, 0), f(tot.nha, 1), f(tot.ba, 3), f(100, 1)]));
        out.push(table([{ h: T('Kelas DBH (cm)', 'DBH class (cm)'), w: 1.2 }, { h: T('n pancang', 'n saplings'), w: 1, align: 'r' }, { h: T('n tiang', 'n poles'), w: 1, align: 'r' }, { h: T('n pohon', 'n trees'), w: 1, align: 'r' }, { h: 'N/ha', w: 1, align: 'r' }, { h: T('LBDS (m²/ha)', 'BA (m²/ha)'), w: 1.1, align: 'r' }, { h: '% N/ha', w: .9, align: 'r' }], sr));
        out.push(note(T('n = individu hidup ber-DBH yang tercatat; N/ha = Σ (n per tingkat ÷ luas sampel tingkat tersebut); LBDS = luas bidang dasar.',
          'n = recorded live individuals with a DBH value; N/ha = Σ (n per growth level ÷ sample area of that level); BA = basal area.')));
        var ns = narr(N.structure(g, lang)); if (ns) out.push(ns);
        figure('dia_' + g.group.code, T('Sebaran kelas diameter (N/ha)', 'Diameter class distribution (N/ha)') + at(g), .8).forEach(function (x) { out.push(x); });
      }
      if (s.rte || s.spp) {
        var list = R.speciesList.filter(function (x) { return !g.group.field || (g.group.field === 'lokasi' ? x.byLokasi[g.group.criteria] : x.byStratum[g.group.criteria]); });
        var iucnCell = function (x) { var c = N.IUCN[x.iucn]; return c ? { t: x.iucn, fill: c.bg.slice(1), color: c.fg.slice(1), b: true, align: 'c' } : { t: x.inLibrary ? '-' : '?', align: 'c' }; };
        if (s.rte) {
          var rte = list.filter(function (x) { return x.rte; });
          out.push(n2(T('Spesies dengan status konservasi (RTE)', 'Species of conservation concern (RTE)')));
          if (!rte.length) out.push(para(T('Tidak ditemukan spesies berstatus IUCN CR/EN/VU, Apendiks CITES, atau dilindungi P.106/2018 menurut pustaka EBONI.',
            'According to the EBONI library, no species listed as IUCN CR/EN/VU, listed in a CITES Appendix, or protected under Regulation P.106/2018 were found.')));
          else {
            out.push(caption('Tabel', T('Spesies tumbuhan berstatus konservasi', 'Plant species of conservation concern') + at(g)));
            out.push(table([{ h: 'No', w: .45, align: 'c' }, { h: T('Nama ilmiah', 'Scientific name'), w: T(2.3, 2), i: true }, { h: T('Famili', 'Family'), w: 1.6 }, { h: T('Nama lokal', 'Local name'), w: 1.5 }, { h: 'IUCN', w: .65, ha: 'c' }, { h: 'CITES', w: .75, align: 'c' }, { h: 'P.106/2018', w: 1.15, align: 'c' }, { h: T('Individu', 'Individuals'), w: T(.95, 1.3), align: 'r' }],
              rte.map(function (x, i) { return [i + 1, x.name, tm(x.family), x.nama_lokal || '-', iucnCell(x), x.citesApp ? 'App. ' + x.citesApp : '-', x.p106 === 'P' ? T('Dilindungi', 'Protected') : '-', x.ni]; })));
            out.push(note(T('IUCN: CR = Kritis, EN = Genting, VU = Rentan (warna sel mengikuti palet resmi IUCN Red List). Status dari pustaka EBONI; periksa ulang di iucnredlist.org dan checklist.cites.org sebelum laporan final.',
              'IUCN: CR = Critically Endangered, EN = Endangered, VU = Vulnerable (cell colours follow the official IUCN Red List palette). Status taken from the EBONI library; verify on iucnredlist.org and checklist.cites.org before the final report.')));
          }
          var nc = narr(N.conservation(R, g.group.field, g.group.criteria, lang)); if (nc) out.push(nc);
        }
        if (s.spp) {
          out.push(n2(T('Daftar spesies', 'Species list')));
          out.push(caption('Tabel', T('Daftar spesies tumbuhan dan jumlah individu per tingkat pertumbuhan', 'Plant species and number of individuals by growth level') + at(g)));
          out.push(table([{ h: 'No', w: .7, align: 'c' }, { h: T('Nama ilmiah', 'Scientific name'), w: T(3, 2.65), i: true }, { h: T('Famili', 'Family'), w: 2.45 }, { h: T('Nama lokal', 'Local name'), w: 1.6 }, { h: 'IUCN', w: .95, ha: 'c' }, { h: 'CITES', w: 1.05, align: 'c' }, { h: tm('Semai'), w: T(1.1, 1.5), align: 'r' }, { h: tm('Pancang'), w: T(1.4, 1.35), align: 'r' }, { h: tm('Tiang'), w: 1, align: 'r' }, { h: tm('Pohon'), w: 1.05, align: 'r' }, { h: 'Total', w: .95, align: 'r' }],
            list.map(function (x, i) { return [i + 1, x.name, tm(x.family), x.nama_lokal || '-', iucnCell(x), x.citesApp ? 'App. ' + x.citesApp : '-', x.byLevel.Semai || '', x.byLevel.Pancang || '', x.byLevel.Tiang || '', x.byLevel.Pohon || '', { t: x.ni, b: true }]; })));
          out.push(spacer());
        }
      }
      return out;
    }

    // ---------- Kesamaan komunitas (sekali, di akhir) ----------
    function similarity(num) {
      var out = [];
      if (!R.stratumPairs.length && !R.withinStratum.some(function (w) { return w.pairs.length; })) return out;
      out.push(h(1, num + T('. Kesamaan komunitas antar stratum', '. Community similarity between strata'), { pageBreak: true }));
      out.push(para(en
        ? 'IVI calculation decision: <b>different strata (ecosystem types) are always calculated separately</b>, because the stratification is fixed in the inventory design. Similarity indices are used for <b>the same stratum at different sites</b>: the data may be pooled if Sørensen IS ≥ ' + R.pooling.IS + '%, the Morisita-Horn index at the reference level ≥ ' + f(R.pooling.MH, 1) + ', and each site has ≥ ' + R.pooling.minPlots + ' plots.'
        : 'Keputusan perhitungan INP: <b>beda stratum (tipe ekosistem) selalu dihitung terpisah</b> karena stratifikasi ditetapkan sejak desain inventarisasi. Indeks kesamaan dipakai untuk <b>stratum yang sama di lokasi berbeda</b>: boleh digabung bila IS Sørensen ≥ ' + R.pooling.IS + '%, indeks Morisita-Horn pada tingkat acuan ≥ ' + f(R.pooling.MH, 1) + ', dan setiap lokasi memiliki ≥ ' + R.pooling.minPlots + ' plot.'));
      if (R.stratumPairs.length) {
        out.push(caption('Tabel', T('Kesamaan komposisi spesies antar stratum', 'Similarity of species composition between strata')));
        out.push(table([{ h: 'Stratum A', w: 1.6 }, { h: 'Stratum B', w: 1.6 }, { h: 'IS (%)', w: .7, align: 'r' }, { h: T('Kategori IS', 'IS class'), w: 1.2 }, { h: T('Tingkat acuan', 'Reference level'), w: .9 }, { h: T('MH acuan', 'MH (ref.)'), w: .8, align: 'r' }, { h: T('Keputusan INP', 'IVI decision'), w: 1 }],
          R.stratumPairs.map(function (p) { return [tm(p.a), tm(p.b), p.IS == null ? '–' : f(p.IS, 1), tm(p.cat), p.primaryLevel ? tm(p.primaryLevel) : '–', p.primaryMH == null ? '–' : f(p.primaryMH, 2), { t: E.decisionText(p, lang).label, b: true }]; })));
        out.push(note(T('IS = indeks Sørensen (kehadiran spesies, semua tingkat); MH = indeks Morisita-Horn (kelimpahan) pada tingkat tertinggi yang terisi di kedua stratum.',
          'IS = Sørensen index (species presence, all growth levels); MH = Morisita-Horn index (abundance) at the highest growth level present in both strata.')));
        var n1 = narr(N.sorensenStrata(R, lang)); if (n1) out.push(n1);
      }
      var wp = []; R.withinStratum.forEach(function (w) { w.pairs.forEach(function (p) { wp.push([w.stratum, p]); }); });
      if (wp.length) {
        out.push(caption('Tabel', T('Uji gabung data stratum yang sama antar lokasi', 'Pooling test for the same stratum across sites')));
        out.push(table([{ h: 'Stratum', w: 1.25 }, { h: T('Lokasi A', 'Site A'), w: 1.3 }, { h: T('Lokasi B', 'Site B'), w: 1.3 }, { h: T('Plot A / B', 'Plots A / B'), w: .85, align: 'c' }, { h: 'IS (%)', w: .65, align: 'r' }, { h: T('MH acuan', 'MH (ref.)'), w: .8, align: 'r' }, { h: T('Keputusan', 'Decision'), w: 1.3 }, { h: T('Alasan', 'Reason'), w: 2.35 }],
          wp.map(function (x) { var p = x[1], dt = E.decisionText(p, lang); return [tm(x[0]), tm(p.a), tm(p.b), p.plotsA + ' / ' + p.plotsB, p.IS == null ? '–' : f(p.IS, 1), p.primaryMH == null ? '–' : f(p.primaryMH, 2), { t: dt.label, b: true }, dt.reason]; })));
        out.push(spacer());
        var n2_ = narr(N.withinStratum(R, lang)); if (n2_) out.push(n2_);
      }
      return out;
    }

    function method(num) {
      var out = [h(1, num + T('. Metode dan rujukan', '. Methods and references'), { pageBreak: true })];
      out.push(h(2, T('Desain plot dan klasifikasi tingkat pertumbuhan', 'Plot design and growth level classification')));
      var SH = E.plotShape(P.plotShape, lang);
      out.push(para(en
        ? 'Data were collected in ' + (P.plotShape === 'area' ? 'nested plots with a specified area' : SH.name + ' plots') + '. Each growth level is measured in a sub-plot of a different size, so density is calculated against the sample area of each level (sub-plot area × number of plots).'
        : 'Data dikumpulkan pada plot ' + SH.name + '. Setiap tingkat pertumbuhan diukur pada sub-plot dengan luas berbeda, sehingga kerapatan dihitung terhadap luas sampel tingkat masing-masing (luas sub-plot × jumlah plot).'));
      out.push(caption('Tabel', T('Ukuran sub-plot dan kriteria tingkat pertumbuhan', 'Sub-plot size and growth level criteria')));
      out.push(table([{ h: T('Tingkat', 'Level'), w: .8 }, { h: T('Kriteria', 'Criteria'), w: T(3.7, 3.4) }, { h: SH.sizeLabel + ' (' + SH.unit + ')', w: .9, align: 'r' }, { h: T('Luas sub-plot (m²)', 'Sub-plot area (m²)'), w: 1, align: 'r' }, { h: T('Rumus INP', 'IVI formula'), w: T(1.05, 1.35) }],
        LEVELS.map(function (L) { return [tm(L), E.levelCriteria(P, L, false, lang), f(P.plotSize[L], 2), f(E.plotArea(P, L), 1), E.LEVEL_USES_DR[L] ? T('KR + FR + DR', 'RD + RF + RDo') : T('KR + FR', 'RD + RF')]; })));
      out.push(spacer());
      out.push(h(2, T('Rumus', 'Formulas')));
      (en ? [['Density', 'D = ni / sample area (ind/ha); RD = D / ΣD × 100%'], ['Frequency', 'F = number of plots where found / number of plots; RF = F / ΣF × 100%'], ['Dominance', 'Do = Σ BA / sample area (m²/ha), BA = π/4 × (DBH/100)²; RDo = Do / ΣDo × 100%'],
        ['Importance Value Index', 'IVI = RD + RF + RDo (poles, trees; max. 300%) or RD + RF (seedlings, saplings; max. 200%)'], ['Shannon-Wiener', "H' = −Σ pi ln pi, pi = ni/N. Low < 1; moderate 1–3; high > 3"],
        ['Pielou', "E = H' / ln S. Low ≤ 0.3; moderate 0.3–0.6; high > 0.6"], ['Margalef', 'Dmg = (S − 1) / ln N. Low < 2.5; moderate 2.5–4; high > 4'],
        ['Sørensen', 'IS = 2c / (a + b) × 100%'], ['Morisita-Horn', 'C = 2 Σ aᵢbᵢ / [(dₐ + d_b) Nₐ N_b], d = Σ n² / N²'], ['Stand structure', 'N/ha per diameter class = Σ (n per growth level ÷ sample area of that level)']]
        : [['Kerapatan', 'K = ni / luas sampel (ind/ha); KR = K / ΣK × 100%'], ['Frekuensi', 'F = jumlah plot ditemukan / jumlah plot; FR = F / ΣF × 100%'], ['Dominansi', 'D = Σ LBDS / luas sampel (m²/ha), LBDS = π/4 × (DBH/100)²; DR = D / ΣD × 100%'],
        ['Indeks Nilai Penting', 'INP = KR + FR + DR (tiang, pohon; maks. 300%) atau KR + FR (semai, pancang; maks. 200%)'], ['Shannon-Wiener', "H' = −Σ pi ln pi, pi = ni/N. Rendah < 1; sedang 1–3; tinggi > 3"],
        ['Pielou', "E = H' / ln S. Rendah ≤ 0,3; sedang 0,3–0,6; tinggi > 0,6"], ['Margalef', 'Dmg = (S − 1) / ln N. Rendah < 2,5; sedang 2,5–4; tinggi > 4'],
        ['Sørensen', 'IS = 2c / (a + b) × 100%'], ['Morisita-Horn', 'C = 2 Σ aᵢbᵢ / [(dₐ + d_b) Nₐ N_b], d = Σ n² / N²'], ['Struktur tegakan', 'N/ha per kelas diameter = Σ (n per tingkat ÷ luas sampel tingkat)']]).forEach(function (x) {
        out.push(para('<b>' + x[0] + ':</b> ' + x[1], { after: 60, align: D.AlignmentType.LEFT }));
      });
      out.push(h(2, T('Rujukan', 'References')));
      // Judul rujukan berbahasa Indonesia tetap judul aslinya; versi Inggris menambah terjemahan dalam kurung siku.
      [T('BSN. 2011. SNI 7724:2011 Pengukuran dan penghitungan cadangan karbon: pengukuran lapangan untuk penaksiran cadangan karbon hutan. Badan Standardisasi Nasional.',
        'BSN. 2011. SNI 7724:2011 Pengukuran dan penghitungan cadangan karbon: pengukuran lapangan untuk penaksiran cadangan karbon hutan [Measurement and calculation of carbon stocks: field measurement for estimating forest carbon stocks]. Jakarta: Badan Standardisasi Nasional (National Standardization Agency of Indonesia).'),
        'Curtis JT, McIntosh RP. 1951. An upland forest continuum in the prairie-forest border region of Wisconsin. Ecology 32: 476–496.',
        'Horn HS. 1966. Measurement of "overlap" in comparative ecological studies. American Naturalist 100: 419–424.',
        'IUCN. 2012. IUCN Red List Categories and Criteria: Version 3.1. Second edition. Gland: IUCN.',
        'Magurran AE. 2004. Measuring Biological Diversity. Oxford: Blackwell.',
        'Margalef R. 1958. Information theory in ecology. General Systems 3: 36–71.',
        'Mueller-Dombois D, Ellenberg H. 1974. Aims and Methods of Vegetation Ecology. New York: Wiley.',
        'Pielou EC. 1966. The measurement of diversity in different types of biological collections. Journal of Theoretical Biology 13: 131–144.',
        'Shannon CE, Weaver W. 1949. The Mathematical Theory of Communication. Urbana: University of Illinois Press.',
        T('Soerianegara I, Indrawan A. 2005. Ekologi Hutan Indonesia. Bogor: Fakultas Kehutanan IPB.', 'Soerianegara I, Indrawan A. 2005. Ekologi Hutan Indonesia [Indonesian Forest Ecology]. Bogor: Faculty of Forestry, IPB University.'),
        'Sørensen T. 1948. A method of establishing groups of equal amplitude in plant sociology. Biologiske Skrifter 5: 1–34.'].forEach(function (r) {
        out.push(new D.Paragraph({ children: runs(r, { size: SMALL + 2 }), indent: { left: 360, hanging: 360 }, spacing: { after: 60 } }));
      });
      return out;
    }

    // ---------- Susun dokumen ----------
    var groups;
    if (o.scope === 'all') groups = [R.results[0]];
    else {
      groups = R.results.filter(function (g) { return g.group.dim === o.scope && (!o.units || o.units.indexOf(g.group.code) >= 0); });
      if (o.includeAll) groups.unshift(R.results[0]);
    }
    var DOPT = { day: 'numeric', month: 'long', year: 'numeric' }, dt = o.date ? new Date(o.date) : new Date();
    var t = R.totals, today = en ? I18N.date(dt, DOPT, 'en') : dt.toLocaleDateString('id-ID', DOPT);
    var unitNames = groups.filter(function (g) { return g.group.dim !== 'all'; }).map(function (g) { return tm(g.group.name); }).join(', ');
    var pn = function (n, one, many) { return n + ' ' + (n === 1 ? one : many); };
    var kids = [
      new D.Paragraph({ heading: D.HeadingLevel.TITLE, children: runs(o.title) }),
      para(en
        ? 'Data source: ' + (o.fileName || '-') + ' · ' + pn(t.rows, 'row', 'rows') + ' · ' + pn(t.plots, 'plot', 'plots') + ' · ' + pn(t.lokasi, 'site', 'sites') + ' · ' + pn(t.strata, 'stratum', 'strata') + ' · ' + t.species + ' species'
        : 'Sumber data: ' + (o.fileName || '-') + ' · ' + t.rows + ' baris · ' + t.plots + ' plot · ' + t.lokasi + ' lokasi · ' + t.strata + ' stratum · ' + t.species + ' spesies', { size: SMALL + 2, align: D.AlignmentType.LEFT, after: 40 }),
      para(en
        ? 'Scope: ' + (o.scope === 'all' ? 'all data' : 'by ' + (o.scope === 'lokasi' ? 'site' : o.scope) + ' (' + unitNames + ')')
        : 'Cakupan: ' + (o.scope === 'all' ? 'semua data' : 'per ' + o.scope + ' (' + unitNames + ')'), { size: SMALL + 2, align: D.AlignmentType.LEFT, after: 40 }),
      para(en
        ? 'Calculated automatically with EBONI ' + (o.version || '') + ' on ' + today + '. Every figure can be traced back to the raw data through the EBONI XLSX file produced from the same data.'
        : 'Dihitung otomatis dengan EBONI ' + (o.version || '') + ' pada ' + today + '. Setiap angka dapat ditelusuri ke data mentah melalui file XLSX EBONI dari data yang sama.', { size: SMALL + 2, color: '555555', align: D.AlignmentType.LEFT, after: 240 })
    ];
    groups.forEach(function (g, i) { unit(g, i).forEach(function (x) { kids.push(x); }); });
    var num = groups.length;
    if (o.sections.sim) { var sim = similarity(num + 1); if (sim.length) { num++; sim.forEach(function (x) { kids.push(x); }); } }
    if (o.sections.met) method(num + 1).forEach(function (x) { kids.push(x); });

    var hs = function (size, before, after) { return { run: { font: FONT, size: size, bold: true, color: '000000' }, paragraph: { spacing: { before: before, after: after }, keepNext: true, keepLines: true } }; };
    var docRun = { font: FONT, size: BODY };
    if (en) docRun.language = { value: 'en-US' }; // 'id' tanpa w:lang seperti dev-06
    return new D.Document({
      creator: 'EBONI ' + (o.version || ''), title: o.title, description: T('Lampiran hasil analisis vegetasi (EBONI)', 'Appendix of vegetation analysis results (EBONI)'),
      styles: {
        default: {
          document: { run: docRun },
          title: { run: { font: FONT, size: 34, bold: true, color: '05472A' }, paragraph: { spacing: { before: 0, after: 160 }, keepNext: true } },
          heading1: hs(28, 240, 120), heading2: hs(24, 220, 100), heading3: { run: { font: FONT, size: 21, bold: true, italics: false, color: '05472A' }, paragraph: { spacing: { before: 180, after: 80 }, keepNext: true, keepLines: true } }
        },
        paragraphStyles: [{ id: 'Caption', name: 'Caption', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: FONT, size: CAP, color: '000000' }, paragraph: { spacing: { before: 120, after: 60 } } }]
      },
      sections: [{
        properties: { page: { size: { width: 11906, height: 16838, orientation: o.landscape ? D.PageOrientation.LANDSCAPE : D.PageOrientation.PORTRAIT }, margin: { top: 1418, bottom: 1418, left: 1418, right: 1418 } } },
        footers: { default: new D.Footer({ children: [new D.Paragraph({ alignment: D.AlignmentType.RIGHT, children: [
          new D.TextRun({ text: o.title + T(' · halaman ', ' · page '), size: 16, color: '777777', font: FONT }), new D.TextRun({ children: [D.PageNumber.CURRENT], size: 16, color: '777777', font: FONT }),
          new D.TextRun({ text: T(' dari ', ' of '), size: 16, color: '777777', font: FONT }), new D.TextRun({ children: [D.PageNumber.TOTAL_PAGES], size: 16, color: '777777', font: FONT })] })] }) },
        children: kids
      }]
    });
  }

  return { build: build, DEFAULTS: DEFAULTS, DEFAULTS_EN: DEFAULTS_EN };
});
