/*!
 * EBONI — report.js : lampiran laporan format DOCX (Word) yang bisa diatur. v0.0 dev-06
 * Memakai pustaka "docx" (MIT, vendor/docx.min.js). Bisa dijalankan di browser dan Node (untuk pengujian).
 * Cakupan: semua data, per lokasi, atau per stratum. Isi bagian dipilih pengguna.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./engine.js'), require('./narrative.js'));
  else root.EBONI_REPORT = factory(root.EBONI_ENGINE, root.EBONI_NARRATIVE);
})(typeof self !== 'undefined' ? self : this, function (E, N) {
  'use strict';
  var FONT = 'Arial';
  var BODY = 21, SMALL = 17, CAP = 19; // setengah-poin: 10,5 pt · 8,5 pt · 9,5 pt
  var LEVEL_DEF = function (P, L) { return E.levelCriteria(P, L, true) + '; sub-plot ' + E.plotDesc(P, L, 0); };
  var DEFAULTS = {
    title: 'Lampiran Hasil Analisis Vegetasi', prefix: 'L-', scope: 'all', units: null, includeAll: false,
    sections: { find: true, idx: true, inp: true, div: true, str: true, sim: true, rte: true, spp: false, met: true },
    topN: 10, charts: true, narr: true, landscape: false, lang: 'id', fileName: '', version: '', images: {}
  };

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
    var P = R.params, LEVELS = E.LEVELS, images = o.images || {};
    var W = o.landscape ? 16838 - 2 * 1418 : 11906 - 2 * 1418; // lebar isi (DXA), margin 2,5 cm
    var nT = 0, nF = 0;
    var f = function (x, d) { return E.fmt(x, d == null ? 2 : d); };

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
        children: [new D.TextRun({ text: (label || kind) + ' ' + o.prefix + num + '. ', bold: true, font: FONT, size: CAP })].concat(runs(text, { size: CAP })) });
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
    function where(g) { return g.group.dim === 'all' ? 'seluruh lokasi' : g.group.name; }
    function unit(g, idx) {
      var out = [], s = o.sections;
      var head = g.group.dim === 'all' ? 'Semua data' : (g.group.dim === 'lokasi' ? 'Lokasi ' : 'Stratum ') + g.group.name;
      out.push(h(1, (idx + 1) + '. ' + head, { pageBreak: idx > 0 }));
      var ctx = g.nPlot + ' plot · ' + (g.group.dim === 'stratum' ? 'lokasi: ' + g.lokasi.join(', ') : 'stratum: ' + g.strata.join(', ')) + ' · ' + g.overall.S + ' spesies · ' + g.overall.N + ' individu hidup';
      out.push(para(ctx, { size: SMALL, color: '555555', align: D.AlignmentType.LEFT, after: 160 }));
      var sec = 0, n2 = function (t) { sec++; return h(2, (idx + 1) + '.' + sec + ' ' + t); };

      if (s.find) {
        var F = E.findings(R, g.group.field, g.group.criteria);
        out.push(n2(o.lang === 'en' ? 'Plant findings summary' : 'Ringkasan temuan tumbuhan'));
        out.push(caption('Tabel', N.findingsCaption(placeName(g), o.lang), o.lang === 'en' ? 'Table' : 'Tabel'));
        out.push(table(N.FIND_COLS[o.lang].map(function (c) { return { h: c, w: 1, align: 'l' }; }), [N.FIND_KEYS.map(function (k) { return { t: F[k], b: true }; })], { size: BODY - 2 }));
        out.push(spacer());
        out.push(para(N.findingsText(F, o.lang), { after: 160 }));
      }
      if (s.idx) {
        out.push(n2('Ringkasan indeks komunitas per tingkat pertumbuhan'));
        out.push(caption('Tabel', 'Kekayaan, kerapatan, dan indeks keanekaragaman per tingkat pertumbuhan di ' + where(g)));
        var rows = LEVELS.map(function (L) {
          var l = g.levels[L];
          return l.S ? [L, l.S, l.N, f(l.Ktot, 1), f(l.H, 3), l.Hcat, f(l.E, 3), l.Ecat, f(l.Dmg, 3), l.Dmgcat] : [L, 0, 0, '–', '–', '–', '–', '–', '–', '–'];
        });
        var ov = g.overall;
        rows.push(rowsTotal(['Komunitas', ov.S, ov.N, '', f(ov.H, 3), ov.Hcat, f(ov.E, 3), ov.Ecat, f(ov.Dmg, 3), ov.Dmgcat]));
        out.push(table([{ h: 'Tingkat', w: 1.25 }, { h: 'S', w: .6, align: 'c' }, { h: 'N', w: .7, align: 'c' }, { h: 'K (ind/ha)', w: 1.05, align: 'r' }, { h: "H'", w: .8, align: 'r' }, { h: "Kategori H'", w: 1.05 },
          { h: 'E', w: .8, align: 'r' }, { h: 'Kategori E', w: 1.35 }, { h: 'Dmg', w: .8, align: 'r' }, { h: 'Kategori Dmg', w: 1.05 }], rows));
        out.push(note('S = jumlah spesies; N = jumlah individu hidup; K = kerapatan; H\' = Shannon-Wiener; E = Pielou; Dmg = Margalef. Baris "Komunitas" menggabungkan semua tingkat (K tidak dijumlahkan karena luas plot tiap tingkat berbeda).'));
        var nar = narr(N.summary(g)); if (nar) out.push(nar);
      }
      if (s.inp) {
        out.push(n2('Indeks Nilai Penting (INP)'));
        LEVELS.forEach(function (L) {
          var l = g.levels[L];
          out.push(h(3, 'Tingkat ' + L.toLowerCase() + ' (' + LEVEL_DEF(P, L) + ')'));
          if (!l.S) { out.push(para('Tidak ada individu hidup tingkat ' + L.toLowerCase() + ' pada kelompok ini.', { after: 160 })); return; }
          var top = o.topN > 0 ? l.rows.slice(0, o.topN) : l.rows;
          out.push(caption('Tabel', 'Indeks Nilai Penting tingkat ' + L.toLowerCase() + ' di ' + where(g) + (top.length < l.rows.length ? ' (' + top.length + ' spesies teratas dari ' + l.rows.length + ')' : '')));
          var cols = [{ h: 'No', w: .45, align: 'c' }, { h: 'Nama ilmiah', w: 2.1, i: true }, { h: 'Famili', w: 1.7 }, { h: 'ni', w: .45, align: 'r' }, { h: 'K (ind/ha)', w: .85, align: 'r' }, { h: 'KR (%)', w: .78, align: 'r' }, { h: 'F', w: .55, align: 'r' }, { h: 'FR (%)', w: .78, align: 'r' }];
          if (l.useDR) cols.push({ h: 'D (m²/ha)', w: .8, align: 'r' }, { h: 'DR (%)', w: .78, align: 'r' });
          cols.push({ h: 'INP (%)', w: .82, align: 'r' });
          var rr = top.map(function (x, i) {
            var r = [i + 1, x.name, x.family, x.ni, f(x.K, 1), f(x.KR, 2), f(x.F, 2), f(x.FR, 2)];
            if (l.useDR) r.push(f(x.D, 3), f(x.DR, 2));
            r.push({ t: f(x.INP, 2), b: i < 3 });
            return r;
          });
          if (top.length < l.rows.length) {
            var rest = l.rows.slice(top.length), sum = function (k) { return rest.reduce(function (a, x) { return a + x[k]; }, 0); };
            var r2 = ['', { t: rest.length + ' spesies lainnya', i: false }, '', sum('ni'), f(sum('K'), 1), f(sum('KR'), 2), f(sum('F'), 2), f(sum('FR'), 2)];
            if (l.useDR) r2.push(f(sum('D'), 3), f(sum('DR'), 2));
            r2.push(f(sum('INP'), 2));
            rr.push({ opt: { fill: 'F3F3F3' }, cells: r2 });
          }
          var t2 = ['', { t: 'Total', i: false }, l.S + ' spesies', l.N, f(l.Ktot, 1), f(100, 2), f(l.Ftot, 2), f(100, 2)];
          if (l.useDR) t2.push(f(l.Dtot, 3), f(100, 2));
          t2.push(f(l.useDR ? 300 : 200, 2));
          rr.push(rowsTotal(t2));
          out.push(table(cols, rr));
          out.push(note('ni = jumlah individu; K = kerapatan; KR = kerapatan relatif; F = frekuensi; FR = frekuensi relatif' + (l.useDR ? '; D = dominansi (luas bidang dasar per hektar); DR = dominansi relatif; INP = KR + FR + DR (maks. 300%).' : '; INP = KR + FR (maks. 200%).') + ' Luas sampel ' + f(l.area, 4) + ' ha (' + g.nPlot + ' plot).'));
          var nr = narr(N.inp(g, L)); if (nr) out.push(nr);
          figure(g.group.code + '_' + L, 'Spesies dengan INP tertinggi tingkat ' + L.toLowerCase() + ' di ' + where(g)).forEach(function (x) { out.push(x); });
        });
      }
      if (s.div && o.narr) {
        out.push(n2('Keanekaragaman, kekayaan, dan kemerataan jenis'));
        [["Shannon-Wiener (H')", N.shannon(g)], ['Margalef (Dmg)', N.margalef(g)], ['Pielou (E)', N.pielou(g)]].forEach(function (x) {
          if (x[1]) out.push(para('<b>' + x[0] + '.</b> ' + x[1], { after: 120 }));
        });
        if (g.group.dim === 'all') ['stratum', 'lokasi'].forEach(function (dim) {
          figure('sum_' + dim + '_H', "Indeks Shannon-Wiener (H') per tingkat pertumbuhan dan per " + dim, .8).forEach(function (x) { out.push(x); });
        });
      }
      if (s.str) {
        out.push(n2('Struktur tegakan'));
        out.push(caption('Tabel', 'Sebaran kelas diameter (individu per hektar, dikoreksi luas plot bersarang) di ' + where(g)));
        var tot = g.diamTot, sr = g.diam.map(function (d) {
          return [d.label, d.nByLevel.Pancang, d.nByLevel.Tiang, d.nByLevel.Pohon, f(d.nha, 1), f(d.ba, 3), f(tot.nha ? d.nha / tot.nha * 100 : 0, 1)];
        });
        sr.push(rowsTotal(['Total', g.diam.reduce(function (a, d) { return a + d.nByLevel.Pancang; }, 0), g.diam.reduce(function (a, d) { return a + d.nByLevel.Tiang; }, 0), g.diam.reduce(function (a, d) { return a + d.nByLevel.Pohon; }, 0), f(tot.nha, 1), f(tot.ba, 3), f(100, 1)]));
        out.push(table([{ h: 'Kelas DBH (cm)', w: 1.2 }, { h: 'n pancang', w: 1, align: 'r' }, { h: 'n tiang', w: 1, align: 'r' }, { h: 'n pohon', w: 1, align: 'r' }, { h: 'N/ha', w: 1, align: 'r' }, { h: 'LBDS (m²/ha)', w: 1.1, align: 'r' }, { h: '% N/ha', w: .9, align: 'r' }], sr));
        out.push(note('n = individu hidup ber-DBH yang tercatat; N/ha = Σ (n per tingkat ÷ luas sampel tingkat tersebut); LBDS = luas bidang dasar.'));
        var ns = narr(N.structure(g)); if (ns) out.push(ns);
        figure('dia_' + g.group.code, 'Sebaran kelas diameter (N/ha) di ' + where(g), .8).forEach(function (x) { out.push(x); });
      }
      if (s.rte || s.spp) {
        var list = R.speciesList.filter(function (x) { return !g.group.field || (g.group.field === 'lokasi' ? x.byLokasi[g.group.criteria] : x.byStratum[g.group.criteria]); });
        var iucnCell = function (x) { var c = N.IUCN[x.iucn]; return c ? { t: x.iucn, fill: c.bg.slice(1), color: c.fg.slice(1), b: true, align: 'c' } : { t: x.inLibrary ? '-' : '?', align: 'c' }; };
        if (s.rte) {
          var rte = list.filter(function (x) { return x.rte; });
          out.push(n2('Spesies dengan status konservasi (RTE)'));
          if (!rte.length) out.push(para('Tidak ditemukan spesies berstatus IUCN CR/EN/VU, Apendiks CITES, atau dilindungi P.106/2018 menurut pustaka EBONI.'));
          else {
            out.push(caption('Tabel', 'Spesies tumbuhan berstatus konservasi di ' + where(g)));
            out.push(table([{ h: 'No', w: .45, align: 'c' }, { h: 'Nama ilmiah', w: 2.3, i: true }, { h: 'Famili', w: 1.6 }, { h: 'Nama lokal', w: 1.5 }, { h: 'IUCN', w: .65, ha: 'c' }, { h: 'CITES', w: .75, align: 'c' }, { h: 'P.106/2018', w: 1.15, align: 'c' }, { h: 'Individu', w: .95, align: 'r' }],
              rte.map(function (x, i) { return [i + 1, x.name, x.family, x.nama_lokal || '-', iucnCell(x), x.citesApp ? 'App. ' + x.citesApp : '-', x.p106 === 'P' ? 'Dilindungi' : '-', x.ni]; })));
            out.push(note('IUCN: CR = Kritis, EN = Genting, VU = Rentan (warna sel mengikuti palet resmi IUCN Red List). Status dari pustaka EBONI; periksa ulang di iucnredlist.org dan checklist.cites.org sebelum laporan final.'));
          }
          var nc = narr(N.conservation(R, g.group.field, g.group.criteria)); if (nc) out.push(nc);
        }
        if (s.spp) {
          out.push(n2('Daftar spesies'));
          out.push(caption('Tabel', 'Daftar spesies tumbuhan dan jumlah individu per tingkat pertumbuhan di ' + where(g)));
          out.push(table([{ h: 'No', w: .7, align: 'c' }, { h: 'Nama ilmiah', w: 3, i: true }, { h: 'Famili', w: 2.45 }, { h: 'Nama lokal', w: 1.6 }, { h: 'IUCN', w: .95, ha: 'c' }, { h: 'CITES', w: 1.05, align: 'c' }, { h: 'Semai', w: 1.1, align: 'r' }, { h: 'Pancang', w: 1.4, align: 'r' }, { h: 'Tiang', w: 1, align: 'r' }, { h: 'Pohon', w: 1.05, align: 'r' }, { h: 'Total', w: .95, align: 'r' }],
            list.map(function (x, i) { return [i + 1, x.name, x.family, x.nama_lokal || '-', iucnCell(x), x.citesApp ? 'App. ' + x.citesApp : '-', x.byLevel.Semai || '', x.byLevel.Pancang || '', x.byLevel.Tiang || '', x.byLevel.Pohon || '', { t: x.ni, b: true }]; })));
          out.push(spacer());
        }
      }
      return out;
    }

    // ---------- Kesamaan komunitas (sekali, di akhir) ----------
    function similarity(num) {
      var out = [];
      if (!R.stratumPairs.length && !R.withinStratum.some(function (w) { return w.pairs.length; })) return out;
      out.push(h(1, num + '. Kesamaan komunitas antar stratum', { pageBreak: true }));
      out.push(para('Keputusan perhitungan INP: <b>beda stratum (tipe ekosistem) selalu dihitung terpisah</b> karena stratifikasi ditetapkan sejak desain inventarisasi. Indeks kesamaan dipakai untuk <b>stratum yang sama di lokasi berbeda</b>: boleh digabung bila IS Sørensen ≥ ' + R.pooling.IS + '%, indeks Morisita-Horn pada tingkat acuan ≥ ' + E.fmt(R.pooling.MH, 1) + ', dan setiap lokasi memiliki ≥ ' + R.pooling.minPlots + ' plot.'));
      if (R.stratumPairs.length) {
        out.push(caption('Tabel', 'Kesamaan komposisi spesies antar stratum'));
        out.push(table([{ h: 'Stratum A', w: 1.6 }, { h: 'Stratum B', w: 1.6 }, { h: 'IS (%)', w: .7, align: 'r' }, { h: 'Kategori IS', w: 1.2 }, { h: 'Tingkat acuan', w: .9 }, { h: 'MH acuan', w: .8, align: 'r' }, { h: 'Keputusan INP', w: 1 }],
          R.stratumPairs.map(function (p) { return [p.a, p.b, p.IS == null ? '–' : f(p.IS, 1), p.cat, p.primaryLevel || '–', p.primaryMH == null ? '–' : f(p.primaryMH, 2), { t: p.decision.label, b: true }]; })));
        out.push(note('IS = indeks Sørensen (kehadiran spesies, semua tingkat); MH = indeks Morisita-Horn (kelimpahan) pada tingkat tertinggi yang terisi di kedua stratum.'));
        var n1 = narr(N.sorensenStrata(R)); if (n1) out.push(n1);
      }
      var wp = []; R.withinStratum.forEach(function (w) { w.pairs.forEach(function (p) { wp.push([w.stratum, p]); }); });
      if (wp.length) {
        out.push(caption('Tabel', 'Uji gabung data stratum yang sama antar lokasi'));
        out.push(table([{ h: 'Stratum', w: 1.25 }, { h: 'Lokasi A', w: 1.3 }, { h: 'Lokasi B', w: 1.3 }, { h: 'Plot A / B', w: .85, align: 'c' }, { h: 'IS (%)', w: .65, align: 'r' }, { h: 'MH acuan', w: .8, align: 'r' }, { h: 'Keputusan', w: 1.3 }, { h: 'Alasan', w: 2.35 }],
          wp.map(function (x) { var p = x[1]; return [x[0], p.a, p.b, p.plotsA + ' / ' + p.plotsB, p.IS == null ? '–' : f(p.IS, 1), p.primaryMH == null ? '–' : f(p.primaryMH, 2), { t: p.decision.label, b: true }, p.decision.reason]; })));
        out.push(spacer());
        var n2_ = narr(N.withinStratum(R)); if (n2_) out.push(n2_);
      }
      return out;
    }

    function method(num) {
      var out = [h(1, num + '. Metode dan rujukan', { pageBreak: true })];
      out.push(h(2, 'Desain plot dan klasifikasi tingkat pertumbuhan'));
      var SH = E.PLOT_SHAPES[P.plotShape];
      out.push(para('Data dikumpulkan pada plot ' + SH.name + '. Setiap tingkat pertumbuhan diukur pada sub-plot dengan luas berbeda, sehingga kerapatan dihitung terhadap luas sampel tingkat masing-masing (luas sub-plot × jumlah plot).'));
      out.push(caption('Tabel', 'Ukuran sub-plot dan kriteria tingkat pertumbuhan'));
      out.push(table([{ h: 'Tingkat', w: .8 }, { h: 'Kriteria', w: 3.7 }, { h: SH.sizeLabel + ' (' + SH.unit + ')', w: .9, align: 'r' }, { h: 'Luas sub-plot (m²)', w: 1, align: 'r' }, { h: 'Rumus INP', w: 1.05 }],
        LEVELS.map(function (L) { return [L, E.levelCriteria(P, L), f(P.plotSize[L], 2), f(E.plotArea(P, L), 1), E.LEVEL_USES_DR[L] ? 'KR + FR + DR' : 'KR + FR']; })));
      out.push(spacer());
      out.push(h(2, 'Rumus'));
      [['Kerapatan', 'K = ni / luas sampel (ind/ha); KR = K / ΣK × 100%'], ['Frekuensi', 'F = jumlah plot ditemukan / jumlah plot; FR = F / ΣF × 100%'], ['Dominansi', 'D = Σ LBDS / luas sampel (m²/ha), LBDS = π/4 × (DBH/100)²; DR = D / ΣD × 100%'],
        ['Indeks Nilai Penting', 'INP = KR + FR + DR (tiang, pohon; maks. 300%) atau KR + FR (semai, pancang; maks. 200%)'], ['Shannon-Wiener', "H' = −Σ pi ln pi, pi = ni/N. Rendah < 1; sedang 1–3; tinggi > 3"],
        ['Pielou', "E = H' / ln S. Rendah ≤ 0,3; sedang 0,3–0,6; tinggi > 0,6"], ['Margalef', 'Dmg = (S − 1) / ln N. Rendah < 2,5; sedang 2,5–4; tinggi > 4'],
        ['Sørensen', 'IS = 2c / (a + b) × 100%'], ['Morisita-Horn', 'C = 2 Σ aᵢbᵢ / [(dₐ + d_b) Nₐ N_b], d = Σ n² / N²'], ['Struktur tegakan', 'N/ha per kelas diameter = Σ (n per tingkat ÷ luas sampel tingkat)']].forEach(function (x) {
        out.push(para('<b>' + x[0] + ':</b> ' + x[1], { after: 60, align: D.AlignmentType.LEFT }));
      });
      out.push(h(2, 'Rujukan'));
      ['BSN. 2011. SNI 7724:2011 Pengukuran dan penghitungan cadangan karbon: pengukuran lapangan untuk penaksiran cadangan karbon hutan. Badan Standardisasi Nasional.',
        'Curtis JT, McIntosh RP. 1951. An upland forest continuum in the prairie-forest border region of Wisconsin. Ecology 32: 476–496.',
        'Horn HS. 1966. Measurement of "overlap" in comparative ecological studies. American Naturalist 100: 419–424.',
        'IUCN. 2012. IUCN Red List Categories and Criteria: Version 3.1. Second edition. Gland: IUCN.',
        'Magurran AE. 2004. Measuring Biological Diversity. Oxford: Blackwell.',
        'Margalef R. 1958. Information theory in ecology. General Systems 3: 36–71.',
        'Mueller-Dombois D, Ellenberg H. 1974. Aims and Methods of Vegetation Ecology. New York: Wiley.',
        'Pielou EC. 1966. The measurement of diversity in different types of biological collections. Journal of Theoretical Biology 13: 131–144.',
        'Shannon CE, Weaver W. 1949. The Mathematical Theory of Communication. Urbana: University of Illinois Press.',
        'Soerianegara I, Indrawan A. 2005. Ekologi Hutan Indonesia. Bogor: Fakultas Kehutanan IPB.',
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
    var t = R.totals, today = new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });
    var kids = [
      new D.Paragraph({ heading: D.HeadingLevel.TITLE, children: runs(o.title) }),
      para('Sumber data: ' + (o.fileName || '-') + ' · ' + t.rows + ' baris · ' + t.plots + ' plot · ' + t.lokasi + ' lokasi · ' + t.strata + ' stratum · ' + t.species + ' spesies', { size: SMALL + 2, align: D.AlignmentType.LEFT, after: 40 }),
      para('Cakupan: ' + (o.scope === 'all' ? 'semua data' : 'per ' + o.scope + ' (' + groups.filter(function (g) { return g.group.dim !== 'all'; }).map(function (g) { return g.group.name; }).join(', ') + ')'), { size: SMALL + 2, align: D.AlignmentType.LEFT, after: 40 }),
      para('Dihitung otomatis dengan EBONI ' + (o.version || '') + ' pada ' + today + '. Setiap angka dapat ditelusuri ke data mentah melalui file XLSX EBONI dari data yang sama.', { size: SMALL + 2, color: '555555', align: D.AlignmentType.LEFT, after: 240 })
    ];
    groups.forEach(function (g, i) { unit(g, i).forEach(function (x) { kids.push(x); }); });
    var num = groups.length;
    if (o.sections.sim) { var sim = similarity(num + 1); if (sim.length) { num++; sim.forEach(function (x) { kids.push(x); }); } }
    if (o.sections.met) method(num + 1).forEach(function (x) { kids.push(x); });

    var hs = function (size, before, after) { return { run: { font: FONT, size: size, bold: true, color: '000000' }, paragraph: { spacing: { before: before, after: after }, keepNext: true, keepLines: true } }; };
    return new D.Document({
      creator: 'EBONI ' + (o.version || ''), title: o.title, description: 'Lampiran hasil analisis vegetasi (EBONI)',
      styles: {
        default: {
          document: { run: { font: FONT, size: BODY } },
          title: { run: { font: FONT, size: 34, bold: true, color: '05472A' }, paragraph: { spacing: { before: 0, after: 160 }, keepNext: true } },
          heading1: hs(28, 240, 120), heading2: hs(24, 220, 100), heading3: { run: { font: FONT, size: 21, bold: true, italics: false, color: '05472A' }, paragraph: { spacing: { before: 180, after: 80 }, keepNext: true, keepLines: true } }
        },
        paragraphStyles: [{ id: 'Caption', name: 'Caption', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: FONT, size: CAP, color: '000000' }, paragraph: { spacing: { before: 120, after: 60 } } }]
      },
      sections: [{
        properties: { page: { size: { width: 11906, height: 16838, orientation: o.landscape ? D.PageOrientation.LANDSCAPE : D.PageOrientation.PORTRAIT }, margin: { top: 1418, bottom: 1418, left: 1418, right: 1418 } } },
        footers: { default: new D.Footer({ children: [new D.Paragraph({ alignment: D.AlignmentType.RIGHT, children: [
          new D.TextRun({ text: o.title + ' · halaman ', size: 16, color: '777777', font: FONT }), new D.TextRun({ children: [D.PageNumber.CURRENT], size: 16, color: '777777', font: FONT }),
          new D.TextRun({ text: ' dari ', size: 16, color: '777777', font: FONT }), new D.TextRun({ children: [D.PageNumber.TOTAL_PAGES], size: 16, color: '777777', font: FONT })] })] }) },
        children: kids
      }]
    });
  }

  return { build: build, DEFAULTS: DEFAULTS };
});
