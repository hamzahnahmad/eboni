/*!
 * EBONI — charts.js : grafik SVG ringan tanpa dependensi.
 * Warna literal (bukan CSS var) agar SVG bisa dikonversi ke PNG untuk XLSX.
 * Palet kategorikal = 3 slot pertama palet tervalidasi (CVD-safe, semua pasangan).
 * dev-07: setiap grafik menerima opt.lang ('id' | 'en', bawaan = bahasa antarmuka EBONI_I18N.lang) untuk
 * format angka (1.234,56 vs 1,234.56) dan teks bawaan grafik (legenda KR/FR/DR -> RD/RF/RDo, INP -> IVI).
 */
(function (root) {
  'use strict';
  var C = {
    s1: '#257de0', s2: '#f47230', s3: '#00b894', s4: '#f2a600', s5: '#ee7fac', s6: '#008a17', s7: '#6a4ce2', s8: '#ec4647',
    brand: '#05472A', text: '#191919', text2: '#666666', grid: '#E8E8E8', axis: '#BDBDBD', surface: '#FFFFFF',
    seq: ['#EEF7F1', '#CFE8D8', '#A6D4B6', '#76BC91', '#469F6C', '#227F4D', '#0F6138', '#05472A']
  };
  C.cellHi = '#FFFFFF'; // teks di sel heatmap bernilai tinggi
  var SERIES = [C.s1, C.s2, C.s3, C.s4, C.s5, C.s6, C.s7, C.s8];
  // dev-04: tema grafik. Mode gelap memakai langkah warna yang sama hue-nya, digeser untuk latar gelap
  // (divalidasi dengan validate_palette.js pada permukaan #141B18). Ekspor PNG ke XLSX/DOCX selalu versi terang.
  var THEMES = {
    light: JSON.parse(JSON.stringify(C)),
    dark: { s1: '#338ced', s2: '#e76624', s3: '#00a888', s4: '#d28e05', s5: '#e24d8b', s6: '#0aac23', s7: '#9887ef', s8: '#eb6263',
      brand: '#3DB37A', text: '#E8EEEA', text2: '#A9B7AF', grid: '#26302B', axis: '#3E4A44', surface: '#141B18', cellHi: '#062A18',
      seq: ['#17231D', '#1A3527', '#1D4A33', '#21613F', '#2A7A4E', '#3B9562', '#5DB07E', '#8FD3AE'] }
  };
  var curTheme = 'light';
  function setTheme(name) {
    var t = THEMES[name] || THEMES.light; curTheme = THEMES[name] ? name : 'light';
    Object.keys(t).forEach(function (k) { C[k] = Array.isArray(t[k]) ? t[k].slice() : t[k]; });
    SERIES.splice(0, SERIES.length, C.s1, C.s2, C.s3, C.s4, C.s5, C.s6, C.s7, C.s8);
  }
  function theme() { return curTheme; }
  // Jalankan fn dengan tema terang (untuk grafik yang diekspor), lalu kembalikan tema semula.
  function withLight(fn) { var prev = curTheme; setTheme('light'); try { return fn(); } finally { setTheme(prev); } }
  var FONT = "Segoe UI, Bahnschrift, Arial, sans-serif";

  function esc(s) { return String(s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
  var I18N = root.EBONI_I18N;
  if (!I18N && typeof module === 'object' && module.exports && typeof require === 'function') { try { I18N = require('./i18n.js'); } catch (e) { I18N = null; } }
  function LG(opt) { var l = opt && opt.lang; if (l !== 'en' && l !== 'id') { var I = I18N || root.EBONI_I18N; l = I && I.lang === 'en' ? 'en' : 'id'; } return l; }
  function n2(x, d, lang) { return Number(x).toLocaleString(lang === 'en' ? 'en-US' : 'id-ID', { minimumFractionDigits: d == null ? 2 : d, maximumFractionDigits: d == null ? 2 : d }); }
  function niceStep(v) {
    var p = Math.pow(10, Math.floor(Math.log10(v))), m = v / p;
    return (m <= 1 ? 1 : m <= 2 ? 2 : m <= 2.5 ? 2.5 : m <= 5 ? 5 : 10) * p;
  }
  var _step = {};
  function niceMax(v) { // batas atas sumbu = kelipatan langkah "nice" (4 interval)
    if (!(v > 0)) v = 1;
    var s = niceStep(v / 4), top = Math.ceil(v / s - 1e-9) * s; _step[top] = s; return top;
  }
  function ticks(max) { var s = _step[max] || max / 4, o = []; for (var t = 0; t <= max + 1e-9; t += s) o.push(+t.toFixed(10)); return o; }
  function tickDec(max) { var s = _step[max] || max / 4; return Math.abs(s - Math.round(s)) < 1e-9 ? 0 : (Math.abs(s * 10 - Math.round(s * 10)) < 1e-9 ? 1 : 2); }
  function svgOpen(w, h, title) {
    return '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ' + w + ' ' + h + '" width="' + w + '" height="' + h + '" role="img" aria-label="' + esc(title || '') +
      '" font-family="' + FONT + '" style="max-width:100%;height:auto"><rect width="' + w + '" height="' + h + '" fill="' + C.surface + '"/>';
  }
  // Legenda; bila maxW diberikan, item dibungkus ke baris berikutnya (tinggi baris 18 px).
  function legendLayout(items, x, maxW) {
    var cx = x, row = 0, pos = [];
    items.forEach(function (it) {
      var w = 30 + it.label.length * 6.6;
      if (maxW && cx > x && cx + w - 12 > maxW) { cx = x; row++; }
      pos.push({ x: cx, row: row }); cx += w;
    });
    return { pos: pos, rows: row + 1 };
  }
  function legend(items, x, y, maxW) {
    var s = '', lay = legendLayout(items, x, maxW);
    items.forEach(function (it, i) {
      var cx = lay.pos[i].x, cy = y + lay.pos[i].row * 18;
      s += '<rect x="' + cx + '" y="' + (cy - 9) + '" width="12" height="12" rx="3" fill="' + it.color + '"/>' +
        '<text x="' + (cx + 17) + '" y="' + (cy + 1) + '" font-size="12" fill="' + C.text2 + '">' + esc(it.label) + '</text>';
    });
    return s;
  }
  function title(t, w) { return t ? '<text x="0" y="16" font-size="14" font-weight="600" fill="' + C.text + '">' + esc(t) + '</text>' : ''; }

  /** INP top-N, batang horizontal bertumpuk KR/FR(/DR). */
  function inpBars(rows, useDR, opt) {
    opt = opt || {};
    var lang = LG(opt), en = lang === 'en', IVI = en ? 'IVI' : 'INP';
    var top = rows.slice(0, opt.top || 10);
    var W = opt.width || 760, rowH = 26, left = 220, right = 64, head = 48;
    var H = head + top.length * rowH + 30;
    var maxV = niceMax(Math.max.apply(null, top.map(function (r) { return r.INP; }).concat([1])));
    var pw = W - left - right, sx = function (v) { return v / maxV * pw; };
    var s = svgOpen(W, H, opt.title || IVI);
    s += title(opt.title);
    var comps = en ? [{ k: 'KR', ab: 'RD', label: 'Relative density (RD)', color: C.s1 }, { k: 'FR', ab: 'RF', label: 'Relative frequency (RF)', color: C.s2 }]
      : [{ k: 'KR', ab: 'KR', label: 'Kerapatan Relatif (KR)', color: C.s1 }, { k: 'FR', ab: 'FR', label: 'Frekuensi Relatif (FR)', color: C.s2 }];
    if (useDR) comps.push(en ? { k: 'DR', ab: 'RDo', label: 'Relative dominance (RDo)', color: C.s3 } : { k: 'DR', ab: 'DR', label: 'Dominansi Relatif (DR)', color: C.s3 });
    s += legend(comps.map(function (c) { return { label: c.label, color: c.color }; }), 0, 38);
    ticks(maxV).forEach(function (t) {
      var x = left + sx(t);
      s += '<line x1="' + x + '" y1="' + (head - 4) + '" x2="' + x + '" y2="' + (head + top.length * rowH) + '" stroke="' + C.grid + '"/>' +
        '<text x="' + x + '" y="' + (head + top.length * rowH + 16) + '" font-size="11" text-anchor="middle" fill="' + C.text2 + '">' + n2(t, tickDec(maxV), lang) + '</text>';
    });
    top.forEach(function (r, i) {
      var y = head + i * rowH + 4, h = rowH - 8, x = left;
      var nm = r.name.length > 30 ? r.name.slice(0, 29) + '…' : r.name;
      s += '<text x="' + (left - 8) + '" y="' + (y + h / 2 + 4) + '" font-size="12" text-anchor="end" fill="' + C.text + '"' + (/^Indet\./.test(r.name) ? '' : ' font-style="italic"') + '>' + esc(nm) + '</text>';
      comps.forEach(function (c, ci) {
        var v = r[c.k] || 0, w = Math.max(0, sx(v) - (ci < comps.length - 1 ? 2 : 0));
        var tip = r.name + ' · ' + c.ab + ' ' + n2(v, 2, lang) + '% · ' + IVI + ' ' + n2(r.INP, 2, lang) + '%';
        s += '<rect x="' + x + '" y="' + y + '" width="' + w + '" height="' + h + '" rx="' + (ci === comps.length - 1 ? 3 : 0) + '" fill="' + c.color + '" data-tip="' + esc(tip) + '"><title>' + esc(tip) + '</title></rect>';
        x += sx(v);
      });
      s += '<text x="' + (x + 6) + '" y="' + (y + h / 2 + 4) + '" font-size="12" font-weight="600" fill="' + C.text + '">' + n2(r.INP, 1, lang) + '</text>';
    });
    s += '<line x1="' + left + '" y1="' + (head - 4) + '" x2="' + left + '" y2="' + (head + top.length * rowH) + '" stroke="' + C.axis + '"/>';
    s += '<text x="' + (left + pw / 2) + '" y="' + (H - 2) + '" font-size="11" text-anchor="middle" fill="' + C.text2 + '">' + IVI + ' (%)</text>';
    return s + '</svg>';
  }

  /** Batang vertikal berkelompok: kategori = tingkat, seri = kelompok. thresholds: garis kategori. */
  function groupedBars(cats, series, opt) {
    opt = opt || {};
    var lang = LG(opt);
    var W = opt.width || 520, H0 = opt.height || 290, left = 44, right = 10, bottom = 34;
    var legItems = series.map(function (se, i) { return { label: se.name, color: se.color || SERIES[i] }; });
    var legRows = series.length > 1 ? legendLayout(legItems, 0, W).rows : 1;
    var top = 52 + (legRows - 1) * 18, H = H0 + (legRows - 1) * 18;
    var pw = W - left - right, ph = H - top - bottom;
    var all = []; series.forEach(function (se) { se.values.forEach(function (v) { if (v != null) all.push(v); }); });
    (opt.thresholds || []).forEach(function (t) { all.push(t.v); });
    var maxV = niceMax(Math.max.apply(null, all.concat([opt.minMax || 0.0001])));
    var sy = function (v) { return top + ph - v / maxV * ph; };
    var s = svgOpen(W, H, opt.title);
    s += title(opt.title);
    if (series.length > 1) s += legend(legItems, 0, 40, W);
    ticks(maxV).forEach(function (t) {
      s += '<line x1="' + left + '" y1="' + sy(t) + '" x2="' + (W - right) + '" y2="' + sy(t) + '" stroke="' + C.grid + '"/>' +
        '<text x="' + (left - 6) + '" y="' + (sy(t) + 4) + '" font-size="11" text-anchor="end" fill="' + C.text2 + '">' + n2(t, tickDec(maxV), lang) + '</text>';
    });
    var gw = pw / cats.length, bw = Math.min(34, (gw - 16) / series.length);
    cats.forEach(function (c, ci) {
      var gx = left + ci * gw + (gw - bw * series.length) / 2;
      series.forEach(function (se, si) {
        var v = se.values[ci];
        if (v == null) return;
        var x = gx + si * bw, y = sy(v), h = Math.max(0, top + ph - y);
        var tip = (series.length > 1 ? se.name + ' · ' : '') + c + ' · ' + (opt.label || '') + ' ' + n2(v, 2, lang);
        s += '<path d="M' + (x + 1) + ' ' + (top + ph) + 'V' + (y + Math.min(4, h)) + 'q0 -' + Math.min(4, h) + ' ' + Math.min(4, h) + ' -' + Math.min(4, h) + 'H' + (x + bw - 1 - Math.min(4, h)) +
          'q' + Math.min(4, h) + ' 0 ' + Math.min(4, h) + ' ' + Math.min(4, h) + 'V' + (top + ph) + 'Z" fill="' + (se.color || SERIES[si]) + '" data-tip="' + esc(tip) + '"><title>' + esc(tip) + '</title></path>';
        if (series.length <= 2) s += '<text x="' + (x + bw / 2) + '" y="' + (y - 4) + '" font-size="10" text-anchor="middle" fill="' + C.text2 + '">' + n2(v, 2, lang) + '</text>';
      });
      s += '<text x="' + (left + ci * gw + gw / 2) + '" y="' + (H - 12) + '" font-size="12" text-anchor="middle" fill="' + C.text + '">' + esc(c) + '</text>';
    });
    (opt.thresholds || []).forEach(function (t) {
      s += '<line x1="' + left + '" y1="' + sy(t.v) + '" x2="' + (W - right) + '" y2="' + sy(t.v) + '" stroke="' + C.text2 + '" stroke-dasharray="5 4" stroke-width="1"/>' +
        '<text x="' + (left + 4) + '" y="' + (sy(t.v) - 3) + '" font-size="10" text-anchor="start" fill="' + C.text + '" stroke="' + C.surface + '" stroke-width="3" paint-order="stroke">' + esc(t.label) + '</text>';
    });
    s += '<line x1="' + left + '" y1="' + (top + ph) + '" x2="' + (W - right) + '" y2="' + (top + ph) + '" stroke="' + C.axis + '"/>';
    return s + '</svg>';
  }

  /** Batang horizontal satu seri (famili). */
  function hbar(items, opt) {
    opt = opt || {};
    var W = opt.width || 520, rowH = 24, left = 150, right = 50, head = opt.title ? 30 : 8;
    var H = head + items.length * rowH + 10;
    var maxV = niceMax(Math.max.apply(null, items.map(function (d) { return d.v; }).concat([1])));
    var pw = W - left - right;
    var s = svgOpen(W, H, opt.title) + title(opt.title);
    items.forEach(function (d, i) {
      var y = head + i * rowH + 4, h = rowH - 8, w = d.v / maxV * pw;
      var tip = d.label + ' · ' + d.v + (opt.unit ? ' ' + opt.unit : '') + (d.extra ? ' · ' + d.extra : '');
      s += '<text x="' + (left - 8) + '" y="' + (y + h / 2 + 4) + '" font-size="12" text-anchor="end" fill="' + C.text + '">' + esc(d.label.length > 22 ? d.label.slice(0, 21) + '…' : d.label) + '</text>' +
        '<rect x="' + left + '" y="' + y + '" width="' + Math.max(1, w) + '" height="' + h + '" rx="3" fill="' + C.brand + '" data-tip="' + esc(tip) + '"><title>' + esc(tip) + '</title></rect>' +
        '<text x="' + (left + w + 6) + '" y="' + (y + h / 2 + 4) + '" font-size="11" fill="' + C.text2 + '">' + d.v + '</text>';
    });
    return s + '</svg>';
  }

  /** Batang vertikal satu seri (kelas diameter). */
  function vbar(items, opt) {
    opt = opt || {};
    var W = opt.width || 520, H = opt.height || 260, left = opt.left || 40, right = 10, top = opt.title ? 36 : 14, bottom = 40;
    var lang = LG(opt), pw = W - left - right, ph = H - top - bottom, dec = opt.dec || 0, vUnit = opt.valueUnit || (lang === 'en' ? 'individuals' : 'individu');
    // opt.yMax: skala sumbu bersama untuk small multiples (perbandingan antar panel jujur)
    var maxV = niceMax(opt.yMax || Math.max.apply(null, items.map(function (d) { return d.v; }).concat([1])));
    var sy = function (v) { return top + ph - v / maxV * ph; };
    var s = svgOpen(W, H, opt.title) + title(opt.title);
    ticks(maxV).forEach(function (t) {
      s += '<line x1="' + left + '" y1="' + sy(t) + '" x2="' + (W - right) + '" y2="' + sy(t) + '" stroke="' + C.grid + '"/>' +
        '<text x="' + (left - 6) + '" y="' + (sy(t) + 4) + '" font-size="11" text-anchor="end" fill="' + C.text2 + '">' + n2(t, tickDec(maxV), lang) + '</text>';
    });
    var gw = pw / items.length, bw = Math.min(56, gw - 10);
    items.forEach(function (d, i) {
      var x = left + i * gw + (gw - bw) / 2, y = sy(d.v), h = top + ph - y;
      var tip = d.label + (opt.unit ? ' ' + opt.unit : '') + ' · ' + n2(d.v, dec, lang) + ' ' + vUnit + (d.extra ? ' · ' + d.extra : '');
      s += '<rect x="' + x + '" y="' + y + '" width="' + bw + '" height="' + Math.max(0, h) + '" rx="3" fill="' + (d.color || opt.color || C.brand) + '"' + (d.stroke ? ' stroke="' + d.stroke + '"' : '') + ' data-tip="' + esc(tip) + '"><title>' + esc(tip) + '</title></rect>' +
        '<text x="' + (x + bw / 2) + '" y="' + (y - 4) + '" font-size="' + (opt.small ? 10 : 11) + '" text-anchor="middle" fill="' + C.text2 + '">' + n2(d.v, dec, lang) + '</text>' +
        '<text x="' + (x + bw / 2) + '" y="' + (top + ph + 16) + '" font-size="' + (opt.small ? 10 : 11) + '" text-anchor="middle" fill="' + C.text + '">' + esc(d.label) + '</text>';
    });
    if (opt.xLabel) s += '<text x="' + (left + pw / 2) + '" y="' + (H - 4) + '" font-size="11" text-anchor="middle" fill="' + C.text2 + '">' + esc(opt.xLabel) + '</text>';
    s += '<line x1="' + left + '" y1="' + (top + ph) + '" x2="' + (W - right) + '" y2="' + (top + ph) + '" stroke="' + C.axis + '"/>';
    return s + '</svg>';
  }

  /** Heatmap matriks Sørensen (%), skala sekuensial satu hue. */
  function heatmap(labels, M, opt) {
    opt = opt || {};
    var lang = LG(opt);
    var n = labels.length, cell = opt.cell || (n > 20 ? 18 : n > 10 ? 26 : 46), left = opt.left || 70, top = opt.top || 70;
    var W = Math.max(left + n * cell + 10, left + 24 + 8 * 22 + 130), H = top + n * cell + 46;
    var s = svgOpen(W, H, opt.title) + title(opt.title);
    function col(v) { var i = Math.min(C.seq.length - 1, Math.floor(v / 100 * C.seq.length)); return C.seq[i]; }
    labels.forEach(function (l, i) {
      s += '<text x="' + (left - 6) + '" y="' + (top + i * cell + cell / 2 + 4) + '" font-size="' + (cell < 22 ? 9 : 11) + '" text-anchor="end" fill="' + C.text + '">' + esc(l) + '</text>';
      s += '<text transform="translate(' + (left + i * cell + cell / 2 + 3) + ',' + (top - 6) + ') rotate(-60)" font-size="' + (cell < 22 ? 9 : 11) + '" fill="' + C.text + '">' + esc(l) + '</text>';
    });
    M.forEach(function (row, i) {
      row.forEach(function (v, j) {
        var tip = labels[i] + ' × ' + labels[j] + ' · IS ' + n2(v, 1, lang) + '%';
        s += '<rect x="' + (left + j * cell + 1) + '" y="' + (top + i * cell + 1) + '" width="' + (cell - 2) + '" height="' + (cell - 2) + '" rx="2" fill="' + col(v) + '" data-tip="' + esc(tip) + '"><title>' + esc(tip) + '</title></rect>';
        if (cell >= 26) s += '<text x="' + (left + j * cell + cell / 2) + '" y="' + (top + i * cell + cell / 2 + 4) + '" font-size="' + (cell >= 40 ? 12 : 9) + '" text-anchor="middle" fill="' + (v >= 62.5 ? C.cellHi : C.text) + '">' + n2(v, 0, lang) + '</text>';
      });
    });
    // legenda skala
    var ly = top + n * cell + 20;
    s += '<text x="' + left + '" y="' + (ly + 10) + '" font-size="11" fill="' + C.text2 + '">0%</text>';
    C.seq.forEach(function (c, i) { s += '<rect x="' + (left + 24 + i * 22) + '" y="' + ly + '" width="22" height="12" fill="' + c + '"/>'; });
    s += '<text x="' + (left + 24 + C.seq.length * 22 + 4) + '" y="' + (ly + 10) + '" font-size="11" fill="' + C.text2 + '">100% (' + esc(opt.scaleLabel || (lang === 'en' ? 'Sørensen IS' : 'IS Sørensen')) + ')</text>';
    return s + '</svg>';
  }

  /** SVG string -> PNG dataURL (untuk disisipkan ke XLSX). Browser saja. */
  function svgToPng(svg, scale) {
    scale = scale || 2;
    return new Promise(function (resolve, reject) {
      var m = /viewBox="0 0 ([\d.]+) ([\d.]+)"/.exec(svg), w = m ? +m[1] : 600, h = m ? +m[2] : 300;
      var img = new Image();
      img.onload = function () {
        var cv = document.createElement('canvas'); cv.width = Math.round(w * scale); cv.height = Math.round(h * scale);
        var ctx = cv.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, cv.width, cv.height);
        ctx.drawImage(img, 0, 0, cv.width, cv.height);
        try { resolve({ dataUrl: cv.toDataURL('image/png'), width: w, height: h }); } catch (e) { reject(e); }
      };
      img.onerror = reject;
      img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg);
    });
  }

  root.EBONI_CHARTS = { inpBars: inpBars, groupedBars: groupedBars, hbar: hbar, vbar: vbar, heatmap: heatmap, svgToPng: svgToPng, COLORS: C, SERIES: SERIES, setTheme: setTheme, theme: theme, withLight: withLight };
})(typeof self !== 'undefined' ? self : this);
