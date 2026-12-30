/*!
 * EBONI — i18n.js : bahasa global aplikasi (Indonesia / English). v0.0 dev-07
 *
 * Satu sumber untuk: bahasa aktif, terjemahan teks statis HTML, format angka/tanggal, dan glosarium istilah.
 * Berjalan di browser (window.EBONI_I18N) maupun Node (module.exports; bahasa bawaan 'id').
 *
 * Konvensi pemakaian di modul lain:
 *   var I18N = (typeof module === 'object' && module.exports) ? require('./i18n.js') : root.EBONI_I18N;
 *   I18N.lang                    -> bahasa antarmuka saat ini ('id' | 'en')
 *   I18N.L(id, en)               -> pilih teks sesuai bahasa antarmuka
 *   I18N.Lx(lang, id, en)        -> pilih teks sesuai bahasa yang diberikan (untuk laporan/XLSX yang bahasanya bisa beda)
 *   I18N.num(x, d, lang)         -> 1.234,56 (id) | 1,234.56 (en); d = jumlah desimal (bawaan 2)
 *   I18N.date(dt, opts, lang)    -> toLocaleDateString sesuai bahasa
 *   I18N.term(s, lang)           -> istilah domain (tingkat, stratum, kategori, status IUCN, dll.) ke bahasa tujuan
 *   I18N.set(lang) / I18N.onChange(fn) / I18N.apply(root)
 *
 * Teks statis HTML: tulis teks Indonesia seperti biasa dan tambahkan terjemahan Inggris pada atribut:
 *   data-en="…"              (innerHTML)        data-en-title="…"   data-en-aria-label="…"
 *   data-en-placeholder="…"  data-en-value="…" (input tombol)
 * Teks Indonesia asli disimpan otomatis saat pertama kali diterapkan, jadi kamus tidak perlu menulis ulang versi Indonesia.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(null);
  else root.EBONI_I18N = factory(root);
})(typeof self !== 'undefined' ? self : this, function (win) {
  'use strict';
  var KEY = 'eboni.lang', listeners = [];
  function store(v) { try { if (!win || !win.localStorage) return null; if (v === undefined) return win.localStorage.getItem(KEY); win.localStorage.setItem(KEY, v); } catch (e) { return null; } }
  function norm(l) { return l === 'en' ? 'en' : 'id'; }

  // Glosarium istilah domain: kunci = istilah Indonesia baku seperti yang dipakai mesin/narasi.
  // Pencarian tidak peka huruf besar; huruf besar awal dipertahankan sesuai input.
  var TERMS = {
    // tingkat pertumbuhan
    'semai': 'seedling', 'pancang': 'sapling', 'tiang': 'pole', 'pohon': 'tree',
    'semai & pancang': 'seedlings & saplings', 'tiang & pohon': 'poles & trees',
    // stratum baku
    'hutan lahan kering': 'Dryland Forest', 'hutan rawa': 'Swamp Forest', 'hutan mangrove': 'Mangrove Forest',
    'semak/belukar': 'Shrubland', 'semak/belukar rawa': 'Swamp Shrubland', 'perkebunan campuran': 'Mixed Plantation',
    'lahan terbuka': 'Open Land', '(tanpa stratum)': '(No stratum)', '(tanpa lokasi)': '(No site)', '(tanpa famili)': '(No family)',
    // cakupan
    'seluruh area survei': 'entire survey area', 'semua lokasi': 'all sites', 'semua stratum': 'all strata', 'komunitas': 'community',
    'seluruh lokasi': 'all sites', 'lokasi': 'site', 'stratum': 'stratum',
    // kategori indeks
    'rendah': 'low', 'sedang': 'moderate', 'tinggi': 'high', 'sangat tinggi': 'very high', 'sangat rendah': 'very low',
    'tertekan': 'depressed', 'labil': 'unstable', 'stabil': 'stable',
    'rendah (tertekan)': 'low (depressed)', 'sedang (labil)': 'moderate (unstable)', 'tinggi (stabil)': 'high (stable)',
    // keputusan gabung/pisah
    'gabung': 'pool', 'pisah': 'separate', 'digabung': 'pooled', 'dipisah': 'separated',
    // IUCN (nama Indonesia → nama resmi Inggris)
    'punah': 'Extinct', 'punah di alam': 'Extinct in the Wild', 'kritis': 'Critically Endangered', 'genting': 'Endangered',
    'rentan': 'Vulnerable', 'hampir terancam': 'Near Threatened', 'risiko rendah': 'Least Concern', 'kurang data': 'Data Deficient',
    'belum dievaluasi': 'Not Evaluated',
    // P.106 & status individu
    'dilindungi': 'protected', 'tidak dilindungi': 'not protected', 'hidup': 'alive', 'mati': 'dead', 'kosong': 'empty',
    // bentuk plot
    'lingkaran': 'circle', 'persegi': 'square', 'luas langsung': 'direct area',
    // pola struktur tegakan
    'berpola j terbalik': 'follows a reverse-J pattern', 'tidak berpola j terbalik': 'does not follow a reverse-J pattern'
  };
  // Singkatan indeks/kolom yang berbeda antarbahasa (dipakai di tabel, judul kolom, XLSX)
  var ABBR = { INP: 'IVI', KR: 'RD', FR: 'RF', DR: 'RDo', K: 'D', F: 'F', D: 'Do', LBDS: 'BA' };

  function capLike(src, out) {
    if (!out) return out;
    if (src === src.toUpperCase() && /[A-Z]/.test(src)) return out.toUpperCase();
    if (src.charAt(0) === src.charAt(0).toUpperCase() && /[a-zA-Z]/.test(src.charAt(0))) return out.charAt(0).toUpperCase() + out.slice(1);
    return out;
  }

  var I = {
    lang: norm(store() || 'id'),
    TERMS: TERMS, ABBR: ABBR,
    L: function (id, en) { return I.lang === 'en' ? en : id; },
    Lx: function (lang, id, en) { return norm(lang || I.lang) === 'en' ? en : id; },
    locale: function (lang) { return norm(lang || I.lang) === 'en' ? 'en-US' : 'id-ID'; },
    num: function (x, d, lang) {
      if (x == null || x === '' || isNaN(x)) return '–';
      d = d == null ? 2 : d;
      return Number(x).toLocaleString(I.locale(lang), { minimumFractionDigits: d, maximumFractionDigits: d });
    },
    int: function (x, lang) { return x == null || isNaN(x) ? '–' : Number(x).toLocaleString(I.locale(lang), { maximumFractionDigits: 0 }); },
    date: function (dt, opts, lang) { return (dt || new Date()).toLocaleDateString(I.locale(lang), opts || {}); },
    dateTime: function (dt, opts, lang) { return (dt || new Date()).toLocaleString(I.locale(lang), opts || {}); },
    term: function (s, lang) {
      if (s == null) return s;
      if (norm(lang || I.lang) !== 'en') return s;
      var k = String(s).trim().toLowerCase(), v = TERMS[k];
      return v ? capLike(String(s).trim(), v) : s;
    },
    abbr: function (s, lang) { return norm(lang || I.lang) === 'en' && ABBR[s] ? ABBR[s] : s; },
    onChange: function (fn) { listeners.push(fn); },
    set: function (lang) {
      lang = norm(lang);
      if (lang === I.lang) return;
      I.lang = lang; store(lang);
      if (win && win.document) { win.document.documentElement.setAttribute('lang', lang); I.apply(win.document); }
      listeners.forEach(function (fn) { try { fn(lang); } catch (e) { if (win && win.console) console.error(e); } });
    },
    // Terjemahkan teks statis (atribut data-en*). Aman dipanggil berulang dan pada potongan DOM baru.
    apply: function (rootEl) {
      if (!rootEl || !rootEl.querySelectorAll) return;
      var en = I.lang === 'en';
      var ATTRS = [['data-en', null], ['data-en-title', 'title'], ['data-en-aria-label', 'aria-label'], ['data-en-placeholder', 'placeholder'], ['data-en-value', 'value']];
      ATTRS.forEach(function (pair) {
        var sel = '[' + pair[0] + ']', list = rootEl.querySelectorAll(sel);
        if (rootEl.matches && rootEl.matches(sel)) list = [rootEl].concat(Array.prototype.slice.call(list));
        Array.prototype.forEach.call(list, function (el) {
          var store = 'data-id-' + (pair[1] || 'html');
          if (pair[1] === null || !pair[1]) {
            if (!el.hasAttribute(store)) el.setAttribute(store, el.innerHTML);
            el.innerHTML = en ? el.getAttribute(pair[0]) : el.getAttribute(store);
          } else {
            if (!el.hasAttribute(store)) el.setAttribute(store, el.getAttribute(pair[1]) || '');
            var v = en ? el.getAttribute(pair[0]) : el.getAttribute(store);
            if (pair[1] === 'value') el.value = v; else el.setAttribute(pair[1], v);
          }
        });
      });
    }
  };
  if (win && win.document) {
    win.document.documentElement.setAttribute('lang', I.lang);
    var go = function () { I.apply(win.document); };
    if (win.document.readyState === 'loading') win.document.addEventListener('DOMContentLoaded', go); else go();
  }
  return I;
});
