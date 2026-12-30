/*!
 * EBONI — onboarding.js : tur panduan dwibahasa (Indonesia / English). v0.0 dev-07
 *
 * Tombol "?" di samping tombol mode terang/gelap membuka tur. Tur juga muncul sekali pada kunjungan pertama.
 * Urutan mengikuti alur kerja: kenali EBONI → muat data → atur parameter plot → unduh XLSX → buat laporan
 * → mode terang/gelap → bahasa → selesai. Setiap langkah menyorot bagian aplikasi yang dimaksud.
 * dev-07: bahasa tur mengikuti bahasa global aplikasi (EBONI_I18N, tombol ID | EN di bilah atas); kartu yang
 * sedang terbuka digambar ulang saat bahasa diganti. Status "sudah dilihat" disimpan di localStorage (eboni.tour).
 */
(function () {
  'use strict';
  var KEY_SEEN = 'eboni.tour', TOUR_VER = '1', I18N = window.EBONI_I18N;
  var $ = function (id) { return document.getElementById(id); };
  function store(k, v) { try { if (v === undefined) return localStorage.getItem(k); localStorage.setItem(k, v); } catch (e) { return null; } }

  function curLang() { return I18N && I18N.lang === 'en' ? 'en' : 'id'; }
  var lang = curLang();

  // ---------- teks ----------
  var UI = {
    id: { btn: 'Panduan penggunaan', step: 'Langkah', of: 'dari', prev: 'Kembali', next: 'Lanjut', done: 'Selesai', skip: 'Lewati', close: 'Tutup panduan' },
    en: { btn: 'User guide', step: 'Step', of: 'of', prev: 'Back', next: 'Next', done: 'Finish', skip: 'Skip', close: 'Close guide' }
  };
  var COLS = '<code>plot_id</code>, <code>lokasi</code>, <code>stratum</code>, <code>nama_ilmiah</code>, <code>famili</code>, <code>dbh_cm</code>, <code>height_m</code>';
  var STEPS = [
    { id: 'welcome',
      id_: { t: 'Selamat datang di EBONI', b: '<p>EBONI menghitung <b>INP</b>, <b>Shannon-Wiener</b>, <b>Pielou</b>, <b>Margalef</b>, dan <b>Sørensen/Morisita-Horn</b> dari satu file CSV inventarisasi, lalu menyiapkan <b>XLSX berumus</b> dan <b>laporan Word</b>.</p><p>Panduan singkat ini memandu 6 langkah utama. Semua perhitungan berjalan di browser Anda: <b>data tidak dikirim ke mana pun</b>.</p><p class="ob-note">Ganti bahasa seluruh aplikasi (Indonesia / English) dengan tombol <b>ID | EN</b> di bilah atas.</p>' },
      en: { t: 'Welcome to EBONI', b: '<p>EBONI computes the <b>Importance Value Index (IVI)</b>, <b>Shannon-Wiener</b>, <b>Pielou</b>, <b>Margalef</b> and <b>Sørensen/Morisita-Horn</b> from a single inventory CSV, then prepares a <b>formula-based XLSX</b> and a <b>Word report</b>.</p><p>This short guide walks you through 6 main steps. Everything runs in your browser: <b>your data is never uploaded</b>.</p><p class="ob-note">Switch the language of the whole tool (Indonesian / English) with the <b>ID | EN</b> button in the top bar.</p>' } },
    { id: 'data', target: 'drop', action: 'sample',
      id_: { t: 'Muat data', b: '<p>Klik <b>Coba data contoh</b> untuk melihat EBONI bekerja dengan dataset dummy, atau <b>Pilih file CSV</b> / tarik file Anda ke kotak ini.</p><p>File Anda <b>wajib</b> memiliki 7 kolom: ' + COLS + '. Bila ada kolom wajib yang hilang atau nilainya tidak sesuai, EBONI menampilkan <b>pesan kesalahan</b> dan analisis tidak dijalankan.</p><p class="ob-note">Belum yakin formatnya? Klik <b>Unduh template CSV</b>, lalu isi dengan data Anda.</p>', a: 'Coba data contoh sekarang' },
      en: { t: 'Load your data', b: '<p>Click <b>Try sample data</b> to see EBONI work on a dummy dataset, or <b>Choose CSV file</b> / drop your file into this box.</p><p>Your file <b>must</b> contain 7 columns: ' + COLS + '. If a required column is missing or its values are invalid, EBONI shows an <b>error message</b> and does not run the analysis.</p><p class="ob-note">Not sure about the format? Click <b>Download CSV template</b> and fill it in.</p>', a: 'Load sample data now' } },
    { id: 'param', target: 'paramBox', open: 'paramBox',
      id_: { t: 'Atur parameter plot sesuai data Anda', b: '<p>Samakan dengan protokol lapangan Anda:</p><ol><li><b>Bentuk plot</b>: lingkaran (jari-jari), persegi (sisi), atau luas langsung (m²).</li><li><b>Ukuran plot</b> untuk semai, pancang, tiang, dan pohon.</li><li><b>Ambang DBH</b> tingkat pertumbuhan (bawaan 2 / 10 / 20 cm).</li></ol><p>Lalu klik <b>Terapkan &amp; hitung ulang</b>. Parameter yang tidak sesuai membuat kerapatan, INP, dan N/ha keliru.</p>' },
      en: { t: 'Set plot parameters to match your data', b: '<p>Match your field protocol:</p><ol><li><b>Plot shape</b>: circle (radius), square (side) or direct area (m²).</li><li><b>Plot size</b> for seedlings, saplings, poles and trees.</li><li><b>DBH thresholds</b> for growth levels (default 2 / 10 / 20 cm).</li></ol><p>Then click <b>Apply &amp; recompute</b>. Wrong parameters give wrong density, IVI and N/ha.</p>' } },
    { id: 'xlsx', target: 'btnXlsx', needsData: true,
      id_: { t: 'Unduh XLSX yang bisa ditelusuri', b: '<p>Klik <b>Unduh XLSX</b> untuk mendapatkan <b>file Excel</b> berisi data mentah dan semua hasil analisis.</p><p>Setiap angka adalah <b>rumus Excel</b> (COUNTIFS/SUMIFS) yang merujuk ke lembar data mentah, jadi perhitungannya bisa diperiksa dan diaudit sel demi sel.</p>' },
      en: { t: 'Download the traceable XLSX', b: '<p>Click <b>Download XLSX</b> to get an <b>Excel file</b> with the raw data and every analysis result.</p><p>Each number is a live <b>Excel formula</b> (COUNTIFS/SUMIFS) pointing back to the raw-data sheet, so every calculation can be checked cell by cell.</p>' } },
    { id: 'report', target: 'btnReport', needsData: true,
      id_: { t: 'Unduh laporan singkat', b: '<p>Klik <b>Laporan</b>, lalu atur isinya:</p><ul><li><b>Bahasa laporan</b>: Indonesia atau English (template bahasa Inggris dipakai otomatis).</li><li><b>Template</b>: bawaan EBONI atau template Word Anda sendiri.</li><li><b>Identitas</b>: judul, proyek, penyusun, instansi.</li><li><b>Cakupan</b>, jumlah baris tabel INP, dan grafik/peta yang disertakan.</li></ul><p>Klik <b>Buat laporan</b> untuk mengunduh file <b>.docx</b>. Saat dibuka di Word, pilih <b>Yes</b> agar daftar isi diperbarui.</p><p class="ob-note"><b>Lampiran DOCX</b> membuat tabel lampiran lengkap per lokasi/stratum, dalam bahasa lampiran yang Anda pilih.</p>' },
      en: { t: 'Download a short report', b: '<p>Click <b>Report</b> and set it up:</p><ul><li><b>Report language</b>: Indonesian or English (the English template is used automatically).</li><li><b>Template</b>: the built-in EBONI template or your own Word template.</li><li><b>Details</b>: title, project, author, organisation.</li><li><b>Scope</b>, number of IVI table rows, and which charts/maps to include.</li></ul><p>Click <b>Create report</b> to download a <b>.docx</b> file. When Word asks to update fields, choose <b>Yes</b> so the table of contents is refreshed.</p><p class="ob-note"><b>DOCX appendix</b> builds full appendix tables per site/stratum, in the appendix language you choose.</p>' } },
    { id: 'theme', target: 'btnTheme', action: 'theme',
      id_: { t: 'Mode terang / gelap', b: '<p>Tekan tombol ini untuk berganti antara <b>mode terang</b> dan <b>mode gelap</b>. Pilihan Anda diingat untuk kunjungan berikutnya.</p><p class="ob-note">Grafik yang diekspor ke laporan dan XLSX selalu memakai latar terang agar rapi saat dicetak.</p>', a: 'Coba ganti mode' },
      en: { t: 'Light / dark mode', b: '<p>Press this button to switch between <b>light</b> and <b>dark mode</b>. Your choice is remembered for next time.</p><p class="ob-note">Charts exported to reports and XLSX always use a light background so they print cleanly.</p>', a: 'Try switching' } },
    { id: 'lang', target: 'langSeg', action: 'lang',
      id_: { t: 'Bahasa: Indonesia / English', b: '<p>Tombol <b>ID | EN</b> mengganti bahasa <b>seluruh aplikasi</b>: menu, tabel, grafik, narasi otomatis, pesan QA/QC, dan panduan ini. Pilihan Anda diingat untuk kunjungan berikutnya.</p><p>File <b>XLSX</b> mengikuti bahasa aplikasi. Bahasa <b>laporan</b> dan <b>lampiran DOCX</b> bisa dipilih tersendiri di dialognya masing-masing.</p>', a: 'Switch to English' },
      en: { t: 'Language: Indonesian / English', b: '<p>The <b>ID | EN</b> button switches the language of the <b>whole tool</b>: menus, tables, charts, automatic narratives, QA/QC messages and this guide. Your choice is remembered for next time.</p><p>The <b>XLSX</b> file follows the tool language. The language of the <b>report</b> and the <b>DOCX appendix</b> can be chosen separately in their dialogs.</p>', a: 'Ganti ke Bahasa Indonesia' } },
    { id: 'end', target: 'btnTour',
      id_: { t: 'Siap dipakai', b: '<p>Itu saja. Buka panduan ini lagi kapan saja lewat tombol <b>?</b> ini.</p><p>Hasil analisis dan narasi otomatis muncul di bawah setelah data dimuat. Klik baris spesies di tabel INP untuk melihat <b>penelusuran perhitungan</b>-nya.</p>' },
      en: { t: 'You are ready', b: '<p>That is it. Reopen this guide any time with this <b>?</b> button.</p><p>Results and automatic narratives appear below once data is loaded. Click a species row in the IVI table to see its <b>calculation trace</b>.</p>' } }
  ];
  function T(s) { return lang === 'en' ? s.en : s.id_; }

  // ---------- DOM ----------
  var spot = document.createElement('div'); spot.className = 'ob-spot'; spot.setAttribute('aria-hidden', 'true');
  var dim = document.createElement('div'); dim.className = 'ob-dim'; dim.setAttribute('aria-hidden', 'true'); // lapisan redup berlubang (clip-path evenodd)
  var card = document.createElement('div'); card.className = 'ob-card'; card.setAttribute('role', 'dialog'); card.setAttribute('aria-modal', 'false'); card.setAttribute('aria-labelledby', 'obTitle');
  var idx = 0, active = false, target = null, raf = 0;

  function hasData() { var b = $('btnXlsx'); return b && !b.disabled; }
  function render() {
    lang = curLang();
    var s = STEPS[idx], t = T(s), u = UI[lang], last = idx === STEPS.length - 1;
    var dots = STEPS.map(function (_, i) { return '<span class="ob-dot' + (i === idx ? ' on' : i < idx ? ' past' : '') + '"></span>'; }).join('');
    var wait = s.needsData && !hasData() ? '<p class="ob-wait">' + (lang === 'en' ? 'This button becomes active after data is loaded (step 1).' : 'Tombol ini aktif setelah data dimuat (langkah 1).') + '</p>' : '';
    card.setAttribute('lang', lang);
    card.innerHTML =
      '<div class="ob-head"><span class="ob-count">' + (idx === 0 ? 'EBONI' : last ? '✓' : u.step + ' ' + idx + ' ' + u.of + ' ' + (STEPS.length - 2)) + '</span>' +
      '<button type="button" class="ob-x" data-act="close" aria-label="' + u.close + '">×</button></div>' +
      '<h3 id="obTitle">' + t.t + '</h3><div class="ob-body">' + t.b + wait + '</div>' +
      (t.a ? '<button type="button" class="btn sm ob-try" data-act="try">' + t.a + '</button>' : '') +
      '<div class="ob-foot"><div class="ob-dots" aria-hidden="true">' + dots + '</div>' +
      (idx === 0 ? '<button type="button" class="btn ghost sm" data-act="close">' + u.skip + '</button>' : '<button type="button" class="btn ghost sm" data-act="prev">' + u.prev + '</button>') +
      '<button type="button" class="btn primary sm" data-act="' + (last ? 'close' : 'next') + '">' + (last ? u.done : u.next) + '</button></div>';
    var tb = $('btnTour'); if (tb) { tb.title = u.btn; tb.setAttribute('aria-label', u.btn); }
  }
  function place() {
    raf = 0; if (!active) return;
    var vw = window.innerWidth, vh = window.innerHeight, m = 12, narrow = vw < 640;
    var r = target && target.getBoundingClientRect();
    if (r && r.width && r.height) {
      var pad = 6;
      spot.style.cssText = 'top:' + (r.top - pad) + 'px;left:' + (r.left - pad) + 'px;width:' + (r.width + pad * 2) + 'px;height:' + (r.height + pad * 2) + 'px';
      spot.classList.remove('ob-full');
      var x1 = r.left - pad, y1 = r.top - pad, x2 = r.right + pad, y2 = r.bottom + pad;
      dim.style.clipPath = 'polygon(evenodd, 0 0, 100% 0, 100% 100%, 0 100%, 0 0, ' + x1 + 'px ' + y1 + 'px, ' + x2 + 'px ' + y1 + 'px, ' + x2 + 'px ' + y2 + 'px, ' + x1 + 'px ' + y2 + 'px, ' + x1 + 'px ' + y1 + 'px)';
    } else { spot.style.cssText = ''; spot.classList.add('ob-full'); dim.style.clipPath = 'none'; }
    card.classList.toggle('ob-sheet', narrow);
    if (narrow) { card.style.left = card.style.top = ''; return; }
    var cw = card.offsetWidth, ch = card.offsetHeight, top, left;
    if (!r || !r.width) { top = (vh - ch) / 2; left = (vw - cw) / 2; }
    else {
      top = r.bottom + 14 + ch < vh - m ? r.bottom + 14 : r.top - 14 - ch > m ? r.top - 14 - ch : Math.max(m, vh - ch - m);
      left = Math.min(Math.max(m, r.left + r.width / 2 - cw / 2), vw - cw - m);
      if (r.width > vw * 0.5) left = Math.min(Math.max(m, r.left), vw - cw - m); // target lebar: rata kiri dengan target
    }
    card.style.top = Math.max(m, top) + 'px'; card.style.left = left + 'px';
  }
  function schedule() { if (!raf) raf = requestAnimationFrame(place); }
  function go(i) {
    idx = Math.max(0, Math.min(STEPS.length - 1, i));
    var s = STEPS[idx];
    if (s.open && $(s.open)) $(s.open).open = true;
    target = s.target ? $(s.target) : null;
    render();
    if (target) {
      var r = target.getBoundingClientRect(), topbar = document.querySelector('.topbar'), tb = topbar ? topbar.offsetHeight : 0;
      var narrow = window.innerWidth < 640; // ponsel: kartu di bawah, jadi target digeser ke atas
      if (narrow && target.closest('.topbar')) { /* tombol di bilah atas selalu terlihat */ }
      else if (narrow || r.top < tb || r.bottom > window.innerHeight) window.scrollTo({ top: window.scrollY + r.top - tb - (narrow ? 12 : 90), behavior: 'smooth' });
    }
    place(); setTimeout(place, 350); setTimeout(place, 700);
    var f = card.querySelector('[data-act="next"],[data-act="close"].btn.primary'); if (f) f.focus({ preventScroll: true });
  }
  function open(at) {
    if (active) return go(at || 0);
    active = true; document.body.appendChild(dim); document.body.appendChild(spot); document.body.appendChild(card);
    document.documentElement.classList.add('ob-on');
    window.addEventListener('resize', schedule); window.addEventListener('scroll', schedule, true); document.addEventListener('keydown', onKey);
    go(at || 0);
  }
  function close() {
    if (!active) return; active = false; store(KEY_SEEN, TOUR_VER);
    dim.remove(); spot.remove(); card.remove(); document.documentElement.classList.remove('ob-on');
    window.removeEventListener('resize', schedule); window.removeEventListener('scroll', schedule, true); document.removeEventListener('keydown', onKey);
    var tb = $('btnTour'); if (tb) tb.focus({ preventScroll: true });
  }
  function onKey(e) {
    if (e.key === 'Escape') { e.preventDefault(); close(); }
    else if (e.key === 'ArrowRight' && !/INPUT|SELECT|TEXTAREA/.test(e.target.tagName)) go(idx + 1);
    else if (e.key === 'ArrowLeft' && !/INPUT|SELECT|TEXTAREA/.test(e.target.tagName)) go(idx - 1);
  }
  card.addEventListener('click', function (e) {
    var b = e.target.closest('button'); if (!b) return;
    var a = b.dataset.act;
    if (a === 'next') go(idx + 1); else if (a === 'prev') go(idx - 1); else if (a === 'close') close();
    else if (a === 'try') {
      var s = STEPS[idx];
      if (s.action === 'sample' && $('btnSample')) { $('btnSample').click(); setTimeout(function () { if (active && STEPS[idx].id === 'data') { render(); place(); } }, 600); }
      if (s.action === 'theme' && $('btnTheme')) $('btnTheme').click();
      if (s.action === 'lang' && I18N) I18N.set(I18N.lang === 'en' ? 'id' : 'en');
      setTimeout(place, 80);
    }
  });

  // ---------- tombol "?" di samping tombol tema ----------
  var theme = $('btnTheme');
  if (theme && !$('btnTour')) {
    var btn = document.createElement('button');
    btn.className = 'btn icon'; btn.id = 'btnTour'; btn.type = 'button';
    btn.innerHTML = '<svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="12" r="9.5"/><path d="M9.3 9.2a2.8 2.8 0 0 1 5.4 1c0 1.9-2.7 2.4-2.7 4.1"/><circle cx="12" cy="17.6" r=".6" fill="currentColor"/></svg>';
    btn.title = UI[lang].btn; btn.setAttribute('aria-label', UI[lang].btn);
    theme.parentNode.insertBefore(btn, theme);
    btn.addEventListener('click', function () { open(0); });
  }
  // Bahasa global berganti: perbarui label tombol "?" dan gambar ulang kartu yang sedang terbuka.
  if (I18N) I18N.onChange(function () {
    lang = curLang();
    var tb = $('btnTour'); if (tb) { tb.title = UI[lang].btn; tb.setAttribute('aria-label', UI[lang].btn); }
    if (active) { render(); place(); setTimeout(place, 80); var f = card.querySelector('[data-act="try"]') || card.querySelector('[data-act="next"],[data-act="close"].btn.primary'); if (f) f.focus({ preventScroll: true }); }
  });
  window.EBONI_TOUR = { open: open, close: close, lang: function () { return curLang(); } };

  // Kunjungan pertama: tampilkan otomatis (bisa dimatikan dengan ?tour=0 di URL)
  if (store(KEY_SEEN) !== TOUR_VER && !/[?&]tour=0\b/.test(location.search)) setTimeout(function () { open(0); }, 700);
})();
