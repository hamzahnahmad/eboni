/*!
 * EBONI — sync_template.js : menanam template laporan .docx terbaru ke aplikasi. v0.0 dev-07
 *
 * Jalankan setiap kali template Word diedit (atau klik dua kali "perbarui_template.cmd"):
 *   node sync_template.js <template .docx> <folder EBONI_app> [url relatif template dari index.html]
 *
 * Hasil: <EBONI_app>/assets/template_laporan.js berisi
 *   window.EBONI_TEMPLATE_INFO = { file, url, saved, size }   -> dipakai dialog "Laporan"
 *   window.EBONI_TEMPLATE_DOCX = "<base64>"                    -> salinan tertanam (untuk file://)
 * Bila aplikasi dibuka lewat http(s) (GitHub Pages / server lokal), EBONI membaca file .docx di `url`
 * secara langsung, jadi template terbaru langsung terpakai; salinan tertanam hanya cadangan.
 * dev-07: template berbahasa Inggris (nama file berakhiran _EN.docx, atau opts.lang = 'en') ditanam terpisah di
 *   <EBONI_app>/assets/template_laporan_en.js  -> window.EBONI_TEMPLATE_INFO_EN / window.EBONI_TEMPLATE_DOCX_EN
 * Tanpa dependensi npm.
 */
const fs = require('fs'), path = require('path');

function embed(docxBuf, appDir, opts) {
  opts = opts || {};
  if (!Buffer.isBuffer(docxBuf) || docxBuf.readUInt32LE(0) !== 0x04034b50) throw new Error('Bukan file .docx (zip) yang valid');
  if (docxBuf.indexOf('word/document.xml') < 0) throw new Error('File .docx tidak memuat word/document.xml');
  const file = opts.file || 'EBONI_template_laporan_vegetasi.docx';
  const en = opts.lang ? opts.lang === 'en' : /_EN\.docx$/i.test(file), sfx = en ? '_EN' : '';
  const info = { file: file, url: opts.url == null ? '../template_laporan/' + file : opts.url, saved: (opts.mtime || new Date()).toISOString(), size: docxBuf.length };
  const js = '/* EBONI v0.0 dev-07 — template laporan bawaan. Dibuat oleh tools/sync_template.js dari ' + file + '. Jangan diedit manual. */\n' +
    'window.EBONI_TEMPLATE_INFO' + sfx + ' = ' + JSON.stringify(info) + ';\n' +
    'window.EBONI_TEMPLATE_DOCX' + sfx + ' = "' + docxBuf.toString('base64') + '";\n';
  const out = path.join(appDir, 'assets', en ? 'template_laporan_en.js' : 'template_laporan.js');
  fs.mkdirSync(path.dirname(out), { recursive: true });
  fs.writeFileSync(out, js);
  return { out: out, info: info };
}
module.exports = { embed: embed };

if (require.main === module) {
  const [DOCX, APP, URL] = process.argv.slice(2);
  if (!DOCX || !APP) { console.error('Pakai: node sync_template.js <template.docx> <EBONI_app> [url]'); process.exit(1); }
  if (/^~\$/.test(path.basename(DOCX))) { console.error('Itu file kunci Word (~$…), bukan template.'); process.exit(1); }
  const st = fs.statSync(DOCX);
  const r = embed(fs.readFileSync(DOCX), APP, { file: path.basename(DOCX), url: URL, mtime: st.mtime });
  console.log('Template ditanam:', r.out);
  console.log('  sumber :', path.resolve(DOCX), '(' + Math.round(st.size / 1024) + ' KB, disimpan ' + st.mtime.toLocaleString('id-ID') + ')');
}
