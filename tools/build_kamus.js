/*!
 * EBONI — build_kamus.js : menulis KAMUS_PLACEHOLDER.md langsung dari js/template.js (sumber tunggal). v0.0 dev-07
 * Contoh nilai diambil dari data contoh (dataset dummy plot persegi).
 *
 * Jalankan:  node build_kamus.js <folder EBONI_app> <csv contoh> <output .md>
 * Tanpa dependensi npm.
 */
const fs = require('fs'), path = require('path');
global.self = global; global.window = global;
const [APP, CSV, OUT] = process.argv.slice(2);
if (!APP || !CSV || !OUT) { console.error('Pakai: node build_kamus.js <EBONI_app> <csv> <output.md>'); process.exit(1); }
const E = require(path.resolve(APP, 'js/engine.js')), T = require(path.resolve(APP, 'js/template.js'));
const R = E.run(fs.readFileSync(CSV, 'utf8'), { plotShape: 'square', plotSize: { Semai: 2, Pancang: 5, Tiang: 10, Pohon: 20 } }, {});
const V = T.values(R, { meta: { judul_laporan: 'Laporan Analisis Vegetasi', penyusun: 'Nama Penyusun', instansi: 'Nama Instansi', nama_proyek: 'Nama Proyek' }, version: 'v0.0 dev-07', fileName: 'contoh_dummy_plot_persegi.csv', date: '2026-12-29' });
const cell = s => String(s == null ? '' : s).replace(/\|/g, '\\|');
let md = `# Kamus penanda template laporan EBONI

Dokumen ini dibuat otomatis dari \`js/template.js\` oleh \`tools/build_kamus.js\`. Contoh nilai berasal dari data contoh (dataset dummy, plot persegi 2/5/10/20 m, tanpa pustaka status).

## Cara pakai singkat

1. Buka template di Word (bawaan EBONI atau buatan sendiri). Tulis penanda dengan kurung kurawal ganda, mis. \`{{H_komunitas}}\`.
2. **Penanda nilai** boleh di tengah kalimat. Format huruf penanda (tebal, miring, warna) dipakai untuk nilainya. Miringkan penanda nama spesies, mis. *\`{{inp_pohon_sp1}}\`*.
3. **Penanda blok** (\`tabel:\`, \`grafik:\`, \`narasi:\`, \`peta:\`, \`gambar:\`) harus **berdiri sendiri dalam satu paragraf**. Paragraf itu diganti utuh.
4. **Caption** dibuat dengan *References → Insert Caption* (label Tabel, Gambar, Grafik, atau Peta) agar penomoran dan Daftar Tabel/Gambar/Grafik/Peta otomatis. Caption tabel ditaruh **di atas** penanda tabel; caption grafik/peta/gambar **di bawah** penandanya.
5. Bila grafik tidak punya data, atau peta/gambar tidak diunggah, penanda **dan caption di bawahnya** dihapus otomatis.
6. Penanda yang tidak dikenal dibiarkan apa adanya dan dilaporkan di dialog **Laporan**.
7. Saat membuka hasil di Word, pilih **Yes/Ya** bila Word bertanya soal memperbarui field, agar Daftar Isi/Tabel/Grafik terisi. Atau tekan Ctrl+A lalu F9.

8. **Bahasa laporan** (Indonesia/English) dipilih di dialog **Laporan**. Penanda sama untuk kedua bahasa; nilai, tabel, grafik, narasi, dan keterangan tabel ditulis dalam bahasa yang dipilih (contoh nilai di bawah dalam bahasa Indonesia; dalam bahasa Inggris mis. \`{{pola_struktur}}\` = "does not follow a reverse-J pattern", \`{{bentuk_plot}}\` = "square nested plot", angka 1,234.56). Template bahasa Inggris bawaan (\`EBONI_vegetation_report_template_EN.docx\`) memakai label caption Table, Figure, Chart, dan Map. Bahasa dokumen Word (pemeriksa ejaan) ikut disesuaikan.

Penulisan dengan spasi (\`{{ H_komunitas }}\`) juga dikenali. Penanda tidak peka huruf besar/kecil pada bagian jenis (\`Tabel:\` = \`tabel:\`), tetapi nama nilai harus persis seperti di bawah.

## 1. Penanda nilai

| Penanda | Kelompok | Keterangan | Contoh nilai |
|---|---|---|---|
`;
T.KAMUS.forEach(k => { md += `| \`{{${k.key}}}\` | ${cell(k.group)} | ${cell(k.desc)} | ${cell(V[k.key])} |\n`; });
md += `
## 2. Penanda tabel (paragraf sendiri)

Tabel memakai header hitam, garis tepi tipis, dan baris header yang berulang di halaman berikutnya. Sebuah paragraf *Keterangan* kecil ditambahkan di bawah tabel.

| Penanda | Isi |
|---|---|
`;
Object.keys(T.TABEL).forEach(k => { md += `| \`{{tabel:${k}}}\` | ${cell(T.TABEL[k])} |\n`; });
md += `
Opsi jumlah baris untuk tabel INP: \`{{tabel:inp_pohon|20}}\` (20 teratas) atau \`{{tabel:inp_pohon|semua}}\`. Tanpa opsi, jumlah baris mengikuti pilihan di dialog **Laporan** (bawaan 10).

## 3. Penanda grafik (paragraf sendiri)

| Penanda | Isi |
|---|---|
`;
Object.keys(T.GRAFIK).forEach(k => { md += `| \`{{grafik:${k}}}\` | ${cell(T.GRAFIK[k])} |\n`; });
md += `
## 4. Penanda narasi otomatis (paragraf sendiri)

Bila ingin narasi buatan EBONI (bukan kalimat sendiri), tulis penanda ini sebagai satu paragraf. Format paragraf dan huruf penanda dipakai untuk narasinya; nama spesies otomatis dimiringkan.

| Penanda | Isi |
|---|---|
`;
Object.keys(T.NARASI).forEach(k => { md += `| \`{{narasi:${k}}}\` | ${cell(T.NARASI[k])} |\n`; });
md += `
## 5. Peta dan gambar unggahan (paragraf sendiri)

| Penanda | Isi |
|---|---|
| \`{{peta:nama_bebas}}\` | Peta (PNG/JPG) yang diunggah di dialog **Laporan**. Lebarnya mengikuti lebar halaman. |
| \`{{gambar:nama_bebas}}\` | Foto/ilustrasi (PNG/JPG), mis. dokumentasi lapangan. Lebarnya 80% lebar halaman. |

Nama setelah titik dua bebas (huruf kecil, angka, garis bawah). Setiap penanda mendapat tombol unggah sendiri di dialog.
`;
fs.writeFileSync(OUT, md);
console.log('ok', OUT, T.KAMUS.length + ' nilai, ' + Object.keys(T.TABEL).length + ' tabel, ' + Object.keys(T.GRAFIK).length + ' grafik, ' + Object.keys(T.NARASI).length + ' narasi');
