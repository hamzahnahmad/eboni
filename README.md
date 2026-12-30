# EBONI · Every Branch Of Nature, Indexed

Aplikasi web **sumber terbuka** untuk analisis vegetasi hutan dari satu file CSV inventarisasi. Semua perhitungan berjalan **di browser pengguna**: data tidak dikirim ke server mana pun.

**Coba langsung:** https://hamzahnahmad.github.io/eboni/ · **Kode sumber:** https://github.com/hamzahnahmad/eboni

*English summary below.*

## Fitur

- **Indeks Nilai Penting (INP)** semai, pancang, tiang, pohon (KR, FR, DR) dengan koreksi plot bersarang.
- **Shannon-Wiener (H')**, **Pielou (E)**, **Margalef (Dmg)** per lokasi dan per stratum, dengan kategori dan narasi otomatis.
- **Sørensen** dan **Morisita-Horn** antar stratum untuk keputusan gabung/pisah perhitungan INP.
- **Struktur tegakan** (N/ha per kelas diameter).
- **Plot bersarang** lingkaran, persegi, atau luas langsung; **ambang DBH** semai/pancang/tiang/pohon bisa diatur (bawaan 2/10/20 cm).
- **Ekspor XLSX berumus**: setiap angka bisa ditelusuri ke data mentah.
- **Laporan dari template Word**: cover, ringkasan eksekutif, daftar isi/tabel/gambar/grafik/peta, temuan spesies & status konservasi, INP, Shannon-Wiener, Pielou, dan referensi. Template bisa diubah sendiri di Word.
- **Lampiran DOCX** dan **salin tabel ke Word** satu klik.
- Mode **terang/gelap**.
- **Dua bahasa (Indonesia / English)** untuk seluruh aplikasi: tombol **ID | EN** di bilah atas. XLSX mengikuti bahasa aplikasi; bahasa laporan Word dan lampiran DOCX dipilih di dialognya (template laporan Inggris disertakan).
- **Panduan interaktif** (tombol **?** di samping tombol tema); muncul otomatis pada kunjungan pertama.

## Cara pakai

1. Buka aplikasi di [https://hamzahnahmad.github.io/eboni/](https://hamzahnahmad.github.io/eboni/) atau unduh repositori ini lalu klik dua kali `index.html`. Tidak perlu internet atau instalasi.
2. Unggah CSV dengan kolom wajib: `plot_id, lokasi, stratum, nama_ilmiah, famili, dbh_cm, height_m`. Klik **Coba data contoh** untuk melihat contoh.
3. Atur **Parameter plot bersarang & ambang tingkat pertumbuhan** sesuai protokol lapangan.
4. Unduh **XLSX**, **Lampiran DOCX**, atau **Laporan** (dari template).

### Status konservasi (IUCN, CITES, P.106/2018)

Versi publik **tidak menyertakan pustaka status**. Pilih salah satu:

- Tambahkan kolom `iucn`, `cites`, dan/atau `p106` di CSV data; atau
- Muat **CSV pustaka** (`nama_ilmiah, famili, nama_lokal, iucn, cites, p106`) di kotak *Pustaka status konservasi*. Pustaka disimpan di browser Anda saja.

Selalu periksa status terbaru di [IUCN Red List](https://www.iucnredlist.org), [CITES Checklist](https://checklist.cites.org), dan Permen LHK P.106/2018 sebelum laporan final.

### Template laporan

- Template bawaan: [`template/EBONI_template_laporan_vegetasi.docx`](template/EBONI_template_laporan_vegetasi.docx)
- Daftar semua penanda `{{…}}`: [`template/KAMUS_PLACEHOLDER.md`](template/KAMUS_PLACEHOLDER.md)

Template memakai font **Courier Prime** (SIL Open Font License) yang **ditanam di dalam file .docx**, jadi laporan tampil benar walau font itu belum terpasang. Agar Word tetap menanamnya saat Anda mengedit template, biarkan opsi *File → Options → Save → Embed fonts in the file* tetap aktif (sudah aktif di template bawaan).

Ubah teks, cover, style, dan urutan bab di Word sesuka Anda, lalu unggah sebagai **Template saya** di dialog **Laporan**. Untuk mengganti template bawaan di repo: timpa `template/EBONI_template_laporan_vegetasi.docx`, lalu jalankan `npm run sync` di folder `tools/`. Lewat GitHub Pages, aplikasi membaca file template itu langsung, jadi versi terbaru langsung terpakai.

## Struktur repositori

| Folder | Isi |
|---|---|
| `index.html`, `css/`, `js/` | Aplikasi |
| `vendor/` | ExcelJS, docx, JSZip (lisensi di `THIRD_PARTY_NOTICES.md`) |
| `assets/` | Logo, favicon, template laporan bawaan (base64) |
| `data/` | Data contoh **fiktif** (plot persegi) |
| `template/` | Template laporan Word dan kamus penanda |
| `tools/` | Skrip Node untuk membangun ulang template dan kamus (`npm install` lalu `npm run template`) |

## Memasang salinan sendiri di GitHub Pages

Versi resmi sudah aktif di https://hamzahnahmad.github.io/eboni/. Untuk memasang salinan Anda sendiri (fork):

1. Buat repositori publik di GitHub, lalu unggah isi folder ini (atau `git push`).
2. Buka **Settings → Pages**. Pada *Build and deployment*, pilih **Deploy from a branch**, branch `main`, folder `/ (root)`, lalu **Save**.
3. Setelah beberapa menit, aplikasi tersedia di `https://<nama-akun>.github.io/<nama-repo>/`.

## Metode & rujukan utama

Curtis & McIntosh (1951); Mueller-Dombois & Ellenberg (1974); Shannon & Weaver (1949); Pielou (1966); Margalef (1958); Sørensen (1948); Horn (1966); Magurran (2004); Soerianegara & Indrawan (2005); SNI 7724:2011. Rumus lengkap ada di bagian **Metode** aplikasi dan di sheet XLSX.

## Lisensi

[MIT](LICENSE). Pustaka pihak ketiga: lihat [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md).

---

## English summary

EBONI (live: https://hamzahnahmad.github.io/eboni/) is an open-source, fully client-side web app for forest vegetation analysis from a single inventory CSV.

- It computes the Importance Value Index (IVI/INP) for seedlings, saplings, poles and trees with nested-plot correction (circular, square or area-based plots; editable DBH thresholds).
- It also computes Shannon-Wiener, Pielou, Margalef, Sørensen and Morisita-Horn indices, and stand structure.
- It exports a traceable formula-based XLSX and fills a user-editable Word report template (`{{placeholders}}`).
- An interactive guide (the **?** button) is available in Indonesian and English.
- No data leaves the browser.
- No IUCN data is bundled: users supply conservation statuses via CSV columns or their own reference list.

Licensed under MIT.
