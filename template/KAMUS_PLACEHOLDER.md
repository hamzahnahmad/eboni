# Kamus penanda template laporan EBONI

Dokumen ini dibuat otomatis dari `js/template.js` oleh `tools/build_kamus.js`. Contoh nilai berasal dari data contoh (dataset dummy, plot persegi 2/5/10/20 m, tanpa pustaka status).

## Cara pakai singkat

1. Buka template di Word (bawaan EBONI atau buatan sendiri). Tulis penanda dengan kurung kurawal ganda, mis. `{{H_komunitas}}`.
2. **Penanda nilai** boleh di tengah kalimat. Format huruf penanda (tebal, miring, warna) dipakai untuk nilainya. Miringkan penanda nama spesies, mis. *`{{inp_pohon_sp1}}`*.
3. **Penanda blok** (`tabel:`, `grafik:`, `narasi:`, `peta:`, `gambar:`) harus **berdiri sendiri dalam satu paragraf**. Paragraf itu diganti utuh.
4. **Caption** dibuat dengan *References → Insert Caption* (label Tabel, Gambar, Grafik, atau Peta) agar penomoran dan Daftar Tabel/Gambar/Grafik/Peta otomatis. Caption tabel ditaruh **di atas** penanda tabel; caption grafik/peta/gambar **di bawah** penandanya.
5. Bila grafik tidak punya data, atau peta/gambar tidak diunggah, penanda **dan caption di bawahnya** dihapus otomatis.
6. Penanda yang tidak dikenal dibiarkan apa adanya dan dilaporkan di dialog **Laporan**.
7. Saat membuka hasil di Word, pilih **Yes/Ya** bila Word bertanya soal memperbarui field, agar Daftar Isi/Tabel/Grafik terisi. Atau tekan Ctrl+A lalu F9.

8. **Bahasa laporan** (Indonesia/English) dipilih di dialog **Laporan**. Penanda sama untuk kedua bahasa; nilai, tabel, grafik, narasi, dan keterangan tabel ditulis dalam bahasa yang dipilih (contoh nilai di bawah dalam bahasa Indonesia; dalam bahasa Inggris mis. `{{pola_struktur}}` = "does not follow a reverse-J pattern", `{{bentuk_plot}}` = "square nested plot", angka 1,234.56). Template bahasa Inggris bawaan (`EBONI_vegetation_report_template_EN.docx`) memakai label caption Table, Figure, Chart, dan Map. Bahasa dokumen Word (pemeriksa ejaan) ikut disesuaikan.

Penulisan dengan spasi (`{{ H_komunitas }}`) juga dikenali. Penanda tidak peka huruf besar/kecil pada bagian jenis (`Tabel:` = `tabel:`), tetapi nama nilai harus persis seperti di bawah.

## 1. Penanda nilai

| Penanda | Kelompok | Keterangan | Contoh nilai |
|---|---|---|---|
| `{{judul_laporan}}` | Identitas | Judul laporan (diisi di dialog "Laporan dari template"). | Laporan Analisis Vegetasi |
| `{{sub_judul}}` | Identitas | Sub-judul laporan. |  |
| `{{nama_proyek}}` | Identitas | Nama proyek/kegiatan. | Nama Proyek |
| `{{penyusun}}` | Identitas | Nama penyusun. | Nama Penyusun |
| `{{instansi}}` | Identitas | Nama instansi/organisasi. | Nama Instansi |
| `{{tanggal}}` | Identitas | Tanggal laporan dibuat, mis. "29 Desember 2026". | 29 Desember 2026 |
| `{{bulan_tahun}}` | Identitas | Bulan dan tahun, mis. "Desember 2026". | Desember 2026 |
| `{{tahun}}` | Identitas | Tahun, mis. "2026". | 2026 |
| `{{versi_eboni}}` | Identitas | Versi EBONI yang menghitung. | v0.0 dev-07 |
| `{{nama_file_data}}` | Identitas | Nama file CSV yang dianalisis. | contoh_dummy_plot_persegi.csv |
| `{{cakupan}}` | Data | Cakupan laporan: "seluruh area survei" atau nama lokasi/stratum yang dipilih. | seluruh area survei |
| `{{daftar_lokasi}}` | Data | Daftar lokasi dalam cakupan, dipisah koma. | Konsesi Contoh |
| `{{daftar_stratum}}` | Data | Daftar stratum dalam cakupan, dipisah koma. | Hutan Lahan Kering, Semak/Belukar, Perkebunan Campuran, dan Lahan Terbuka |
| `{{jumlah_lokasi}}` | Data | Jumlah lokasi. | 1 |
| `{{jumlah_stratum}}` | Data | Jumlah stratum. | 4 |
| `{{jumlah_plot}}` | Data | Jumlah plot unik. | 36 |
| `{{jumlah_individu}}` | Data | Jumlah individu hidup. | 1.252 |
| `{{jumlah_individu_mati}}` | Data | Jumlah individu mati (dikeluarkan dari analisis). | 0 |
| `{{jumlah_spesies}}` | Data | Jumlah spesies. | 57 |
| `{{jumlah_famili}}` | Data | Jumlah famili. | 31 |
| `{{bentuk_plot}}` | Desain plot | Bentuk plot bersarang, mis. "persegi bersarang". | persegi bersarang |
| `{{desain_plot}}` | Desain plot | Ukuran sub-plot semua tingkat dalam satu kalimat. | semai 2 × 2 m (4 m²); pancang 5 × 5 m (25 m²); tiang 10 × 10 m (100 m²); pohon 20 × 20 m (400 m²) |
| `{{kriteria_semai}}` | Desain plot | Kriteria tingkat semai (ambang DBH/tinggi yang dipakai). | 0 < DBH < 2 cm |
| `{{plot_semai}}` | Desain plot | Ukuran sub-plot tingkat semai, mis. "10 × 10 m (100 m²)". | 2 × 2 m (4 m²) |
| `{{luas_sampel_semai}}` | Desain plot | Luas sampel total tingkat semai [ha]. | 0,0144 |
| `{{kriteria_pancang}}` | Desain plot | Kriteria tingkat pancang (ambang DBH/tinggi yang dipakai). | 2 ≤ DBH < 10 cm |
| `{{plot_pancang}}` | Desain plot | Ukuran sub-plot tingkat pancang, mis. "10 × 10 m (100 m²)". | 5 × 5 m (25 m²) |
| `{{luas_sampel_pancang}}` | Desain plot | Luas sampel total tingkat pancang [ha]. | 0,0900 |
| `{{kriteria_tiang}}` | Desain plot | Kriteria tingkat tiang (ambang DBH/tinggi yang dipakai). | 10 ≤ DBH < 20 cm |
| `{{plot_tiang}}` | Desain plot | Ukuran sub-plot tingkat tiang, mis. "10 × 10 m (100 m²)". | 10 × 10 m (100 m²) |
| `{{luas_sampel_tiang}}` | Desain plot | Luas sampel total tingkat tiang [ha]. | 0,3600 |
| `{{kriteria_pohon}}` | Desain plot | Kriteria tingkat pohon (ambang DBH/tinggi yang dipakai). | DBH ≥ 20 cm |
| `{{plot_pohon}}` | Desain plot | Ukuran sub-plot tingkat pohon, mis. "10 × 10 m (100 m²)". | 20 × 20 m (400 m²) |
| `{{luas_sampel_pohon}}` | Desain plot | Luas sampel total tingkat pohon [ha]. | 1,4400 |
| `{{S_semai}}` | Tingkat semai | Jumlah spesies tingkat semai. | 33 |
| `{{N_semai}}` | Tingkat semai | Jumlah individu tingkat semai. | 600 |
| `{{famili_semai}}` | Tingkat semai | Jumlah famili tingkat semai. | 20 |
| `{{K_semai}}` | Tingkat semai | Kerapatan total tingkat semai [ind/ha]. | 41.666,7 |
| `{{H_semai}}` | Tingkat semai | Indeks Shannon-Wiener (H') tingkat semai. | 3,23 |
| `{{kategori_H_semai}}` | Tingkat semai | Kategori H' tingkat semai (rendah/sedang/tinggi). | tinggi |
| `{{E_semai}}` | Tingkat semai | Indeks kemerataan Pielou (E) tingkat semai. | 0,92 |
| `{{kategori_E_semai}}` | Tingkat semai | Kategori E tingkat semai. | tinggi (stabil) |
| `{{Dmg_semai}}` | Tingkat semai | Indeks Margalef (Dmg) tingkat semai. | 5,00 |
| `{{kategori_Dmg_semai}}` | Tingkat semai | Kategori Dmg tingkat semai. | tinggi |
| `{{inp_semai_maks}}` | Tingkat semai | INP maksimum tingkat semai (200 atau 300). | 200 |
| `{{inp_semai_sp1}}` | Tingkat semai | Spesies dengan INP peringkat 1 tingkat semai (miringkan penandanya di Word). | Melastoma malabathricum |
| `{{inp_semai_nilai1}}` | Tingkat semai | Nilai INP (%) peringkat 1 tingkat semai. | 15,22 |
| `{{inp_semai_sp2}}` | Tingkat semai | Spesies dengan INP peringkat 2 tingkat semai (miringkan penandanya di Word). | Dillenia suffruticosa |
| `{{inp_semai_nilai2}}` | Tingkat semai | Nilai INP (%) peringkat 2 tingkat semai. | 14,39 |
| `{{inp_semai_sp3}}` | Tingkat semai | Spesies dengan INP peringkat 3 tingkat semai (miringkan penandanya di Word). | Hibiscus tiliaceus |
| `{{inp_semai_nilai3}}` | Tingkat semai | Nilai INP (%) peringkat 3 tingkat semai. | 13,78 |
| `{{inp_semai_famili1}}` | Tingkat semai | Famili spesies INP tertinggi tingkat semai. | Melastomataceae |
| `{{jumlah_inp_rendah_semai}}` | Tingkat semai | Jumlah spesies ber-INP < 5% tingkat semai. | 16 |
| `{{S_pancang}}` | Tingkat pancang | Jumlah spesies tingkat pancang. | 29 |
| `{{N_pancang}}` | Tingkat pancang | Jumlah individu tingkat pancang. | 400 |
| `{{famili_pancang}}` | Tingkat pancang | Jumlah famili tingkat pancang. | 19 |
| `{{K_pancang}}` | Tingkat pancang | Kerapatan total tingkat pancang [ind/ha]. | 4.444,4 |
| `{{H_pancang}}` | Tingkat pancang | Indeks Shannon-Wiener (H') tingkat pancang. | 3,00 |
| `{{kategori_H_pancang}}` | Tingkat pancang | Kategori H' tingkat pancang (rendah/sedang/tinggi). | tinggi |
| `{{E_pancang}}` | Tingkat pancang | Indeks kemerataan Pielou (E) tingkat pancang. | 0,89 |
| `{{kategori_E_pancang}}` | Tingkat pancang | Kategori E tingkat pancang. | tinggi (stabil) |
| `{{Dmg_pancang}}` | Tingkat pancang | Indeks Margalef (Dmg) tingkat pancang. | 4,67 |
| `{{kategori_Dmg_pancang}}` | Tingkat pancang | Kategori Dmg tingkat pancang. | tinggi |
| `{{inp_pancang_maks}}` | Tingkat pancang | INP maksimum tingkat pancang (200 atau 300). | 200 |
| `{{inp_pancang_sp1}}` | Tingkat pancang | Spesies dengan INP peringkat 1 tingkat pancang (miringkan penandanya di Word). | Callicarpa longifolia |
| `{{inp_pancang_nilai1}}` | Tingkat pancang | Nilai INP (%) peringkat 1 tingkat pancang. | 20,05 |
| `{{inp_pancang_sp2}}` | Tingkat pancang | Spesies dengan INP peringkat 2 tingkat pancang (miringkan penandanya di Word). | Bischofia javanica |
| `{{inp_pancang_nilai2}}` | Tingkat pancang | Nilai INP (%) peringkat 2 tingkat pancang. | 16,23 |
| `{{inp_pancang_sp3}}` | Tingkat pancang | Spesies dengan INP peringkat 3 tingkat pancang (miringkan penandanya di Word). | Lantana camara |
| `{{inp_pancang_nilai3}}` | Tingkat pancang | Nilai INP (%) peringkat 3 tingkat pancang. | 14,76 |
| `{{inp_pancang_famili1}}` | Tingkat pancang | Famili spesies INP tertinggi tingkat pancang. | Lamiaceae |
| `{{jumlah_inp_rendah_pancang}}` | Tingkat pancang | Jumlah spesies ber-INP < 5% tingkat pancang. | 14 |
| `{{S_tiang}}` | Tingkat tiang | Jumlah spesies tingkat tiang. | 22 |
| `{{N_tiang}}` | Tingkat tiang | Jumlah individu tingkat tiang. | 184 |
| `{{famili_tiang}}` | Tingkat tiang | Jumlah famili tingkat tiang. | 13 |
| `{{K_tiang}}` | Tingkat tiang | Kerapatan total tingkat tiang [ind/ha]. | 511,1 |
| `{{H_tiang}}` | Tingkat tiang | Indeks Shannon-Wiener (H') tingkat tiang. | 2,62 |
| `{{kategori_H_tiang}}` | Tingkat tiang | Kategori H' tingkat tiang (rendah/sedang/tinggi). | sedang |
| `{{E_tiang}}` | Tingkat tiang | Indeks kemerataan Pielou (E) tingkat tiang. | 0,85 |
| `{{kategori_E_tiang}}` | Tingkat tiang | Kategori E tingkat tiang. | tinggi (stabil) |
| `{{Dmg_tiang}}` | Tingkat tiang | Indeks Margalef (Dmg) tingkat tiang. | 4,03 |
| `{{kategori_Dmg_tiang}}` | Tingkat tiang | Kategori Dmg tingkat tiang. | tinggi |
| `{{inp_tiang_maks}}` | Tingkat tiang | INP maksimum tingkat tiang (200 atau 300). | 300 |
| `{{inp_tiang_sp1}}` | Tingkat tiang | Spesies dengan INP peringkat 1 tingkat tiang (miringkan penandanya di Word). | Ochroma pyramidale |
| `{{inp_tiang_nilai1}}` | Tingkat tiang | Nilai INP (%) peringkat 1 tingkat tiang. | 38,84 |
| `{{inp_tiang_sp2}}` | Tingkat tiang | Spesies dengan INP peringkat 2 tingkat tiang (miringkan penandanya di Word). | Alstonia scholaris |
| `{{inp_tiang_nilai2}}` | Tingkat tiang | Nilai INP (%) peringkat 2 tingkat tiang. | 38,18 |
| `{{inp_tiang_sp3}}` | Tingkat tiang | Spesies dengan INP peringkat 3 tingkat tiang (miringkan penandanya di Word). | Pipturus argenteus |
| `{{inp_tiang_nilai3}}` | Tingkat tiang | Nilai INP (%) peringkat 3 tingkat tiang. | 33,78 |
| `{{inp_tiang_famili1}}` | Tingkat tiang | Famili spesies INP tertinggi tingkat tiang. | Malvaceae |
| `{{jumlah_inp_rendah_tiang}}` | Tingkat tiang | Jumlah spesies ber-INP < 5% tingkat tiang. | 9 |
| `{{S_pohon}}` | Tingkat pohon | Jumlah spesies tingkat pohon. | 13 |
| `{{N_pohon}}` | Tingkat pohon | Jumlah individu tingkat pohon. | 68 |
| `{{famili_pohon}}` | Tingkat pohon | Jumlah famili tingkat pohon. | 11 |
| `{{K_pohon}}` | Tingkat pohon | Kerapatan total tingkat pohon [ind/ha]. | 47,2 |
| `{{H_pohon}}` | Tingkat pohon | Indeks Shannon-Wiener (H') tingkat pohon. | 2,37 |
| `{{kategori_H_pohon}}` | Tingkat pohon | Kategori H' tingkat pohon (rendah/sedang/tinggi). | sedang |
| `{{E_pohon}}` | Tingkat pohon | Indeks kemerataan Pielou (E) tingkat pohon. | 0,92 |
| `{{kategori_E_pohon}}` | Tingkat pohon | Kategori E tingkat pohon. | tinggi (stabil) |
| `{{Dmg_pohon}}` | Tingkat pohon | Indeks Margalef (Dmg) tingkat pohon. | 2,84 |
| `{{kategori_Dmg_pohon}}` | Tingkat pohon | Kategori Dmg tingkat pohon. | sedang |
| `{{inp_pohon_maks}}` | Tingkat pohon | INP maksimum tingkat pohon (200 atau 300). | 300 |
| `{{inp_pohon_sp1}}` | Tingkat pohon | Spesies dengan INP peringkat 1 tingkat pohon (miringkan penandanya di Word). | Neolamarckia cadamba |
| `{{inp_pohon_nilai1}}` | Tingkat pohon | Nilai INP (%) peringkat 1 tingkat pohon. | 44,98 |
| `{{inp_pohon_sp2}}` | Tingkat pohon | Spesies dengan INP peringkat 2 tingkat pohon (miringkan penandanya di Word). | Trema orientalis |
| `{{inp_pohon_nilai2}}` | Tingkat pohon | Nilai INP (%) peringkat 2 tingkat pohon. | 42,28 |
| `{{inp_pohon_sp3}}` | Tingkat pohon | Spesies dengan INP peringkat 3 tingkat pohon (miringkan penandanya di Word). | Shorea leprosula |
| `{{inp_pohon_nilai3}}` | Tingkat pohon | Nilai INP (%) peringkat 3 tingkat pohon. | 39,38 |
| `{{inp_pohon_famili1}}` | Tingkat pohon | Famili spesies INP tertinggi tingkat pohon. | Rubiaceae |
| `{{jumlah_inp_rendah_pohon}}` | Tingkat pohon | Jumlah spesies ber-INP < 5% tingkat pohon. | 3 |
| `{{H_komunitas}}` | Komunitas | H' semua tingkat digabung. | 3,86 |
| `{{kategori_H_komunitas}}` | Komunitas | Kategori H' komunitas. | tinggi |
| `{{E_komunitas}}` | Komunitas | E semua tingkat digabung. | 0,96 |
| `{{kategori_E_komunitas}}` | Komunitas | Kategori E komunitas. | tinggi (stabil) |
| `{{Dmg_komunitas}}` | Komunitas | Dmg semua tingkat digabung. | 7,85 |
| `{{kategori_Dmg_komunitas}}` | Komunitas | Kategori Dmg komunitas. | tinggi |
| `{{H_tertinggi_tingkat}}` | Perbandingan | Tingkat dengan H' tertinggi. | semai |
| `{{H_tertinggi_nilai}}` | Perbandingan | Nilai H' tertinggi antar tingkat. | 3,23 |
| `{{H_terendah_tingkat}}` | Perbandingan | Tingkat dengan H' terendah. | pohon |
| `{{H_terendah_nilai}}` | Perbandingan | Nilai H' terendah antar tingkat. | 2,37 |
| `{{H_kelompok_tertinggi}}` | Perbandingan | Lokasi/stratum dengan H' komunitas tertinggi. | Hutan Lahan Kering |
| `{{H_kelompok_tertinggi_nilai}}` | Perbandingan | Nilai H' komunitas tertinggi antar lokasi/stratum. | 3,71 |
| `{{H_kelompok_terendah}}` | Perbandingan | Lokasi/stratum dengan H' komunitas terendah. | Lahan Terbuka |
| `{{H_kelompok_terendah_nilai}}` | Perbandingan | Nilai H' komunitas terendah antar lokasi/stratum. | 2,05 |
| `{{E_tertinggi_tingkat}}` | Perbandingan | Tingkat dengan E tertinggi. | semai |
| `{{E_tertinggi_nilai}}` | Perbandingan | Nilai E tertinggi antar tingkat. | 0,92 |
| `{{E_terendah_tingkat}}` | Perbandingan | Tingkat dengan E terendah. | tiang |
| `{{E_terendah_nilai}}` | Perbandingan | Nilai E terendah antar tingkat. | 0,85 |
| `{{E_kelompok_tertinggi}}` | Perbandingan | Lokasi/stratum dengan E komunitas tertinggi. | Lahan Terbuka |
| `{{E_kelompok_tertinggi_nilai}}` | Perbandingan | Nilai E komunitas tertinggi antar lokasi/stratum. | 0,99 |
| `{{E_kelompok_terendah}}` | Perbandingan | Lokasi/stratum dengan E komunitas terendah. | Semak/Belukar |
| `{{E_kelompok_terendah_nilai}}` | Perbandingan | Nilai E komunitas terendah antar lokasi/stratum. | 0,94 |
| `{{famili_dominan}}` | Famili | Famili dengan individu terbanyak. | Fabaceae |
| `{{famili_dominan_individu}}` | Famili | Jumlah individu famili dominan. | 152 |
| `{{famili_dominan_spesies}}` | Famili | Jumlah spesies famili dominan. | 7 |
| `{{nha_total}}` | Struktur tegakan | Kerapatan individu ber-DBH (pancang–pohon) [ind/ha], dikoreksi plot bersarang. | 5.003 |
| `{{lbds_total}}` | Struktur tegakan | Luas bidang dasar [m²/ha]. | 32,63 |
| `{{persen_dbh_kecil}}` | Struktur tegakan | Persentase N/ha ber-DBH < 20 cm. | 99,1 |
| `{{nha_dbh_besar}}` | Struktur tegakan | N/ha ber-DBH ≥ 40 cm. | 29,2 |
| `{{kelas_dbh_dominan}}` | Struktur tegakan | Kelas DBH dengan N/ha terbesar, mis. "10–20". | 0–10 |
| `{{persen_kelas_dominan}}` | Struktur tegakan | Persentase N/ha kelas DBH dominan. | 88,8 |
| `{{pola_struktur}}` | Struktur tegakan | Pola sebaran: "J terbalik" atau "tidak berpola J terbalik". | tidak berpola J terbalik |
| `{{jml_CR}}` | Konservasi | Jumlah spesies IUCN Kritis (CR). | 0 |
| `{{jml_EN}}` | Konservasi | Jumlah spesies IUCN Genting (EN). | 0 |
| `{{jml_VU}}` | Konservasi | Jumlah spesies IUCN Rentan (VU). | 0 |
| `{{jml_NT}}` | Konservasi | Jumlah spesies IUCN Hampir Terancam (NT). | 0 |
| `{{jml_terancam}}` | Konservasi | Jumlah spesies terancam IUCN (CR + EN + VU). | 0 |
| `{{jml_cites_I}}` | Konservasi | Jumlah spesies Apendiks I CITES. | 0 |
| `{{jml_cites_II}}` | Konservasi | Jumlah spesies Apendiks II CITES. | 0 |
| `{{jml_cites_III}}` | Konservasi | Jumlah spesies Apendiks III CITES. | 0 |
| `{{jml_cites}}` | Konservasi | Jumlah spesies yang masuk Apendiks CITES mana pun. | 0 |
| `{{jml_p106}}` | Konservasi | Jumlah spesies dilindungi P.106/2018. | 0 |
| `{{jml_rte}}` | Konservasi | Jumlah spesies berstatus RTE (IUCN CR/EN/VU, CITES, atau P.106). | 0 |
| `{{jml_status_diketahui}}` | Konservasi | Jumlah spesies yang status konservasinya tersedia. | 0 |
| `{{jml_status_belum}}` | Konservasi | Jumlah spesies yang statusnya belum tersedia (perlu dicek manual). | 57 |
| `{{sumber_status}}` | Konservasi | Sumber status konservasi (pustaka / kolom data / belum tersedia). | belum tersedia (tidak ada pustaka status maupun kolom status di data) |
| `{{daftar_terancam}}` | Konservasi | Nama spesies terancam IUCN, dipisah koma; "tidak ada" bila kosong. | tidak ada |
| `{{daftar_cites}}` | Konservasi | Nama spesies CITES, dipisah koma; "tidak ada" bila kosong. | tidak ada |
| `{{daftar_p106}}` | Konservasi | Nama spesies dilindungi P.106/2018, dipisah koma; "tidak ada" bila kosong. | tidak ada |

## 2. Penanda tabel (paragraf sendiri)

Tabel memakai header hitam, garis tepi tipis, dan baris header yang berulang di halaman berikutnya. Sebuah paragraf *Keterangan* kecil ditambahkan di bawah tabel.

| Penanda | Isi |
|---|---|
| `{{tabel:ringkasan_eksekutif}}` | Ringkasan per tingkat: S, N, K, spesies ber-INP tertinggi, INP, H', E. |
| `{{tabel:jumlah_spesies}}` | Jumlah spesies, famili, individu, dan plot terisi per tingkat. |
| `{{tabel:temuan}}` | Temuan spesies & status konservasi (CR, EN, VU, App I, App II, P.106) per cakupan dan per lokasi/stratum. |
| `{{tabel:iucn}}` | Daftar spesies berstatus IUCN EX–NT dan tempat ditemukan. |
| `{{tabel:cites}}` | Daftar spesies Apendiks CITES dan tempat ditemukan. |
| `{{tabel:p106}}` | Daftar spesies dilindungi P.106/2018 dan tempat ditemukan. |
| `{{tabel:shannon}}` | H' per tingkat untuk cakupan dan tiap lokasi/stratum. |
| `{{tabel:pielou}}` | E per tingkat untuk cakupan dan tiap lokasi/stratum. |
| `{{tabel:margalef}}` | Dmg per tingkat untuk cakupan dan tiap lokasi/stratum. |
| `{{tabel:struktur}}` | Sebaran kelas diameter (N/ha, LBDS). |
| `{{tabel:daftar_spesies}}` | Daftar lengkap spesies dan jumlah individu per tingkat. |
| `{{tabel:desain_plot}}` | Ukuran sub-plot dan kriteria tingkat pertumbuhan. |
| `{{tabel:inp_semai}}` | INP tingkat semai (10 teratas; tulis \|20 atau \|semua untuk mengubah). |
| `{{tabel:inp_pancang}}` | INP tingkat pancang (10 teratas; tulis \|20 atau \|semua untuk mengubah). |
| `{{tabel:inp_tiang}}` | INP tingkat tiang (10 teratas; tulis \|20 atau \|semua untuk mengubah). |
| `{{tabel:inp_pohon}}` | INP tingkat pohon (10 teratas; tulis \|20 atau \|semua untuk mengubah). |

Opsi jumlah baris untuk tabel INP: `{{tabel:inp_pohon|20}}` (20 teratas) atau `{{tabel:inp_pohon|semua}}`. Tanpa opsi, jumlah baris mengikuti pilihan di dialog **Laporan** (bawaan 10).

## 3. Penanda grafik (paragraf sendiri)

| Penanda | Isi |
|---|---|
| `{{grafik:shannon}}` | Batang H' per tingkat (cakupan dan tiap lokasi/stratum), garis batas kategori 1 dan 3. |
| `{{grafik:pielou}}` | Batang E per tingkat, garis batas kategori 0,3 dan 0,6. |
| `{{grafik:struktur}}` | Sebaran kelas diameter (N/ha). |
| `{{grafik:famili}}` | 10 famili dengan individu terbanyak. |
| `{{grafik:iucn}}` | Jumlah spesies per kategori IUCN (warna resmi IUCN). |
| `{{grafik:inp_semai}}` | Batang bertumpuk KR/FR/DR 10 spesies ber-INP tertinggi tingkat semai. |
| `{{grafik:inp_pancang}}` | Batang bertumpuk KR/FR/DR 10 spesies ber-INP tertinggi tingkat pancang. |
| `{{grafik:inp_tiang}}` | Batang bertumpuk KR/FR/DR 10 spesies ber-INP tertinggi tingkat tiang. |
| `{{grafik:inp_pohon}}` | Batang bertumpuk KR/FR/DR 10 spesies ber-INP tertinggi tingkat pohon. |

## 4. Penanda narasi otomatis (paragraf sendiri)

Bila ingin narasi buatan EBONI (bukan kalimat sendiri), tulis penanda ini sebagai satu paragraf. Format paragraf dan huruf penanda dipakai untuk narasinya; nama spesies otomatis dimiringkan.

| Penanda | Isi |
|---|---|
| `{{narasi:ringkasan}}` | Ringkasan komunitas (jumlah plot, individu, spesies, indeks). |
| `{{narasi:temuan}}` | Ringkasan temuan spesies dan status konservasi. |
| `{{narasi:konservasi}}` | Narasi spesies berstatus RTE. |
| `{{narasi:famili}}` | Famili paling melimpah. |
| `{{narasi:shannon}}` | Tafsiran Shannon-Wiener (H') per tingkat dan komunitas. |
| `{{narasi:pielou}}` | Tafsiran kemerataan Pielou (E). |
| `{{narasi:margalef}}` | Tafsiran kekayaan jenis Margalef (Dmg). |
| `{{narasi:struktur}}` | Tafsiran struktur tegakan (kelas diameter). |
| `{{narasi:inp_semai}}` | Tafsiran INP tingkat semai (3 kalimat). |
| `{{narasi:inp_pancang}}` | Tafsiran INP tingkat pancang (3 kalimat). |
| `{{narasi:inp_tiang}}` | Tafsiran INP tingkat tiang (3 kalimat). |
| `{{narasi:inp_pohon}}` | Tafsiran INP tingkat pohon (3 kalimat). |

## 5. Peta dan gambar unggahan (paragraf sendiri)

| Penanda | Isi |
|---|---|
| `{{peta:nama_bebas}}` | Peta (PNG/JPG) yang diunggah di dialog **Laporan**. Lebarnya mengikuti lebar halaman. |
| `{{gambar:nama_bebas}}` | Foto/ilustrasi (PNG/JPG), mis. dokumentasi lapangan. Lebarnya 80% lebar halaman. |

Nama setelah titik dua bebas (huruf kecil, angka, garis bawah). Setiap penanda mendapat tombol unggah sendiri di dialog.
