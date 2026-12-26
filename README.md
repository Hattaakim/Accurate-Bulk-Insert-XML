# Accurate-Bulk-Insert-XML

<!-- omgithub:readme:start -->
## 🚀 Build, play, and remix with OMGithub

**Remixed using [OMGithub.com](https://go.ondev.store/).**

[![OMGithub](https://img.shields.io/badge/OMGithub-Open%20project-orange?style=for-the-badge)](https://go.ondev.store/Hattaakim/Accurate-Bulk-Insert-XML)
[![GitHub](https://img.shields.io/badge/GitHub-Source-181717?logo=github&style=for-the-badge)](https://github.com/Hattaakim/Accurate-Bulk-Insert-XML)

- 🎮 [Open the project](https://go.ondev.store/Hattaakim/Accurate-Bulk-Insert-XML).
- ✨ [Remix this project](https://go.ondev.store/Hattaakim/Accurate-Bulk-Insert-XML?remix=1).
- 💻 [Explore the source](https://github.com/Hattaakim/Accurate-Bulk-Insert-XML).
- 🛠️ [Check build runs](https://github.com/Hattaakim/Accurate-Bulk-Insert-XML/actions).
- 🐛 [Report an issue](https://github.com/Hattaakim/Accurate-Bulk-Insert-XML/issues).
- 👤 [Explore the creator's projects](https://go.ondev.store/Hattaakim).
- 🌍 [Create with OMGithub](https://go.ondev.store/).
- 🧬 [Explore the remix source](https://github.com/Hattaakim/Accurate-Bulk-Insert-XML).
<!-- omgithub:readme:end -->

## AkuratXML — Excel JV ke XML Accurate 5

Aplikasi web statis untuk mengonversi tabel jurnal dari template Excel `.xlsx` atau input langsung di browser menjadi batch XML yang kompatibel dengan fitur Export-Import (Exim) Accurate 5. Seluruh proses berjalan **100% di browser** — file tidak pernah diunggah ke server.

### Fitur

- **Format sumber**: hanya file Excel template `.xlsx` resmi dengan sheet `JURNAL` dan 10 kolom template (plus kolom opsional `CUSTOMER_NO`), atau **input langsung** lewat tabel di browser. CSV dan file non-template ditolak dengan pesan yang mudah dipahami beserta detail teknis untuk debugging.
- **Verifikasi manual**: data dibaca dan disiapkan lebih dulu, lalu verifikasi baru berjalan setelah tombol **Verifikasi Data** ditekan. Panel progres menampilkan ringkasan, checklist, serta error yang menunjuk baris, kolom, dan sel.
- **Verifikasi pre-flight**: keseimbangan debit/kredit per `JV_NUMBER`, minimal 2 baris akun (debit dan kredit), verifikasi tanggal (termasuk serial Excel seperti `46354`), verifikasi nominal dan kurs, verifikasi `CURRENCY` (3 huruf kapital atau kosong), kode akun, sanitasi XML, serta deteksi deskripsi/tanggal yang tidak konsisten dalam satu JV.
- **Pemrosesan non-blocking**: parsing, verifikasi, perakitan XML, dan kompresi ZIP dijalankan di Web Worker. UI tetap responsif dengan animasi loading saat aplikasi dibuka.
- **Alur satu halaman**: bagian **Konfigurasi → Unggah & Verifikasi → Ekspor** tersusun dalam satu halaman dengan navigasi bagian sticky yang menandai posisi aktif. Konfigurasi mencakup pemilihan/registrasi identitas Accurate (`BranchCode` + nama), `EximID`, `Starting TRANSACTIONID`, dan batas JV per file.
- **Impor XML transaksi terakhir Accurate 5**: unggah file XML Exim terakhir untuk mengisi otomatis Identitas Tersimpan (`BranchCode`), `EximID`, dan `Starting ID` dari nilai maksimum `TRANSACTIONID + 1`. Struktur divalidasi secara atomik sebelum diterapkan, dengan peringatan untuk ID duplikat atau urutan tidak berurutan. Identitas baru default `PT. Tanpa Nama` disimpan ke IndexedDB.
- **Rekomendasi `Maks. JV/File`**: rekomendasi interaktif dihitung dari jumlah JV dan baris akun terverifikasi; klik rekomendasi untuk menerapkan batas batch yang disarankan beserta estimasi jumlah file XML.
- **Pratinjau terpadu**: pratinjau data dan XML tampil otomatis di bagian Unggah & Verifikasi setelah verifikasi selesai. Tersedia tab Data dan XML, opsi **Pretty Print XML**, serta lazy-load bertahap untuk baris data maupun blok JV XML saat area pratinjau digulir (ditambah tombol muat bertahap/semua).
- **Pemecahan batch & ZIP terpisah**: XML dipecah menjadi `batch_001.xml`, `batch_002.xml`, dst. sesuai *Maks. JV per File*, lalu dikemas ke satu arsip ZIP. Tombol **Proses ZIP XML** berubah menjadi progress bar beranimasi, dan tombol **Download** baru tersedia setelah arsip selesai dibuat. Nama file dapat diatur lewat dialog dengan token default `{tanggal}`, `{waktu}`, `{jumlah_jv}`, dan `{jumlah_file}`; tombol **Simpan ke Perangkat** baru muncul setelah nama file valid. Validasi Windows memblokir karakter `<>:"/\|?*`, karakter kontrol, spasi/titik di akhir, nama reserved, serta memastikan ekstensi `.zip`. Arsip yang sama dapat diunduh ulang dengan nama berbeda tanpa memproses ulang.
- **Log notification widget**: ikon lonceng di samping Pengaturan/Panduan menampilkan log proses terkini, bergetar singkat saat ada log baru, dan menyimpan riwayat di IndexedDB.
- **Pengaturan aplikasi**: jendela **fullscreen** bergaya Windows 11 dengan kategori Identitas Accurate, Tema Aplikasi, Informasi IndexedDB, dan Reset Data. Perubahan tema/identitas disimpan otomatis ke IndexedDB dan diterapkan saat jendela ditutup. Tersedia warna aksen kustom atau mengikuti warna langit sesuai jam perangkat, serta mode gelap/terang/otomatis.
- **Template Excel**: tombol unduh template dengan sheet `JURNAL` dan `PETUNJUK`.
- **Laporan error**: ringkasan, dialog laporan berhalaman, dan unduhan **PDF** A4 landscape multi-halaman yang merinci baris, `JV_NUMBER`, kolom, sel, serta pesan error. Ekspor dikunci total selama masih ada error — tidak ada opsi untuk melewati JV bermasalah.
- **Glassmorphism dinamis**: efek kaca diterapkan pada topbar, kartu, stepper, dialog, dan panel log dengan sorotan cahaya mengikuti kursor serta animasi hover, hover-leave, tekan, dan klik/ripple tanpa membebani rendering tabel besar.
- **Offline-ready**: SheetJS (`vendor/xlsx.full.min.js`) dan seluruh aset dilayani secara lokal; tidak ada panggilan CDN atau jaringan saat runtime. IndexedDB hanya menyimpan preferensi, log, dan metadata sesi terakhir — isi file jurnal tidak disimpan.

### Tangkapan layar

Perbandingan **sebelum** dan **sesudah** peningkatan fitur, tata letak Pengaturan Windows 11 fullscreen, pemisahan proses ZIP/Download, serta desain glassmorphism dinamis.

| Halaman utama — sebelum | Halaman utama — sesudah |
| --- | --- |
| ![Halaman utama sebelum](docs/screenshots/before/01-main.png) | ![Halaman utama sesudah](docs/screenshots/after/01-main.png) |

| Pengaturan — sebelum | Pengaturan fullscreen — sesudah |
| --- | --- |
| ![Pengaturan sebelum](docs/screenshots/before/02-settings.png) | ![Pengaturan sesudah](docs/screenshots/after/02-settings.png) |

| Ekspor & ZIP — sebelum | ZIP siap diunduh — sesudah |
| --- | --- |
| ![Ekspor sebelum](docs/screenshots/before/04-export-ready.png) | ![ZIP siap diunduh](docs/screenshots/after/04b-zip-ready.png) |

| Dialog nama ZIP | Validasi nama ilegal | Tampilan mobile |
| --- | --- | --- |
| ![Dialog nama ZIP](docs/screenshots/after/07-zip-dialog.png) | ![Validasi nama ZIP](docs/screenshots/after/07b-zip-invalid.png) | ![Tampilan mobile](docs/screenshots/after/05-mobile.png) |

Seluruh tangkapan layar sebelum tersimpan di `docs/screenshots/before/` dan sesudah di `docs/screenshots/after/`.

### Menjalankan

Sajikan folder root sebagai situs statis, misalnya:

```bash
python3 -m http.server 8080
# atau
npx serve .
```

Lalu buka `http://localhost:8080`. Web Worker membutuhkan HTTP/HTTPS (bukan `file://`).

### Format Excel (flat table)

Unggah hanya file `.xlsx` resmi: sheet wajib bernama `JURNAL`, header di baris 1 harus berisi 10 kolom template di bawah ini (urutan bebas), dan `CUSTOMER_NO` boleh ditambahkan. Satu baris mewakili satu `<ACCOUNTLINE>`. Baris dengan `JV_NUMBER` yang sama digabung menjadi satu blok `<JV>`, meskipun tidak berurutan.

| Kolom | Wajib | Keterangan |
| --- | --- | --- |
| `JV_NUMBER` | Ya | Nomor bukti jurnal; kunci grup. |
| `TRANS_DATE` | Ya | `YYYY-MM-DD`, `DD/MM/YYYY`, `YYYYMMDD`, atau serial date Excel. |
| `TRANS_DESCRIPTION` | Ya | Deskripsi utama; harus sama untuk semua baris dalam satu JV. |
| `GL_ACCOUNT` | Ya | Kode akun perkiraan (COA): huruf/angka/titik/garis bawah/tanda hubung. |
| `DEBIT` | Kondisional | Nominal positif; isi hanya salah satu dari DEBIT/CREDIT. |
| `CREDIT` | Kondisional | Nominal positif; menjadi `GLAMOUNT` negatif di XML. |
| `VENDOR_NO` | Tidak | Jika terisi, mencetak `<VENDORNO>` tepat setelah `<GLAMOUNT>`. |
| `LINE_DESCRIPTION` | Tidak | Jika kosong, mencetak `<DESCRIPTION/>`. |
| `CURRENCY` | Tidak | Harus 3 huruf kapital (mis. `IDR`, `USD`); jika kosong mencetak `<CURRENCYNAME/>`. |
| `RATE` | Tidak | Default `1`; untuk valas `PRIMEAMOUNT = GLAMOUNT / RATE`. |
| `CUSTOMER_NO` | Tidak | Opsional; jika terisi, mencetak `<CUSTOMERNO>`. |

Tabel **input langsung** di halaman Unggah & Verifikasi menerima kolom yang sama (termasuk `CUSTOMER_NO`) dan mendukung tempel data TSV dari Excel.

### Struktur proyek

```
index.html          Antarmuka aplikasi
css/styles.css      Gaya responsif, glassmorphism ringan, serta tema gelap/terang
js/core.js          Mesin verifikasi, parser XML Accurate 5, rekomendasi batch, validasi nama ZIP, dan generator XML (dipakai worker & Node)
js/storage.js       Lapisan IndexedDB lokal: pengaturan, log, metadata sesi, dump TreeView
js/worker.js        Worker: baca file, verifikasi, susun batch XML, ZIP (STORE/DEFLATE)
js/app.js           Controller UI: bagian satu halaman, identitas, input langsung, verifikasi manual, pratinjau, tema, log, laporan PDF, unduhan
vendor/             SheetJS lokal
```

