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

Aplikasi web statis untuk mengonversi tabel jurnal Excel/CSV (flat table) menjadi batch XML yang kompatibel dengan fitur Export-Import (Exim) Accurate 5. Seluruh proses berjalan **100% di browser** — file tidak pernah diunggah ke server.

### Fitur

- **Format sumber**: XLSX, XLS, XLSM, XLSB, CSV, dan TSV dengan header baris pertama.
- **Validasi pre-flight**: keseimbangan debit/kredit per `JV_NUMBER`, minimal 2 baris akun (debit dan kredit), validasi tanggal (termasuk serial Excel seperti `46354`), validasi nominal dan kurs, sanitasi XML, serta deteksi deskripsi/tanggal yang tidak konsisten dalam satu JV.
- **Pemrosesan non-blocking**: parsing, validasi, perakitan XML, dan kompresi ZIP dijalankan di Web Worker. UI tetap responsif dengan animasi loading saat aplikasi dibuka.
- **Alur 4 halaman**: Konfigurasi → Unggah & Validasi → Pratinjau → Ekspor dalam satu halaman dengan navigasi stepper dan tombol lanjut/kembali.
- **Pratinjau bertahap**: 8 baris pertama dirender lebih dulu; tombol *Muat 8 baris lagi* dan *Muat semua baris* memuat sisanya sesuai permintaan.
- **Pemecahan batch**: XML dipecah menjadi `batch_001.xml`, `batch_002.xml`, dst. sesuai *Maks. JV per File*, lalu dikemas ke satu arsip ZIP. Tombol ekspor berubah menjadi progress bar beranimasi selama proses asinkron.
- **Konfigurasi global**: `BranchCode`, `EximID`, `Starting TRANSACTIONID`, dan batas JV per file.
- **Log notification widget**: ikon lonceng di samping Pengaturan/Panduan menampilkan log proses terkini, bergetar singkat saat ada log baru, dan menyimpan riwayat di IndexedDB.
- **Pengaturan aplikasi**: BranchCode default `[Kode Cabang, Nama Perusahaan Cabang]`, warna aksen kustom atau mengikuti warna langit sesuai jam perangkat, mode gelap/terang/otomatis, serta TreeView transparansi isi IndexedDB.
- **Template Excel**: tombol unduh template dengan sheet `JURNAL` dan `PETUNJUK`.
- **Laporan error**: ringkasan, dialog laporan berhalaman, unduhan CSV, serta opsi melewati JV bermasalah untuk tetap mengekspor JV valid.
- **Glassmorphism ringan**: efek kaca diterapkan terbatas pada topbar, kartu, stepper, dialog, dan panel log tanpa membebani rendering tabel besar.
- **Offline-ready**: SheetJS (`vendor/xlsx.full.min.js`) dan seluruh aset dilayani secara lokal; tidak ada panggilan CDN atau jaringan saat runtime. IndexedDB hanya menyimpan preferensi, log, dan metadata sesi terakhir — isi file jurnal tidak disimpan.

### Menjalankan

Sajikan folder root sebagai situs statis, misalnya:

```bash
python3 -m http.server 8080
# atau
npx serve .
```

Lalu buka `http://localhost:8080`. Web Worker membutuhkan HTTP/HTTPS (bukan `file://`).

### Format Excel (flat table)

Satu baris mewakili satu `<ACCOUNTLINE>`. Baris dengan `JV_NUMBER` yang sama digabung menjadi satu blok `<JV>`, meskipun tidak berurutan.

| Kolom | Wajib | Keterangan |
| --- | --- | --- |
| `JV_NUMBER` | Ya | Nomor bukti jurnal; kunci grup. |
| `TRANS_DATE` | Ya | `YYYY-MM-DD`, `DD/MM/YYYY`, `YYYYMMDD`, atau serial date Excel. |
| `TRANS_DESCRIPTION` | Ya | Deskripsi utama; harus sama untuk semua baris dalam satu JV. |
| `GL_ACCOUNT` | Ya | Kode akun perkiraan (COA). |
| `DEBIT` | Kondisional | Nominal positif; isi hanya salah satu dari DEBIT/CREDIT. |
| `CREDIT` | Kondisional | Nominal positif; menjadi `GLAMOUNT` negatif di XML. |
| `VENDOR_NO` | Tidak | Jika terisi, mencetak `<VENDORNO>` tepat setelah `<GLAMOUNT>`. |
| `LINE_DESCRIPTION` | Tidak | Jika kosong, mencetak `<DESCRIPTION/>`. |
| `CURRENCY` | Tidak | Default `IDR`. |
| `RATE` | Tidak | Default `1`; untuk valas `PRIMEAMOUNT = GLAMOUNT / RATE`. |

Kolom opsional `CUSTOMER_NO` dapat ditambahkan manual; jika terisi, mencetak `<CUSTOMERNO>`.

### Struktur proyek

```
index.html          Antarmuka aplikasi
css/styles.css      Gaya responsif, glassmorphism ringan, serta tema gelap/terang
js/core.js          Mesin validasi, parser CSV, dan generator XML (dipakai worker & Node)
js/storage.js       Lapisan IndexedDB lokal: pengaturan, log, metadata sesi, dump TreeView
js/worker.js        Worker: baca file, validasi, susun batch XML, ZIP (STORE/DEFLATE)
js/app.js           Controller UI: halaman, tema, pengaturan, log widget, pratinjau bertahap, unduhan
vendor/             SheetJS lokal
```

