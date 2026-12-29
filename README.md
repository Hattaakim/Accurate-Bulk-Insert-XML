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

- **Definisi Nama & Nomor Akun**: pengguna tidak lagi mengetik `Account No.` di template Excel maupun input langsung. Setelah menekan **Pakai Data**, tabel **Definisi Nama & Nomor Akun** muncul (awalnya kosong) dan setiap baris transaksi memilih **Nama atau No. Akun**; nomor akun diisi otomatis dari daftar akun aktif sebelum verifikasi/XML. Nama atau nomor akun divalidasi instan dengan sorotan sel dan pesan error yang jelas, dan tombol **Verifikasi Data** serta **Proses ZIP XML** terkunci sampai semua baris memiliki akun yang valid.
- **Daftar akun default & unggahan Accurate 5**: daftar akun default 55 akun dari `data/default-accounts/Default Akun Ind.xls` selalu tersedia dengan saldo awal Rp 0. Pengguna dapat mengunggah file ekspor daftar akun Accurate 5 (`.xls`/`.xlsx`) untuk membaca No. Akun, Nama Akun, Tipe Induk, dan Saldo; nomor berindentasi/berkoma seperti `1000,01` dinormalisasi menjadi `1000.01`. Daftar unggahan disimpan lokal di IndexedDB dan sumber aktif dapat dipilih antara default atau daftar unggahan.
- **Bulk Set, pengelompokan & saldo live**: transaksi dikelompokkan per `Voucher No.` (seimbang/tidak seimbang). **Bulk Set** menerapkan komposisi Nama Akun yang sama ke semua transaksi seimbang dengan komposisi/jumlah baris identik. Daftar transaksi berhalaman dengan default **5 transaksi/halaman** (opsi 5, 10, 20, 50 di **Pengaturan → Tampilan & Halaman**); tombol **Lihat Saldo Live** membuka modal ringkasan saldo per Tipe Induk, sedangkan **Unduh Laporan** membuka pilihan unduhan **Excel (`.xlsx`)** dan **PDF (`.pdf`)** berisi daftar akun, subtotal per Tipe Induk, serta total saldo akhir. Kedua modal dapat dipakai sebelum definisi selesai.
- **Format sumber**: hanya file Excel template `.xlsx` resmi dengan sheet `JURNAL` dan 9 kolom template Accurate (`Voucher No.`, `Date`, `Description`, `DEBIT`, `CREDIT`, `VENDOR_NO`, `Memo`, `CURRENCY`, `Nilai Tukar`, plus kolom opsional `CUSTOMER_NO`); template lama yang memiliki kolom `Account No.`/`GL_ACCOUNT` tetap diterima dan kolom tersebut diabaikan, atau **input langsung** lewat tabel di browser. CSV dan file non-template ditolak dengan pesan yang mudah dipahami beserta detail teknis untuk debugging.
- **Unggah banyak file Excel**: beberapa workbook dapat diunggah bertahap dalam satu sesi, termasuk nama file duplikat. Setiap file memiliki status parsing, kartu ringkasan, tombol hapus, definisi akun, dan hasil verifikasi sendiri; error actionable dikelompokkan dengan nama file serta lokasi baris/kolom. Total ukuran sesi dibatasi 100 MB dan file tertua dipangkas otomatis saat melewati batas, sedangkan file tunggal di atas 100 MB ditolak. **Bulk Insert** mendukung cakupan file spesifik (default), file terpilih, atau semua file, dan penerapan ulang menimpa pemetaan akun yang cocok.
- **Verifikasi manual**: data dibaca dan disiapkan lebih dulu, lalu tabel definisi akun diisi dan diverifikasi baru berjalan setelah tombol **Verifikasi Data** ditekan. Panel progres menampilkan ringkasan, checklist, serta error yang menunjuk baris, kolom, dan sel.
- **Verifikasi pre-flight**: keseimbangan debit/kredit per `Voucher No.`, minimal 2 baris akun (debit dan kredit), verifikasi `Date` (termasuk serial Excel seperti `46354`), verifikasi nominal dan `Nilai Tukar`, verifikasi `CURRENCY` (3 huruf kapital atau kosong), `Account No.` hasil pemetaan Nama/Nomor Akun, sanitasi XML, serta deteksi `Description`/`Date` yang tidak konsisten dalam satu Voucher No.
- **Format Nomor Akun XML**: nomor akun bertitik seperti `1000.03` atau `1000.03.02` selalu dipertahankan. Saat daftar akun aktif tersedia, input tanpa titik yang cocok secara unik dengan akun bertitik pada daftar (mis. `100003` → `1000.03`) diformat otomatis dan diberi notifikasi; kode undotted yang memang terdaftar di daftar akun aktif (mis. `110302`) tetap valid, sedangkan kode yang tidak ditemukan ditolak dengan pesan validasi sebelum XML dibuat. Bila validasi dijalankan tanpa konteks daftar akun, kode numerik 6/8 digit diformat ke pola `XXXX.XX` / `XXXX.XX.XX`, kode 4 digit dipertahankan, dan panjang lain ditolak.
- **Pemrosesan non-blocking**: parsing, verifikasi, perakitan XML, dan kompresi ZIP dijalankan di Web Worker. UI tetap responsif dengan animasi loading saat aplikasi dibuka.
- **Alur satu halaman**: bagian **Konfigurasi → Unggah & Verifikasi → Ekspor** tersusun dalam satu halaman dengan navigasi bagian sticky yang menandai posisi aktif. Konfigurasi mencakup pemilihan/registrasi identitas Accurate (`BranchCode` + nama), `EximID`, `Starting TRANSACTIONID`, dan batas JV per file.
- **Impor XML transaksi terakhir Accurate 5**: unggah file XML Exim terakhir untuk mengisi otomatis Identitas Tersimpan (`BranchCode`), `EximID`, dan `Starting ID` dari nilai maksimum `TRANSACTIONID + 1`. Struktur divalidasi secara atomik sebelum diterapkan, dengan peringatan untuk ID duplikat atau urutan tidak berurutan. Identitas baru default `PT. Tanpa Nama` disimpan ke IndexedDB.
- **Rekomendasi `Maks. JV/File`**: rekomendasi interaktif dihitung dari jumlah JV dan baris akun terverifikasi; klik rekomendasi untuk menerapkan batas batch yang disarankan beserta estimasi jumlah file XML.
- **Pratinjau terpadu**: pratinjau data dan XML tampil otomatis di bagian Unggah & Verifikasi setelah verifikasi selesai. Tersedia tab Data dan XML, opsi **Pretty Print XML**, serta lazy-load bertahap untuk baris data maupun blok JV XML saat area pratinjau digulir (ditambah tombol muat bertahap/semua).
- **Pemecahan batch & ZIP terpisah**: XML dipecah menjadi `batch_001.xml`, `batch_002.xml`, dst. sesuai *Maks. JV per File*, lalu dikemas ke satu arsip ZIP. Untuk banyak file tersedia mode **XML Terpisah** (satu sub ZIP per file sumber di dalam ZIP utama) dan **XML Disatukan** (semua XML langsung di root ZIP). Nama file sumber dinormalisasi dan bentrok nama diberi akhiran `_2`, `_3`, dst.; pada mode terpisah penomoran ID dimulai ulang dari Starting ID tiap file, sedangkan mode disatukan melanjutkan ID lintas file. Tombol **Proses ZIP XML** berubah menjadi progress bar beranimasi, dan tombol **Download** baru tersedia setelah arsip selesai dibuat. Nama file dapat diatur lewat dialog dengan token default `{tanggal}`, `{waktu}`, `{jumlah_jv}`, dan `{jumlah_file}`; tombol **Simpan ke Perangkat** baru muncul setelah nama file valid. Validasi Windows memblokir karakter `<>:"/\|?*`, karakter kontrol, spasi/titik di akhir, nama reserved, serta memastikan ekstensi `.zip`. Arsip yang sama dapat diunduh ulang dengan nama berbeda tanpa memproses ulang.
- **Log notification widget**: ikon lonceng di samping Pengaturan/Panduan menampilkan log proses terkini, bergetar singkat saat ada log baru, dan menyimpan riwayat di IndexedDB.
- **Histori backup terkompresi per sesi**: setiap kali aplikasi dibuka, dimuat ulang, atau tab baru dibuka, sesi baru dibuat dan ditampilkan paling atas bersama waktu mulai serta aktivitas terakhir/berakhir. Snapshot otomatis hanya dibuat saat state data benar-benar berubah (debounce ±800 ms), saat verifikasi, berkala selama perubahan aktif, serta sebelum dan sesudah proses pembuatan XML; snapshot identik berturut-turut dilewati. Data contoh Excel maupun Input Langsung tidak membentuk snapshot ketika dimuat, dilihat, atau diverifikasi tanpa diedit, sedangkan input pengguna dicatat saat dibuat, diubah, diverifikasi, atau dihapus. Payload berisi parameter Accurate, baris input/sumber, hasil verifikasi, serta metadata dan konten XML yang tersedia. Unggahan daftar akun yang berhasil juga disimpan sebagai snapshot terkompresi (`kind: 'account-list'`) berisi metadata file, waktu unggah, jumlah akun, dan salinannya agar dapat dipulihkan. Retensi adaptif mendukung hingga **1.000 snapshot / 512 MB** terkompresi lintas sesi dengan ambang awal **500 snapshot** (rentang aman 250–1.000), pemangkasan snapshot tertua otomatis, serta evaluasi saat aplikasi dibuka berdasarkan jeda pembukaan terakhir dan tekanan kuota IndexedDB. Dari panel **Histori Backup** pengguna dapat **Lihat**, **Pulihkan** (menyalin baris ke Input Langsung beserta parameter Accurate atau memulihkan daftar akun), **Hapus** snapshot, **Hapus Sesi**, dan **Bersihkan Semua**; semua aksi hapus memakai dialog konfirmasi permanen yang merinci objek, waktu, dampak, ukuran, dan peringatan.
- **Kompresi di Web Worker**: serialisasi JSON, hashing, dan kompresi gzip (`CompressionStream`) snapshot dijalankan di `js/history-worker.js` agar UI tidak membeku saat data besar. Jika `CompressionStream` atau worker tidak tersedia, snapshot tetap disimpan dalam format `raw` dan ditandai sebagai **Fallback raw (non-gzip)**. Detail snapshot juga menyatakan bahwa modul/format impor **rekening koran belum tersedia** pada versi ini.
- **Tentang Aplikasi dinamis**: nama, tagline, versi, build, deskripsi, daftar fitur, teknologi, penulis, lisensi, dan tautan repositori dibaca dari `app-meta.json` (dengan fallback lokal), termasuk status Service Worker, nama cache aktif, dan tombol pemasangan aplikasi.
- **PWA installable & offline-ready**: `manifest.webmanifest`, logo orisinal, ikon 192/512 (termasuk maskable), `favicon.svg`, dan `apple-touch-icon` disediakan lokal. Service Worker (`service-worker.js`) mem-precache app shell, SheetJS, manifest, metadata, logo, dan ikon; dokumen HTML serta `app-meta.json` memakai strategi **network-first** dengan fallback cache, sedangkan aset lain **cache-first**. Nama cache mengikuti `version` + `build` dari `app-meta.json` secara otomatis dan cache lama dibersihkan saat aktivasi. Service Worker didaftarkan otomatis, memperbarui diri saat aplikasi kembali terlihat, dan tombol **Pasang** muncul saat browser menawarkan instalasi.
- **Pengaturan aplikasi**: jendela **fullscreen** bergaya Windows 11 dengan kategori Identitas Accurate, Histori Backup, Tema Aplikasi, Tentang Aplikasi, Informasi IndexedDB, dan Reset Data. Perubahan tema/identitas disimpan otomatis ke IndexedDB dan diterapkan saat jendela ditutup. Tersedia warna aksen kustom atau mengikuti warna langit sesuai jam perangkat, serta mode gelap/terang/otomatis.
- **Optimisasi proses berat**: parsing Excel, verifikasi, perakitan XML, dan ZIP tetap di Web Worker; selain itu histori dikompresi di worker terpisah, tempel TSV pada Input Langsung hanya memperbarui baris yang terdampak (tidak membangun ulang seluruh tabel), dan TreeView IndexedDB tidak lagi memuat payload snapshot terkompresi (`historyData`) ke memori.
- **Template Excel**: tombol unduh template dengan sheet `JURNAL` dan `PETUNJUK`. Header menggunakan label Accurate (`Voucher No.`, `Date`, `Description`, `DEBIT`, `CREDIT`, `VENDOR_NO`, `Memo`, `CURRENCY`, `Nilai Tukar`) tanpa kolom `Account No.`; kolom teks penting diformat **Text (`@`)** agar nilai seperti kode voucher dan tanggal tidak berubah oleh Excel. Nomor akun diambil dari tabel **Definisi Nama & Nomor Akun**.
- **Laporan error**: ringkasan, dialog laporan berhalaman, dan unduhan **PDF** A4 landscape multi-halaman yang merinci baris, `Voucher No.`, kolom, sel, serta pesan error. Ekspor dikunci total selama masih ada error — tidak ada opsi untuk melewati JV bermasalah.
- **Glassmorphism dinamis**: efek kaca diterapkan pada topbar, kartu, stepper, dialog, dan panel log dengan sorotan cahaya mengikuti kursor serta animasi hover, hover-leave, tekan, dan klik/ripple tanpa membebani rendering tabel besar.
- **Privasi data**: SheetJS (`vendor/xlsx.full.min.js`) dan seluruh aset dilayani secara lokal; tidak ada panggilan CDN maupun unggahan ke server. Preferensi, log, metadata sesi, dan snapshot histori terkompresi disimpan di IndexedDB perangkat dan dapat dihapus kapan saja lewat **Reset Data** atau **Bersihkan Semua** pada panel histori.

### Tangkapan layar

Perbandingan **sebelum** (`docs/screenshots/before/`) dan **sesudah** (`docs/screenshots/after/`) untuk desktop 1440×900 dan mobile 390×844, termasuk halaman Tentang Aplikasi dan Histori Backup yang baru.

| Halaman utama desktop — sebelum | Halaman utama desktop — sesudah |
| --- | --- |
| ![Halaman utama desktop sebelum](docs/screenshots/before/desktop-main.png) | ![Halaman utama desktop sesudah](docs/screenshots/after/desktop-main.png) |

| Identitas Accurate — sebelum | Identitas Accurate — sesudah |
| --- | --- |
| ![Identitas Accurate sebelum](docs/screenshots/before/desktop-settings-branch.png) | ![Identitas Accurate sesudah](docs/screenshots/after/desktop-settings-branch.png) |

| Tema Aplikasi — sebelum | Tema Aplikasi — sesudah |
| --- | --- |
| ![Tema sebelum](docs/screenshots/before/desktop-settings-theme.png) | ![Tema sesudah](docs/screenshots/after/desktop-settings-theme.png) |

| Histori Backup desktop — sebelum | Histori Backup per sesi — sesudah |
| --- | --- |
| ![Histori Backup sebelum](docs/screenshots/before/backup-history-desktop.png) | ![Histori Backup sesudah](docs/screenshots/after/backup-history-desktop.png) |

| Dialog konfirmasi hapus snapshot | Detail snapshot & pemulihan |
| --- | --- |
| ![Dialog hapus snapshot](docs/screenshots/after/backup-delete-dialog-desktop.png) | ![Detail histori](docs/screenshots/after/desktop-history-detail.png) |

| Tentang Aplikasi & status PWA (baru) | Informasi IndexedDB — sesudah |
| --- | --- |
| ![Tentang Aplikasi](docs/screenshots/after/desktop-settings-about.png) | ![Informasi IndexedDB](docs/screenshots/after/desktop-settings-idb.png) |

| Reset Data — sebelum | Reset Data — sesudah |
| --- | --- |
| ![Reset Data sebelum](docs/screenshots/before/desktop-settings-danger.png) | ![Reset Data sesudah](docs/screenshots/after/desktop-settings-danger.png) |

| Mobile utama — sebelum | Mobile utama — sesudah |
| --- | --- |
| ![Mobile utama sebelum](docs/screenshots/before/mobile-main.png) | ![Mobile utama sesudah](docs/screenshots/after/mobile-main.png) |

| Mobile Histori Backup — sebelum | Mobile Histori Backup per sesi — sesudah |
| --- | --- |
| ![Mobile histori sebelum](docs/screenshots/before/backup-history-mobile.png) | ![Mobile histori sesudah](docs/screenshots/after/backup-history-mobile.png) |

| Mobile dialog konfirmasi hapus | Mobile Detail Histori | Mobile Tentang Aplikasi |
| --- | --- |
| ![Mobile dialog hapus](docs/screenshots/after/backup-delete-dialog-mobile.png) | ![Mobile detail histori](docs/screenshots/after/mobile-history-detail.png) | ![Mobile tentang](docs/screenshots/after/mobile-settings-about.png) |

| Input Transaksi desktop — sebelum | Input Transaksi desktop — sesudah |
| --- | --- |
| ![Input Transaksi desktop sebelum](docs/screenshots/before/input-transaksi-desktop.png) | ![Input Transaksi desktop sesudah](docs/screenshots/after/input-transaksi-desktop.png) |

| Input Transaksi mobile — sebelum | Input Transaksi mobile — sesudah |
| --- | --- |
| ![Input Transaksi mobile sebelum](docs/screenshots/before/input-transaksi-mobile.png) | ![Input Transaksi mobile sesudah](docs/screenshots/after/input-transaksi-mobile.png) |

| Definisi Nama & Nomor Akun desktop — sebelum | Definisi Nama & Nomor Akun desktop — sesudah |
| --- | --- |
| ![Definisi akun desktop sebelum](docs/screenshots/before/feature-akun-desktop.png) | ![Definisi akun desktop sesudah](docs/screenshots/after/feature-akun-desktop.png) |

| Definisi Nama & Nomor Akun mobile — sebelum | Definisi Nama & Nomor Akun mobile — sesudah |
| --- | --- |
| ![Definisi akun mobile sebelum](docs/screenshots/before/feature-akun-mobile.png) | ![Definisi akun mobile sesudah](docs/screenshots/after/feature-akun-mobile.png) |

Tangkapan layar pengaturan lain tersedia di folder yang sama: `desktop-settings-idb.png`, `mobile-settings-branch.png`, `mobile-settings-theme.png`, `mobile-settings-idb.png`, dan `mobile-settings-danger.png` (masing-masing juga memiliki versi `before`).

### Menjalankan

Sajikan folder root sebagai situs statis, misalnya:

```bash
python3 -m http.server 8080
# atau
npx serve .
```

Lalu buka `http://localhost:8080`. Web Worker dan Service Worker membutuhkan HTTP/HTTPS (bukan `file://`); gunakan `localhost` atau HTTPS agar PWA dapat dipasang dan diuji offline. Untuk merilis versi baru, perbarui `version`/`build` di `app-meta.json` agar nama cache Service Worker berganti otomatis dan halaman Tentang Aplikasi menampilkan metadata terbaru.

Jalankan unit test parser daftar akun, filter komposisi Bulk Set, dan logika prune adaptif dengan Node.js 18+:

```bash
npm test
```

### Format Excel (flat table)

Unggah hanya file `.xlsx` resmi: sheet wajib bernama `JURNAL`, header di baris 1 harus berisi 9 kolom template di bawah ini (urutan bebas), dan `CUSTOMER_NO` boleh ditambahkan. Satu baris mewakili satu `<ACCOUNTLINE>`. Baris dengan `Voucher No.` yang sama digabung menjadi satu blok `<JV>`, meskipun tidak berurutan.

| Kolom | Alias lama | Wajib | Keterangan |
| --- | --- | --- | --- |
| `Voucher No.` | `JV_NUMBER` | Ya | Nomor bukti jurnal; kunci grup. |
| `Date` | `TRANS_DATE` | Ya | `YYYY-MM-DD`, `DD/MM/YYYY`, `YYYYMMDD`, atau serial date Excel. |
| `Description` | `TRANS_DESCRIPTION` | Ya | Deskripsi utama; harus sama untuk semua baris dalam satu JV. |
| `DEBIT` | — | Kondisional | Nominal positif; isi hanya salah satu dari DEBIT/CREDIT. |
| `CREDIT` | — | Kondisional | Nominal positif; menjadi `GLAMOUNT` negatif di XML. |
| `VENDOR_NO` | — | Tidak | Jika terisi, mencetak `<VENDORNO>` tepat setelah `<GLAMOUNT>`. |
| `Memo` | `LINE_DESCRIPTION` | Tidak | Jika kosong, mencetak `<DESCRIPTION/>`. |
| `CURRENCY` | — | Tidak | Harus 3 huruf kapital (mis. `IDR`, `USD`); jika kosong mencetak `<CURRENCYNAME/>`. |
| `Nilai Tukar` | `RATE` | Tidak | Default `1`; untuk valas `PRIMEAMOUNT = GLAMOUNT / RATE`. |
| `CUSTOMER_NO` | — | Tidak | Opsional; jika terisi, mencetak `<CUSTOMERNO>`. |

Header lama tetap diterima sebagai alias agar template yang sudah dibuat sebelumnya tidak rusak; jika template lama masih memiliki kolom `Account No.`/`GL_ACCOUNT`, nilainya diabaikan dan digantikan pemetaan Nama Akun. Tabel **input langsung** di halaman Unggah & Verifikasi menggunakan label Accurate yang sama (tanpa `Account No.`, termasuk `CUSTOMER_NO`) dan mendukung tempel data TSV dari Excel. Kode internal/XML tidak berubah sehingga tag Accurate seperti `JVNUMBER`, `TRANSDATE`, `GLACCOUNT`, `DESCRIPTION`, dan `RATE` tetap dihasilkan seperti semula.

### Definisi Nama & Nomor Akun

1. Unggah template atau isi **Input Langsung**, lalu tekan **Pakai Data**. Tabel **Definisi Nama & Nomor Akun** baru muncul setelah langkah ini dan awalnya kosong (0 / N baris).
2. Pilih sumber daftar akun aktif: **Default Accurate 5** (55 akun, saldo awal selalu Rp 0) atau **Daftar Unggahan Saya** dari file ekspor daftar akun Accurate 5 (`.xls`/`.xlsx`). Parser membaca seluruh sheet dan menggabungkan akunnya, mendeteksi header berulang di halaman berikutnya, melewati judul/footer/subtotal/nomor halaman secara struktural, menangani sel gabungan serta hierarki nomor akun berindentasi, mempertahankan leading zero, menormalisasi `1000,01` menjadi `1000.01`, dan mengenali saldo lokal/internasional (`Rp 1.234.567,89`, `1,234,567.89`, `(100.000)`, penanda `D`/`K`). Baris data bermasalah tetap dilaporkan dengan nomor baris Excel aslinya. Daftar unggahan disimpan lokal agar tersedia kembali, dan setiap unggahan berhasil tercatat sebagai snapshot di **Histori Backup Terkompresi** yang dapat dipulihkan.
3. Isi **Nama Akun** per baris (ketik/pilih dari daftar). Validasi berjalan instan: nama tidak dikenal disorot merah dengan pesan jelas, nama valid langsung menampilkan **No. Akun**. Gunakan **Bulk Set Nama Akun** untuk membuka modal berisi pengatur komposisi Debit/Kredit dinamis (1–10 slot per sisi), pratinjau transaksi seimbang yang cocok, pemilih akun yang dapat dicari berdasarkan nama atau nomor akun, validasi seluruh slot, dan dialog konfirmasi akhir sebelum diterapkan secara atomik.
4. Tombol **Lihat Saldo Live** membuka modal berisi debit, kredit, dan saldo akhir per akun yang dikelompokkan per Tipe Induk secara langsung (diperbarui mengikuti definisi Nama Akun). Tombol **Unduh Laporan** membuka modal pilihan format: **Excel (`.xlsx`)** berisi tiga sheet (`Daftar Akun`, `Per Tipe Induk`, `Ringkasan`) atau **PDF (`.pdf`)** A4 landscape dengan subtotal per Tipe Induk dan total saldo akhir. Keduanya dapat dipakai kapan saja setelah tabel definisi tampil, termasuk sebelum semua Nama Akun terisi.
5. Daftar transaksi dipecah per halaman dengan nilai default **5 transaksi/halaman** agar bagian verifikasi tetap mudah dijangkau. Ubah jumlah transaksi per halaman di **Pengaturan → Tampilan & Halaman** (5, 10, 20, atau 50); preferensi tersimpan di IndexedDB dan halaman kembali ke 1 setiap nilainya berubah. Navigasi **Sebelumnya**/**Berikutnya**, indikator halaman, dan ringkasan rentang data tampil di bawah daftar transaksi.
6. **Verifikasi Data** dan **Proses ZIP XML** baru aktif setelah seluruh baris transaksi memiliki Nama Akun yang valid. Definisi akun ikut tersimpan di snapshot histori bersama data sumber, dan perubahan data sumber akan mengosongkan tabel definisi sampai **Pakai Data** ditekan lagi.

### Histori backup & rekening koran

- Setiap snapshot menyimpan parameter Accurate (cabang, `EximID`, `Starting ID`, `Maks. JV/File`, pengaturan), baris input/sumber beserta nomor barisnya, ringkasan verifikasi dan daftar error (hingga 300 entri), serta metadata XML (pratinjau pra-ekspor atau batch XML pertama pasca-ekspor, dipotong agar tetap ringan).
- Payload diserialisasi dan dikompresi di Web Worker (`js/history-worker.js`) memakai `CompressionStream('gzip')`; bila tidak tersedia atau gagal, snapshot disimpan apa adanya (`raw`) dengan penanda fallback. Dekompresi juga berjalan di worker dengan fallback main thread.
- Setiap sesi memiliki ID unik, `startedAt`, serta `endedAt`/`lastUpdatedAt` yang diperbarui saat aktivitas, penyimpanan snapshot, dan flush `pagehide`/`visibilitychange` dengan throttle. Sesi kosong tetap ditampilkan; pembersihan sesi kosong berlebih dilakukan otomatis tanpa menghapus sesi aktif.
- Database IndexedDB naik ke versi 4 secara non-destruktif dengan store `historyMeta` untuk kebijakan retensi dan ringkasan prune. Snapshot lama dari versi 2 dimigrasikan otomatis ke sesi bertanda **Sesi lama (sebelum pembaruan)** tanpa kehilangan payload; snapshot daftar akun (`kind: 'account-list'`) juga tersimpan dan dapat dipulihkan tanpa mengubah data transaksi.
- Data contoh (Excel maupun Input Langsung) dilacak terpisah per sumber; selama belum diedit, pemicu snapshot ditekan. Mengubah, menambah, menghapus baris, mengosongkan input, atau memverifikasi data yang sudah diedit akan membuat snapshot; hash state mencakup payload data, hasil verifikasi, XML, parameter, dan status sampel.
- Retensi dibatasi keras **1.000 snapshot** dan **512 MB** ukuran terkompresi lintas sesi. Ambang prune adaptif dimulai dari **500 snapshot** dan menyesuaikan dalam rentang aman 250–1.000 berdasarkan jeda pembukaan aplikasi terakhir serta rasio kuota IndexedDB (`navigator.storage.estimate()`); kuota juga membatasi anggaran ukuran agar ruang lokal lain tetap tersedia. Auto-prune berjalan saat aplikasi diinisialisasi, tidak pernah menghapus snapshot terbaru, membersihkan metadata/payload yatim, dan mencatat jumlah dihapus, ambang aktif, serta alasan penyesuaian di `historyMeta`. Error `QuotaExceededError` memicu prune darurat dan pesan yang informatif. Snapshot dengan hash identik berturut-turut per jenis tidak disimpan dua kali.
- Penghapusan snapshot, sesi, dan seluruh histori memakai dialog konfirmasi permanen dengan ringkasan objek, waktu, dampak, ukuran, peringatan, tombol **Batal**/**Hapus**, dukungan `Esc`, dan tata letak responsif. Menghapus sesi aktif atau **Bersihkan Semua** mempertahankan sesi aktif baru/kosong agar aktivitas berikutnya tetap terkelompok.
- **Pemulihan** menyalin seluruh baris snapshot ke tab **Input Langsung** dan mengembalikan parameter Accurate ke formulir, lalu pengguna dapat menekan **Verifikasi Data** untuk memproses ulang. Untuk snapshot daftar akun, tombol **Pulihkan Akun** mengaktifkan kembali daftar akun unggahan tersebut. XML lengkap tidak dipulihkan otomatis sebagai arsip ZIP; gunakan pratinjau/unduh XML di detail snapshot atau ekspor ulang.
- **Rekening koran belum tersedia**: versi ini belum memiliki modul maupun format impor rekening koran, sehingga tidak ada data rekening koran yang dapat disimpan atau dipulihkan. Detail histori menampilkan status tersebut secara eksplisit.

### Struktur proyek

```
index.html             Antarmuka aplikasi, PWA meta, dan dialog histori
app-meta.json          Metadata dinamis untuk Tentang Aplikasi dan versi cache PWA
manifest.webmanifest   Manifest Web App instalabel
service-worker.js      Precaching berversi + network-first HTML/metadata + cache fallback
css/styles.css         Gaya responsif, glassmorphism ringan, tema gelap/terang, kartu histori mobile
js/core.js             Mesin verifikasi, parser XML Accurate 5, rekomendasi batch, validasi nama ZIP, generator XML, parser daftar akun Accurate 5, analisis transaksi & saldo (dipakai worker & Node)
js/default-accounts.js Daftar akun default Accurate 5 (55 akun, saldo awal Rp 0) hasil parsing workbook default
data/default-accounts/ Workbook sumber daftar akun default Accurate 5 (`Default Akun Ind.xls`)
js/storage.js          Lapisan IndexedDB v4: pengaturan, log, metadata sesi, sesi histori, histori + payload terkompresi, kebijakan/prune adaptif, migrasi lama, dump TreeView
js/history.js          Koordinator snapshot: sesi aktif, touch throttle, deduplikasi hash, pemanggilan worker, retensi, pemulihan
js/history-worker.js   Worker kompresi/dekompresi gzip dan hashing snapshot
js/worker.js           Worker: baca file, verifikasi, susun batch XML, ZIP (STORE/DEFLATE)
js/app.js              Controller UI: alur satu halaman, input langsung, verifikasi, pratinjau, histori, PWA, tema, log, laporan PDF
assets/                Logo monogram A/X orisinal dan versi maskable (SVG)
icons/                 Ikon PWA PNG 192/512, maskable, dan apple-touch-icon
favicon.svg            Favicon aplikasi
vendor/                SheetJS lokal
tests/                 Unit test Node.js untuk parser, komposisi Bulk Set, multifile, dan retensi/prune
docs/screenshots/      Tangkapan layar before/after desktop dan mobile
```

