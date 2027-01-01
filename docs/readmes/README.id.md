<div align="center">

<img src="../../assets/icon/blood-office.png" width="120" height="120" alt="Ikon Blood Office">

# Blood Office

[![CI](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml/badge.svg?branch=main)](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml)
[![Rilis](../assets/badges/release.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Windows](../assets/badges/windows.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Linux](../assets/badges/linux.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![macOS](../assets/badges/macos.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Unduhan](../assets/badges/downloads.svg)](https://github.com/saboorsarem/Blood-Office/releases)
[![bintang](../assets/badges/stars.svg)](https://github.com/saboorsarem/Blood-Office/stargazers)
[![Lisensi: MIT](../assets/badges/license.svg)](../../LICENSE)
[![Blood 0.0.30](../assets/badges/blood.svg)](https://github.com/anomalyco/blood)
[![Situs proyek](../assets/badges/site.svg)](https://saboorsarem.com)
[![Featured on blood.so](../assets/badges/bloodso.svg)](https://blood.so/)

**Sebuah suite perkantoran desktop native — Writer, Calc, dan Slides — yang ditulis dalam bahasa pemrograman [Blood](https://github.com/anomalyco/blood).**

</div>

## Bahasa

<strong>English</strong> · <a href="README.es.md">Español</a> · <a href="README.pt.md">Português</a> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <strong>Bahasa Indonesia</strong> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a> · <a href="README.prs.md">دری</a>

<p align="center">
  <a href="https://x.com/saborsarem"><img src="../assets/badges/x-follow-us.svg" alt="Ikuti kami di X"></a>
</p>

Blood Office menjalankan tiga studio dokumen lengkap di dalam satu jendela yang dipercepat GPU, di atas paket `ui` / `ui.app` / `ui.desktop` milik Blood sendiri (Win32 + Direct3D 12 + DirectWrite di Windows). Model dokumen, mesin formula spreadsheet, codec OpenXML, dukungan CSV/Markdown, dan penulis PDF 1.4 adalah berkas sumber Blood murni — tanpa Electron, tanpa mesin peramban, tanpa runtime C# atau Python di dalam aplikasi.

> **Status bahasa:** Blood masih pra-alfa. Blood Office mengunci compiler dan paket pada **`0.0.30`** di `package.blood` dan `package.lock`.


---

## Daftar isi

- [Tangkapan layar](#tangkapan-layar)
- [Studio](#studio)
- [Unduhan dan mulai cepat](#unduhan-dan-mulai-cepat)
- [Antarmuka baris perintah](#antarmuka-baris-perintah)
- [Membangun dari kode sumber](#membangun-dari-kode-sumber)
- [Pengujian dan verifikasi](#pengujian-dan-verifikasi)
- [Arsitektur](#arsitektur)
- [Dukungan format](#dukungan-format)
- [Dokumentasi](#dokumentasi)
- [Cakupan dan keterbatasan](#cakupan-dan-keterbatasan)
- [Berkontribusi](#berkontribusi)
- [Star History](#star-history)
- [Lisensi dan kredit](#lisensi-dan-kredit)

---

## Tangkapan layar

Dirender oleh pipeline native Direct3D 12 + DirectWrite milik Blood Office (jendela 1440×900, skala 2×):

| Writer | Calc |
|---|---|
| ![Blood Office Writer](../screenshots/writer.png) | ![Blood Office Calc](../screenshots/calc.png) |

| Slides | Mode Present |
|---|---|
| ![Blood Office Slides](../screenshots/slides.png) | ![Blood Office Present mode](../screenshots/present.png) |

---

## Studio

### Writer — `src/model.blood`, `src/docx.blood`, `src/pdfout.blood`

- Gaya paragraf (Normal, Judul, Subjudul, Judul 1–3, Kutipan, Kode), perataan (kiri, tengah, kanan, rata kiri-kanan), tebal, miring, garis bawah, ukuran font, warna teks, serta daftar berpoin dan bernomor.
- Penyuntingan langsung di halaman, navigator kerangka dokumen, cari dan ganti, serta statistik langsung kata/karakter/paragraf/halaman.
- Tabel dengan baris dan kolom yang dapat diedit, sakelar baris header, tebal dan perataan per sel, serta pemilihan sel; tabel diekspor sebagai tabel Word sungguhan, dirender sebagai kisi dalam PDF, dan melakukan roundtrip melalui tabel pipa Markdown.
- Membaca dan menulis **`.docx` (WordprocessingML)** dengan gaya bernama, definisi penomoran, properti run, dan properti dokumen; juga **Markdown**, teks polos, **`.bdoc`** native, dan ekspor **PDF 1.4** multihalaman (font Type1 Helvetica/Courier, pengodean WinAnsi, tabel xref, nomor halaman).

### Calc — `src/calc_model.blood`, `src/formula.blood`, `src/xlsx.blood`, `src/csvcodec.blood`

- Buku kerja multi-lembar dengan tab lembar (tambah, ganti nama, hapus, pindah), sisip/hapus baris, pengurutan sadar angka, AutoSum, tebal, isian, perataan, dan lima format angka.
- Bilah formula dengan hasil langsung, navigasi tombol panah, pemilihan dengan klik, dan mesin formula recursive-descent yang mencakup referensi (`A1`, `$B$2`), rentang, aritmetika, `%`, perbandingan, penyambungan `&`, serta 30+ fungsi (`SUM`, `AVERAGE`, `IF`, `IFERROR`, `AND`, `OR`, `NOT`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `ROUND`, `MOD`, `POWER`, `SQRT`, `CONCAT`, `LEFT`, `RIGHT`, `MID`, `FIND`, `SEARCH`, `SUBSTITUTE`, `VALUE`, `ISNUMBER`, `ISTEXT`, …) dengan penanganan galat `#DIV/0!`, `#NAME?`, `#REF!`, `#CYCLE!`, `#NUM!`, dan `#VALUE!`.
- Aturan pemformatan bersyarat per kolom (di atas / di bawah / sama dengan sebuah angka, dengan pemilih warna) yang menyorot sel yang cocok berdasarkan nilai hasil evaluasinya; aturan tetap tersimpan dalam format `.bsheet` native.
- Membaca dan menulis **`.xlsx` (SpreadsheetML)** dengan shared strings, sel formula plus hasil cache, bagian multi-lembar, dan roundtrip gaya (`numFmt`, perataan, tebal); juga **CSV/TSV** (kutipan RFC 4180, bidang multibaris, penanganan BOM) dan **`.bsheet`** native.

### Slides — `src/slides_model.blood`, `src/pptx.blood`

- Enam tata letak (Slide Judul, Judul + Konten, Dua Kolom, Bagian, Kutipan, Kosong), lima preset tema, catatan pembicara, rail slide dengan sisip/duplikasi/hapus/pengurutan ulang, dan penyuntingan langsung di kanvas 16:9.
- Mode **Present** layar penuh dengan navigasi papan tombol (`←` `→` `Enter` `PageUp` `PageDown` `Esc`).
- Membaca dan menulis **`.pptx` (PresentationML)** dengan slide master, tata letak, tema, ukuran slide 16:9, bentuk teks DrawingML dan butir, warna sadar kontras, dan latar solid; juga **`.bslides`** native.

### Shell bersama — `src/gui.blood`, `src/app_state.blood`, `src/app_files.blood`, `src/cli.blood`

- Ketiga dokumen tetap terbuka sekaligus; berpindah antara Writer / Calc / Slides tidak pernah membuang pekerjaan.
- Tombol Undo / Redo di krom atas, riwayat undo/redo terpisah untuk setiap studio, dialog Buka/Simpan Win32 native melalui `ui.desktop`, pintasan (`Ctrl+S`, `Ctrl+Shift+S`, `Ctrl+O`, `Ctrl+N`, `Ctrl+Z`, `Ctrl+Y`, `Esc`), bilah status, dialog modal, templat awal, dan konversi massal melalui CLI.
- Ikon aplikasi native (logo Blood Office berbentuk persegi membulat yang transparan) disematkan sebagai resource ikon Windows dan diterapkan saat runtime ke jendela, taskbar, dan pengalih Alt+Tab.

---

## Unduhan dan mulai cepat

### Build Windows siap pakai

1. Unduh **`blood-office-windows-x86_64.zip`** dari [rilis terbaru](https://github.com/saboorsarem/Blood-Office/releases/latest).
2. Secara opsional, verifikasi terhadap `SHA256SUMS.txt` dari rilis yang sama:

   ```powershell
   certutil -hashfile blood-office-windows-x86_64.zip SHA256
   ```

3. Ekstrak arsip dan jalankan `blood-office.exe`. Paket ini menyertakan `README.md`, `LICENSE`, `CHANGELOG.md`, dan dokumen contoh.

**Persyaratan:** Windows 10/11 x86-64 dengan Direct3D 12 — GPU perangkat keras maupun adaptor perangkat lunak WARP bawaan sama-sama berfungsi.

---

## Antarmuka baris perintah

```text
blood-office                           Launch the GUI (Writer)
blood-office --tab writer|calc|slides  Launch the GUI on a specific studio
blood-office slides --present          Launch directly into slide show mode
blood-office --convert <in> <out>      Convert a document (format chosen by extension)
blood-office --info <file>             Print a document summary (headings, sheets, slides)
blood-office --merge <tpl> <csv> <dir> Merge a template with CSV recipients into .docx files
blood-office --write-samples <dir>     Write sample files in every supported format
blood-office --version                 Print version information
blood-office --help                    Show help
```

| Studio | Input konversi | Output konversi |
|---|---|---|
| Writer | `.docx`, `.md`, `.markdown`, `.txt`, `.bdoc` | `.docx`, `.pdf`, `.md`, `.txt`, `.bdoc` |
| Calc | `.xlsx`, `.csv`, `.tsv`, `.bsheet` | `.xlsx`, `.csv`, `.tsv`, `.bsheet` |
| Slides | `.pptx`, `.bslides` | `.pptx`, `.bslides` |

Kode keluar: `0` sukses, `1` kegagalan konversi atau I/O, `2` penggunaan tidak valid. Lihat [Panduan Pengguna](../USER_GUIDE.md) untuk contoh dan alur kerja.

---

## Membangun dari kode sumber

Manajer paket Blood mengambil `ui`, `ui.app`, `ui.desktop`, `zip`, dan `xml` dari `anomalyco/blood` pada tag `v0.0.30` (`source: .Blood`, terkunci di `package.lock`). `pdf` adalah dependensi khusus pengujian yang digunakan untuk memeriksa silang PDF yang diekspor.

### Windows — Visual Studio C++ Build Tools (alur standar)

Buka **x64 Native Tools Command Prompt untuk VS 2022** dengan Clang 16+ dan `lld-link.exe` di `PATH`:

```bat
blood pkg lock
blood check
blood lint src/
blood test --engine vm --all-reaching
blood build office.main -o blood-office.exe
blood-office.exe
```

### Windows — LLVM mandiri + Windows SDK (tanpa CRT Visual Studio)

Jika mesin Anda memiliki Clang/LLVM dan Windows 10/11 SDK tetapi tidak memiliki header CRT MSVC atau pustaka impor, gunakan bootstrap mandiri di `build-support/win/` dan `scripts/windows_toolchain.py`:

```sh
python scripts/windows_toolchain.py setup     # build CRT import/startup libs into .blood-win/crt-libs
python scripts/windows_toolchain.py check     # blood check --all-errors
python scripts/windows_toolchain.py lint src/
python scripts/windows_toolchain.py test      # blood test --engine vm --all-reaching
python scripts/windows_toolchain.py build     # native office.main -> .blood-win/blood-office.exe (+ PE TLS fixup)
python scripts/windows_toolchain.py run -- --write-samples examples
```

Bootstrap ini menyediakan shim header CRT (termasuk `intrin.h` yang meneruskan ke `immintrin.h` milik Clang sendiri sehingga `wchar.h` dari SDK 26100 dapat melihat tipe AVX2 tanpa header inline-asm MSVC), `mainCRTStartup` yang menjalankan penginisialisasi `.CRT$XCA`…`.CRT$XCZ`, `__chkstk` yang benar-benar menyidik halaman, jangkar TLS, stub `wmemchr` untuk titik panggil `dllimport` ucrt 26100, pustaka impor bersih yang dihasilkan dari ekspor DLL sistem, dan perbaikan PE pasca-tautan yang mengarahkan `_tls_used` ke batas `.tls` yang ditautkan. Skrip juga memasang shim header di dalam pohon include resource Clang dan membangun peluncur kecil tanpa CRT (`scripts/cc_include_shim.c`) yang menambahkannya di awal melalui `-I` sebelum pemindaian C paket eksternal Blood. CI di `windows-latest` menggunakan jalur `python scripts/windows_toolchain.py build -o blood-office.exe` yang sama. Pembungkus PowerShell tersedia sebagai `scripts/build-windows.ps1` dan `scripts/test-windows.ps1`. Lihat [docs/ARCHITECTURE.md](../ARCHITECTURE.md#5-windows-native-bootstrap) untuk penjelasan teknisnya.

Ikon file executable dan helper ikon jendela saat runtime merupakan bagian dari paket itu sendiri: `package.blood` menautkan `assets/icon/blood-office.res.lib` (dikompilasi dari `blood-office.rc` + `blood-office.ico`) dan mengompilasi `build-support/icon/window_icon.c`. Setelah mengubah logo, buat ulang ICO, file resource, dan branding web dengan `python scripts/build_icon_res.py --web`.

### macOS dan Linux

Gunakan alur Blood standar (`blood pkg lock && blood test --engine vm --all-reaching && blood build office.main -o blood-office`) dengan persyaratan `pkg/ui` upstream:

- **macOS 15+ Apple Silicon:** Xcode Command Line Tools 16.3+.
- **Linux x86-64:** Clang 19+, driver Vulkan, `wgpu-native` v29, dan paket pengembangan untuk Wayland, XCB, xkbcommon, FreeType, HarfBuzz, dan Fontconfig.

Dialog berkas native melalui `ui.desktop` diimplementasikan di Windows dan macOS. Di Linux, `ui.desktop` upstream mengembalikan `Unsupported` untuk dialog, jadi gunakan `--convert` dan `--write-samples` di sana.

---

## Pengujian dan verifikasi

```sh
blood test --engine vm --all-reaching     # 30 unit, roundtrip, formula, codec, and state tests
blood lint src/                           # static lint (exit 0, no warnings)
python scripts/validate_samples.py <dir>  # independent parser validation of generated files
```

Apa yang diverifikasi pada setiap push dan pull request ([`.github/workflows/windows.yml`](../../.github/workflows/windows.yml)):

1. **Analisis statis:** `blood pkg lock`, `blood check`, dan `blood lint src/`.
2. **Rangkaian pengujian VM Blood (30 tes):** model dokumen, roundtrip Markdown/CSV/JSON, undo/redo dan transisi status GUI murni, presedensi/fungsi/siklus/penanganan galat formula, serta roundtrip enkode→dekode `.docx`/`.xlsx`/`.pptx`. Byte PDF yang diekspor diurai oleh paket `pdf` Blood yang independen.
3. **Build Windows native:** dikompilasi di `windows-latest` melalui tumpukan `ui` Blood yang sesungguhnya, diperiksa keberadaan resource ikon tersemat, dan diuji melalui uji asap CLI (`--version`, `--help`, `--write-samples`, konversi, dan kode keluar galat).
4. **Pemeriksaan interoperabilitas independen:** `scripts/validate_samples.py` membuka berkas `.docx`, `.xlsx`, `.pptx`, `.pdf`, `.csv`, `.md`, dan JSON native yang dihasilkan dan dikonversi dengan `python-docx`, `openpyxl`, `python-pptx`, dan `pypdf`, serta memastikan gaya, penomoran, formula, nilai cache, format angka, geometri slide, dan teks yang diekstrak.
5. **Pemeriksaan visual dan jendela:** tangkapan offscreen `--headless-render` (tangkapan layar di atas) dan uji siklus hidup Win32 yang mencakup pembuatan jendela, tangkapan `PrintWindow`, dan keluar `WM_CLOSE` yang bersih.

---

## Arsitektur

```text
src/
  main.blood           Entry point: CLI dispatch vs native GUI, capability layers
  cli.blood            --convert, --info, --merge, --write-samples, --version, --help, tab/present flags
  model.blood          Writer model, tables, Markdown/plain-text/HTML import, hex colors
  calc_model.blood     Calc workbooks, cells, A1 refs, conditional-format rules, sorting
  formula.blood        Recursive-descent formula parser/evaluator + formatters
  slides_model.blood   Deck/slide model, layouts, theme presets
  opc.blood            ZIP packaging, XML escaping, OPC metadata helpers
  docx.blood           .docx OpenXML exporter and importer
  xlsx.blood           .xlsx OpenXML exporter and importer (shared strings, formulas, styles)
  csvcodec.blood       RFC 4180 CSV/TSV parser and writer
  pptx.blood           .pptx OpenXML exporter and importer (DrawingML)
  pdfout.blood         PDF 1.4 writer (pages, fonts, xref)
  nativejson.blood     .bdoc / .bsheet / .bslides JSON codecs
  app_state.blood      State, Msg, undo/redo stacks, pure update transitions
  app_files.blood      File dialogs (ui.desktop) and filesystem open/save
  gui_theme.blood      Design tokens, styles, ribbon helpers
  gui_writer.blood     Writer ribbon, outline rail, A4 canvas, inspector
  gui_calc.blood       Calc ribbon, formula bar, grid, sheet tabs
  gui_slides.blood     Slides ribbon, thumbnails, 16:9 canvas, inspector, Present mode
  gui.blood            App shell, modals, status bar, shortcuts, update loop
  win_icon.blood       WindowIcon service: applies the exe icon to the native window at startup
assets/icon/           Logo source, multi-size .ico, .rc and compiled icon resource (.res.lib)
build-support/win/     Optional CRT bootstrap and header shims for minimal Windows hosts
build-support/icon/    Portable runtime window-icon installer (Win32 WM_SETICON helper)
scripts/               Toolchain, icon build, validation, and release helpers
docs/                  Architecture, user guide, compatibility matrix, project site
examples/              Sample files generated by Blood Office itself
```

Logika murni, kodek, dan transisi status tidak mendeklarasikan `needs` host apa pun, sehingga berjalan pada mesin VM Blood; I/O dibatasi pada shell (`gui.blood`, `app_files.blood`) dan CLI. Baca [docs/ARCHITECTURE.md](../ARCHITECTURE.md) untuk diagram lapisan, detail pipeline OOXML/PDF, bootstrap TLS Windows, dan trade-off desain.

---

## Dukungan format

| Format | Studio | Impor | Ekspor | Catatan |
|---|---|---|---|---|
| `.docx` | Writer | Ya | Ya | Gaya, penomoran, perataan, properti run, properti inti, tabel |
| `.pdf` | Writer | — | Ya | PDF 1.4, A4, font Type1 Helvetica/Courier, teks yang dapat diekstrak, kisi tabel |
| `.md`, `.txt` | Writer | Ya | Ya | Judul, kutipan, pagar kode, daftar, penanda penekanan, tabel pipa |
| `.html`, `.htm` | Writer | Ya | — | Judul, paragraf, daftar, kutipan, entitas, dan tabel menjadi konten Writer |
| `.bdoc` | Writer | Ya | Ya | JSON native tanpa kehilangan |
| `.xlsx` | Calc | Ya | Ya | Shared strings, formula dengan nilai cache, gaya, beberapa lembar |
| `.csv`, `.tsv` | Calc | Ya | Ya | Kutipan RFC 4180; ekspor menulis nilai hasil evaluasi lembar aktif |
| `.bsheet` | Calc | Ya | Ya | JSON native tanpa kehilangan |
| `.pptx` | Slides | Ya | Ya | Master, tata letak, tema, 16:9, bentuk teks DrawingML |
| `.bslides` | Slides | Ya | Ya | JSON native tanpa kehilangan |

Format biner lama (`.doc`, `.xls`, `.ppt`) dan arsip terenkripsi tidak didukung. Matriks lengkap fitur demi fitur ada di [docs/COMPATIBILITY.md](../COMPATIBILITY.md).

---

## Dokumentasi

| Dokumen | Isi |
|---|---|
| [Panduan Pengguna](../USER_GUIDE.md) | Tur studio, referensi formula, pintasan, contoh CLI, pemecahan masalah |
| [Arsitektur](../ARCHITECTURE.md) | Lapisan, peta modul, pipeline OOXML/PDF, bootstrap Windows, titik ekstensi |
| [Matriks Kompatibilitas](../COMPATIBILITY.md) | Status impor/ekspor/preservasi untuk setiap format dan fitur |
| [Berkontribusi](../../CONTRIBUTING.md) | Penyiapan pengembangan, konvensi kode, quality gate, proses rilis |
| [Log Perubahan](../../CHANGELOG.md) | Riwayat rilis dalam format Keep a Changelog |
| [Kebijakan Keamanan](../../SECURITY.md) | Versi yang didukung dan pelaporan kerentanan secara privat |
| [Dukungan](../../SUPPORT.md) | Tempat untuk bertanya dan melaporkan masalah |
| [Kode Etik](../../CODE_OF_CONDUCT.md) | Ekspektasi komunitas (Contributor Covenant 2.1) |

---

## Cakupan dan keterbatasan

Blood Office adalah aplikasi native yang cukup besar, bukan klon Microsoft Office yang lengkap fiturnya. Batasan yang disengaja dari model dan kodek saat ini:

- **Writer:** pemformatan disimpan per paragraf (satu gaya, bendera tebal/miring/garis bawah, ukuran, dan warna); tabel menyimpan satu bendera tebal/perataan per sel. Gambar mengambang, header/footer, catatan kaki, perubahan terlacak, dan font tersemat tidak di-round-trip; run inline dari berkas `.docx` eksternal diratakan saat diimpor.
- **Calc:** formula dievaluasi per sel sesuai permintaan dengan penjaga kedalaman siklus; aturan pemformatan bersyarat tetap tersimpan dalam format `.bsheet` native, belum ada dalam ekspor `.xlsx`. Referensi antarlembar, nama terdefinisi, tabel pivot, bagan, dan makro tidak diimplementasikan. Lebar kolom bersifat tetap di layar.
- **Slides:** slide disusun di sekitar placeholder teks, catatan pembicara, latar, dan aksen; bentuk bebas, media tersemat, dan animasi berada di luar cakupan, dan catatan pembicara tidak ditulis ke `.pptx`.
- **Platform:** Blood sendiri masih pra-alfa, dan `ui` di Windows masih eksperimental di upstream (D3D12 + DirectWrite).

---

## Berkontribusi

Issue dan pull request dipersilakan. Mulailah dari [CONTRIBUTING.md](../../CONTRIBUTING.md), gunakan formulir issue untuk laporan bug dan permintaan fitur, dan jalankan quality gate yang tercantum di sana sebelum membuka pull request. Masalah keamanan harus mengikuti [SECURITY.md](../../SECURITY.md).

## Star History

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="../assets/star-history-dark.png">
    <source media="(prefers-color-scheme: light)" srcset="../assets/star-history-light.png">
    <img src="../assets/star-history-dark.png" width="1200" alt="Blood Office GitHub star history">
  </picture>
</p>

---

## Lisensi dan kredit

[Lisensi MIT](../../LICENSE).

Dibangun untuk ekosistem bahasa [Blood](https://github.com/anomalyco/blood) (Blood berlisensi MIT, `anomalyco/blood`, compiler dan paket `v0.0.30`). Menggunakan paket runtime resmi Blood `ui`, `ui.app`, `ui.desktop`, `zip`, dan `xml`, serta paket `pdf` untuk verifikasi pengujian.
