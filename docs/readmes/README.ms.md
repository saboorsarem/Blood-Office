<div align="center">

<img src="../../assets/icon/blood-office.png" width="120" height="120" alt="Ikon Blood Office">

# Blood Office

[![CI](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml/badge.svg?branch=main)](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml)
[![Keluaran](../assets/badges/release.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Windows](../assets/badges/windows.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Linux](../assets/badges/linux.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![macOS](../assets/badges/macos.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Muat turun](../assets/badges/downloads.svg)](https://github.com/saboorsarem/Blood-Office/releases)
[![bintang](../assets/badges/stars.svg)](https://github.com/saboorsarem/Blood-Office/stargazers)
[![Lesen: MIT](../assets/badges/license.svg)](../../LICENSE)
[![Blood 0.0.30](../assets/badges/blood.svg)](https://github.com/anomalyco/blood)
[![Laman projek](../assets/badges/site.svg)](https://saboorsarem.com)
[![Featured on blood.so](../assets/badges/bloodso.svg)](https://blood.so/)

**Sebuah suite pejabat desktop asli — Writer, Calc, dan Slides — yang ditulis dalam bahasa pengaturcaraan [Blood](https://github.com/anomalyco/blood).**

</div>

## Bahasa

<strong>English</strong> · <a href="README.es.md">Español</a> · <a href="README.pt.md">Português</a> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <strong>Bahasa Melayu</strong> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a> · <a href="README.prs.md">دری</a>

<p align="center">
  <a href="https://x.com/saborsarem"><img src="../assets/badges/x-follow-us.svg" alt="Ikuti kami di X"></a>
</p>

Blood Office menjalankan tiga studio dokumen lengkap di dalam satu tetingkap yang dipercepatkan GPU, di atas pakej `ui` / `ui.app` / `ui.desktop` Blood sendiri (Win32 + Direct3D 12 + DirectWrite pada Windows). Model dokumen, enjin formula hamparan, kodek OpenXML, sokongan CSV/Markdown dan penulis PDF 1.4 ialah fail sumber Blood tulen — tiada Electron, tiada enjin pelayar, tiada runtime C# atau Python dalam aplikasi.

> **Status bahasa:** Blood masih pra-alfa. Blood Office menetapkan pengkompil dan pakej pada **`0.0.30`** dalam `package.blood` dan `package.lock`.


---

## Isi kandungan

- [Tangkapan skrin](#tangkapan-skrin)
- [Studio](#studio)
- [Muat turun dan mula pantas](#muat-turun-dan-mula-pantas)
- [Antara muka baris perintah](#antara-muka-baris-perintah)
- [Membina daripada kod sumber](#membina-daripada-kod-sumber)
- [Pengujian dan pengesahan](#pengujian-dan-pengesahan)
- [Seni bina](#seni-bina)
- [Sokongan format](#sokongan-format)
- [Dokumentasi](#dokumentasi)
- [Skop dan batasan](#skop-dan-batasan)
- [Menyumbang](#menyumbang)
- [Star History](#star-history)
- [Lesen dan penghargaan](#lesen-dan-penghargaan)

---

## Tangkapan skrin

Dirender oleh pipeline native Direct3D 12 + DirectWrite Blood Office (tetingkap 1440×900, skala 2×):

| Writer | Calc |
|---|---|
| ![Blood Office Writer](../screenshots/writer.png) | ![Blood Office Calc](../screenshots/calc.png) |

| Slides | Mod Present |
|---|---|
| ![Blood Office Slides](../screenshots/slides.png) | ![Blood Office Present mode](../screenshots/present.png) |

---

## Studio

### Writer — `src/model.blood`, `src/docx.blood`, `src/pdfout.blood`

- Gaya perenggan (Normal, Tajuk, Subtajuk, Pengepala 1–3, Petikan, Kod), jajaran (kiri, tengah, kanan, jajar rata), tebal, condong, garis bawah, saiz fon, warna teks, serta senarai berpoin dan bernombor.
- Penyuntingan terus pada halaman, navigasi rangka dokumen, cari dan ganti, serta statistik langsung perkataan/aksara/perenggan/halaman.
- Jadual dengan baris dan lajur yang boleh disunting, suis untuk baris pengepala, tebal dan jajaran setiap sel, serta pemilihan sel; ia dieksport sebagai jadual Word sebenar, dirender sebagai grid dalam PDF dan membuat roundtrip melalui jadual paip Markdown.
- Membaca dan menulis **`.docx` (WordprocessingML)** dengan gaya bernama, takrif penomboran, sifat run dan sifat dokumen; juga **Markdown**, teks biasa, **`.bdoc`** asli, dan eksport **PDF 1.4** berbilang halaman (fon Type1 Helvetica/Courier, pengekodan WinAnsi, jadual xref, nombor halaman).

### Calc — `src/calc_model.blood`, `src/formula.blood`, `src/xlsx.blood`, `src/csvcodec.blood`

- Buku kerja berbilang helaian dengan tab helaian (tambah, nama semula, buang, tukar), sisip/padam baris, pengisihan sedar angka, AutoSum, tebal, isian, jajaran dan lima format nombor.
- Bar formula dengan hasil langsung, navigasi kekunci anak panah, pemilihan dengan klik, dan enjin formula recursive-descent yang meliputi rujukan (`A1`, `$B$2`), julat, aritmetik, `%`, perbandingan, penyambungan `&` serta 30+ fungsi (`SUM`, `AVERAGE`, `IF`, `IFERROR`, `AND`, `OR`, `NOT`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `ROUND`, `MOD`, `POWER`, `SQRT`, `CONCAT`, `LEFT`, `RIGHT`, `MID`, `FIND`, `SEARCH`, `SUBSTITUTE`, `VALUE`, `ISNUMBER`, `ISTEXT`, …) dengan pengendalian ralat `#DIV/0!`, `#NAME?`, `#REF!`, `#CYCLE!`, `#NUM!` dan `#VALUE!`.
- Peraturan pemformatan bersyarat bagi setiap lajur (di atas / di bawah / sama dengan satu nombor, dengan pemilih warna) yang menyerlahkan sel yang sepadan berdasarkan nilai yang dinilai; peraturan dikekalkan dalam format `.bsheet` asli.
- Membaca dan menulis **`.xlsx` (SpreadsheetML)** dengan shared strings, sel formula serta hasil cache, bahagian berbilang helaian dan roundtrip gaya (`numFmt`, jajaran, tebal); juga **CSV/TSV** (petikan RFC 4180, medan berbilang baris, pengendalian BOM) dan **`.bsheet`** asli.

### Slides — `src/slides_model.blood`, `src/pptx.blood`

- Enam susun atur (Slide Tajuk, Tajuk + Kandungan, Dua Lajur, Seksyen, Petikan, Kosong), lima pratetap tema, nota penceramah, rel slaid dengan sisip/pendua/padam/susun semula dan penyuntingan sebaris di atas kanvas 16:9.
- Mod **Present** skrin penuh dengan navigasi papan kekunci (`←` `→` `Enter` `PageUp` `PageDown` `Esc`).
- Membaca dan menulis **`.pptx` (PresentationML)** dengan slide master, susun atur, tema, saiz slaid 16:9, bentuk teks DrawingML dan butir, warna sedar kontras dan latar pepejal; juga **`.bslides`** asli.

### Shell kongsi — `src/gui.blood`, `src/app_state.blood`, `src/app_files.blood`, `src/cli.blood`

- Ketiga-tiga dokumen kekal terbuka serentak; bertukar-tukar antara Writer / Calc / Slides tidak pernah membuang kerja.
- Butang Undo / Redo pada krom atas, sejarah undo/redo berasingan untuk setiap studio, dialog Buka/Simpan Win32 asli melalui `ui.desktop`, pintasan (`Ctrl+S`, `Ctrl+Shift+S`, `Ctrl+O`, `Ctrl+N`, `Ctrl+Z`, `Ctrl+Y`, `Esc`), bar status, dialog modal, templat pemula dan penukaran kelompok melalui CLI.
- Ikon aplikasi asli (logo Blood Office berbentuk segi empat sama bersekat lut sinar) dibenamkan sebagai sumber ikon Windows dan diterapkan semasa runtime pada tetingkap, bar tugas dan penukar Alt+Tab.

---

## Muat turun dan mula pantas

### Binaan Windows pra-bina

1. Muat turun **`blood-office-windows-x86_64.zip`** daripada [keluaran terkini](https://github.com/saboorsarem/Blood-Office/releases/latest).
2. Secara pilihan, sahkan ia terhadap `SHA256SUMS.txt` daripada keluaran yang sama:

   ```powershell
   certutil -hashfile blood-office-windows-x86_64.zip SHA256
   ```

3. Ekstrak arkib dan jalankan `blood-office.exe`. Pakej ini membundel `README.md`, `LICENSE`, `CHANGELOG.md` dan dokumen contoh.

**Keperluan:** Windows 10/11 x86-64 dengan Direct3D 12 — GPU perkakasan mahupun penyesuai perisian WARP terbina dalam, kedua-duanya berfungsi.

---

## Antara muka baris perintah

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

| Studio | Input penukaran | Output penukaran |
|---|---|---|
| Writer | `.docx`, `.md`, `.markdown`, `.txt`, `.bdoc` | `.docx`, `.pdf`, `.md`, `.txt`, `.bdoc` |
| Calc | `.xlsx`, `.csv`, `.tsv`, `.bsheet` | `.xlsx`, `.csv`, `.tsv`, `.bsheet` |
| Slides | `.pptx`, `.bslides` | `.pptx`, `.bslides` |

Kod keluar: `0` berjaya, `1` kegagalan penukaran atau I/O, `2` penggunaan tidak sah. Lihat [Panduan Pengguna](../USER_GUIDE.md) untuk contoh dan aliran kerja.

---

## Membina daripada kod sumber

Pengurus pakej Blood mendapatkan `ui`, `ui.app`, `ui.desktop`, `zip` dan `xml` daripada `anomalyco/blood` pada tag `v0.0.30` (`source: .Blood`, terkunci dalam `package.lock`). `pdf` ialah kebergantungan khusus ujian yang digunakan untuk menyemak silang PDF yang dieksport.

### Windows — Visual Studio C++ Build Tools (aliran standard)

Buka **x64 Native Tools Command Prompt untuk VS 2022** dengan Clang 16+ dan `lld-link.exe` pada `PATH`:

```bat
blood pkg lock
blood check
blood lint src/
blood test --engine vm --all-reaching
blood build office.main -o blood-office.exe
blood-office.exe
```

### Windows — LLVM kendiri + Windows SDK (tanpa CRT Visual Studio)

Jika mesin anda mempunyai Clang/LLVM dan Windows 10/11 SDK tetapi tiada pengepala CRT MSVC atau pustaka import, gunakan bootstrap kendiri dalam `build-support/win/` dan `scripts/windows_toolchain.py`:

```sh
python scripts/windows_toolchain.py setup     # build CRT import/startup libs into .blood-win/crt-libs
python scripts/windows_toolchain.py check     # blood check --all-errors
python scripts/windows_toolchain.py lint src/
python scripts/windows_toolchain.py test      # blood test --engine vm --all-reaching
python scripts/windows_toolchain.py build     # native office.main -> .blood-win/blood-office.exe (+ PE TLS fixup)
python scripts/windows_toolchain.py run -- --write-samples examples
```

Bootstrap ini menyediakan shim pengepala CRT (termasuk `intrin.h` yang meneruskan ke `immintrin.h` Clang sendiri supaya `wchar.h` SDK 26100 dapat melihat jenis AVX2 tanpa pengepala inline-asm MSVC), `mainCRTStartup` yang menjalankan pemula `.CRT$XCA`…`.CRT$XCZ`, `__chkstk` yang benar-benar mengesan halaman, sauh TLS, stub `wmemchr` untuk tapak panggilan `dllimport` ucrt 26100, pustaka import bersih yang dijana daripada eksport DLL sistem, dan pembaikan PE pasca pautan yang menghalakan `_tls_used` ke sempadan `.tls` yang dipautkan. Skrip juga memasang shim pengepala di dalam pokok include sumber Clang dan membina pelancar kecil tanpa CRT (`scripts/cc_include_shim.c`) yang meletakkannya di awal melalui `-I` sebelum imbasan C pakej luaran Blood. CI pada `windows-latest` menggunakan laluan `python scripts/windows_toolchain.py build -o blood-office.exe` yang sama. Pembalut PowerShell tersedia sebagai `scripts/build-windows.ps1` dan `scripts/test-windows.ps1`. Lihat [docs/ARCHITECTURE.md](../ARCHITECTURE.md#5-windows-native-bootstrap) untuk rasional teknikalnya.

Ikon boleh laku dan pembantu ikon tetingkap masa jalan adalah sebahagian daripada pakej itu sendiri: `package.blood` memautkan `assets/icon/blood-office.res.lib` (dikompil daripada `blood-office.rc` + `blood-office.ico`) dan mengkompil `build-support/icon/window_icon.c`. Selepas menukar logo, jana semula ICO, fail sumber dan penjenamaan web dengan `python scripts/build_icon_res.py --web`.

### macOS dan Linux

Gunakan aliran Blood standard (`blood pkg lock && blood test --engine vm --all-reaching && blood build office.main -o blood-office`) dengan keperluan `pkg/ui` upstream:

- **macOS 15+ Apple Silicon:** Xcode Command Line Tools 16.3+.
- **Linux x86-64:** Clang 19+, pemacu Vulkan, `wgpu-native` v29 dan pakej pembangunan untuk Wayland, XCB, xkbcommon, FreeType, HarfBuzz dan Fontconfig.

Dialog fail asli melalui `ui.desktop` dilaksanakan pada Windows dan macOS. Pada Linux, `ui.desktop` upstream memulangkan `Unsupported` untuk dialog, jadi gunakan `--convert` dan `--write-samples` di sana.

---

## Pengujian dan pengesahan

```sh
blood test --engine vm --all-reaching     # 30 unit, roundtrip, formula, codec, and state tests
blood lint src/                           # static lint (exit 0, no warnings)
python scripts/validate_samples.py <dir>  # independent parser validation of generated files
```

Apakah yang disahkan pada setiap push dan pull request ([`.github/workflows/windows.yml`](../../.github/workflows/windows.yml)):

1. **Analisis statik:** `blood pkg lock`, `blood check` dan `blood lint src/`.
2. **Rangka ujian VM Blood (30 ujian):** model dokumen, roundtrip Markdown/CSV/JSON, undo/redo dan peralihan status GUI tulen, keutamaan/fungsi/kitaran/pengendalian ralat formula, serta roundtrip enkod→dekod `.docx`/`.xlsx`/`.pptx`. Bait PDF yang dieksport dihurai oleh pakej `pdf` Blood yang bebas.
3. **Binaan Windows asli:** dikompil pada `windows-latest` melalui tindanan `ui` Blood yang sebenar, disemak untuk sumber ikon terbenam dan diuji melalui ujian asap CLI (`--version`, `--help`, `--write-samples`, penukaran dan kod keluar ralat).
4. **Semakan antaraoperasi bebas:** `scripts/validate_samples.py` membuka fail `.docx`, `.xlsx`, `.pptx`, `.pdf`, `.csv`, `.md` dan JSON asli yang dijana dan ditukar dengan `python-docx`, `openpyxl`, `python-pptx` dan `pypdf`, dengan mengesahkan gaya, penomboran, formula, nilai cache, format nombor, geometri slaid dan teks yang diekstrak.
5. **Semakan visual dan tetingkap:** tangkapan luar skrin `--headless-render` (tangkapan skrin di atas) dan ujian kitaran hayat Win32 yang meliputi penciptaan tetingkap, tangkapan `PrintWindow` dan keluar `WM_CLOSE` yang bersih.

---

## Seni bina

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

Logik tulen, kodek dan peralihan status tidak mengisytiharkan `needs` hos, jadi ia berjalan pada enjin VM Blood; I/O terhad pada shell (`gui.blood`, `app_files.blood`) dan CLI. Baca [docs/ARCHITECTURE.md](../ARCHITECTURE.md) untuk gambar rajah lapisan, butiran pipeline OOXML/PDF, bootstrap TLS Windows dan timbang tara reka bentuk.

---

## Sokongan format

| Format | Studio | Import | Eksport | Nota |
|---|---|---|---|---|
| `.docx` | Writer | Ya | Ya | Gaya, penomboran, jajaran, sifat run, sifat teras, jadual |
| `.pdf` | Writer | — | Ya | PDF 1.4, A4, fon Type1 Helvetica/Courier, teks boleh diekstrak, grid jadual |
| `.md`, `.txt` | Writer | Ya | Ya | Tajuk, petikan, pagar kod, senarai, penanda penekanan, jadual paip |
| `.html`, `.htm` | Writer | Ya | — | Tajuk, perenggan, senarai, petikan, entiti dan jadual menjadi kandungan Writer |
| `.bdoc` | Writer | Ya | Ya | JSON asli tanpa kehilangan |
| `.xlsx` | Calc | Ya | Ya | Shared strings, formula dengan nilai cache, gaya, berbilang helaian |
| `.csv`, `.tsv` | Calc | Ya | Ya | Petikan RFC 4180; eksport menulis nilai yang dinilai bagi helaian aktif |
| `.bsheet` | Calc | Ya | Ya | JSON asli tanpa kehilangan |
| `.pptx` | Slides | Ya | Ya | Master, susun atur, tema, 16:9, bentuk teks DrawingML |
| `.bslides` | Slides | Ya | Ya | JSON asli tanpa kehilangan |

Format binari legasi (`.doc`, `.xls`, `.ppt`) dan arkib tersulit tidak disokong. Matriks penuh ciri demi ciri terdapat dalam [docs/COMPATIBILITY.md](../COMPATIBILITY.md).

---

## Dokumentasi

| Dokumen | Kandungan |
|---|---|
| [Panduan Pengguna](../USER_GUIDE.md) | Lawatan studio, rujukan formula, pintasan, contoh CLI, penyelesaian masalah |
| [Seni bina](../ARCHITECTURE.md) | Lapisan, peta modul, pipeline OOXML/PDF, bootstrap Windows, titik sambungan |
| [Matriks Keserasian](../COMPATIBILITY.md) | Status import/eksport/pemeliharaan untuk setiap format dan ciri |
| [Menyumbang](../../CONTRIBUTING.md) | Persediaan pembangunan, konvensyen pengekodan, gerbang kualiti, proses keluaran |
| [Log Perubahan](../../CHANGELOG.md) | Sejarah keluaran dalam format Keep a Changelog |
| [Polisi Keselamatan](../../SECURITY.md) | Versi yang disokong dan pelaporan kerentanan secara peribadi |
| [Sokongan](../../SUPPORT.md) | Tempat untuk bertanya dan melaporkan masalah |
| [Tatakelakuan](../../CODE_OF_CONDUCT.md) | Jangkaan komuniti (Contributor Covenant 2.1) |

---

## Skop dan batasan

Blood Office ialah aplikasi asli yang agak besar, bukan klon Microsoft Office yang lengkap cirinya. Sempadan yang disengajakan bagi model dan kodek semasa:

- **Writer:** pemformatan disimpan setiap perenggan (satu gaya, bendera tebal/condong/garis bawah, saiz dan warna); jadual menyimpan satu bendera tebal/jajaran setiap sel. Imej terapung, pengepala/pengaki, nota kaki, perubahan yang disuri dan fon terbenam tidak dipulihkan semula (round-trip); run sebaris daripada fail `.docx` luar diratakan semasa diimport.
- **Calc:** formula dinilai setiap sel atas permintaan dengan penjaga kedalaman kitaran; peraturan pemformatan bersyarat dikekalkan dalam format `.bsheet` asli, belum lagi dalam eksport `.xlsx`. Rujukan silang helaian, nama takrifan, jadual pangsi, carta dan makro tidak dilaksanakan. Lebar lajur tetap pada skrin.
- **Slides:** slaid distrukturkan di sekitar pemegang tempat teks, nota penceramah, latar dan aksen; bentuk bebas, media terbenam dan animasi berada di luar skop, dan nota penceramah tidak ditulis ke dalam `.pptx`.
- **Platform:** Blood itu sendiri masih pra-alfa, dan `ui` pada Windows masih eksperimental di upstream (D3D12 + DirectWrite).

---

## Menyumbang

Isu dan pull request dialu-alukan. Mulakan dengan [CONTRIBUTING.md](../../CONTRIBUTING.md), gunakan borang isu untuk laporan pepijat dan permintaan ciri, dan jalankan gerbang kualiti yang tersenarai di sana sebelum membuka pull request. Isu keselamatan patut mengikuti [SECURITY.md](../../SECURITY.md).

## Star History

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="../assets/star-history-dark.png">
    <source media="(prefers-color-scheme: light)" srcset="../assets/star-history-light.png">
    <img src="../assets/star-history-dark.png" width="1200" alt="Blood Office GitHub star history">
  </picture>
</p>

---

## Lesen dan penghargaan

[Lesen MIT](../../LICENSE).

Dibina untuk ekosistem bahasa [Blood](https://github.com/anomalyco/blood) (Blood dilesenkan MIT, `anomalyco/blood`, pengkompil dan pakej `v0.0.30`). Menggunakan pakej runtime rasmi Blood `ui`, `ui.app`, `ui.desktop`, `zip` dan `xml`, serta pakej `pdf` untuk pengesahan ujian.
