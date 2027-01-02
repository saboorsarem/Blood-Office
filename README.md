<div align="center">

<img src="assets/icon/blood-office.png" width="120" height="120" alt="Blood Office icon">

# Blood Office

[![CI](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml/badge.svg?branch=main)](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml)
[![Release](docs/assets/badges/release.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Windows](docs/assets/badges/windows.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Linux](docs/assets/badges/linux.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![macOS](docs/assets/badges/macos.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Downloads](docs/assets/badges/downloads.svg)](https://github.com/saboorsarem/Blood-Office/releases)
[![GitHub stars](docs/assets/badges/stars.svg)](https://github.com/saboorsarem/Blood-Office/stargazers)
[![License: MIT](docs/assets/badges/license.svg)](LICENSE)
[![Blood 0.0.30](docs/assets/badges/blood.svg)](https://github.com/anomalyco/blood)
[![Project site](docs/assets/badges/site.svg)](https://saboorsarem.com)
[![Featured on blood.so](docs/assets/badges/bloodso.svg)](https://blood.so/)

**A native desktop office suite — Writer, Calc, and Slides — written in the [Blood](https://github.com/anomalyco/blood) programming language.**

<img src="docs/screenshots/banner.png" width="900" alt="Blood Office — native desktop office suite banner">

<strong>English</strong> · <a href="docs/readmes/README.es.md">Español</a> · <a href="docs/readmes/README.pt.md">Português</a> · <a href="docs/readmes/README.de.md">Deutsch</a> · <a href="docs/readmes/README.fr.md">Français</a> · <a href="docs/readmes/README.zh-CN.md">简体中文</a> · <a href="docs/readmes/README.zh-TW.md">繁體中文</a> · <a href="docs/readmes/README.ko.md">한국어</a> · <a href="docs/readmes/README.ja.md">日本語</a> · <a href="docs/readmes/README.ar.md">العربية</a> · <a href="docs/readmes/README.ru.md">Русский</a> · <a href="docs/readmes/README.it.md">Italiano</a> · <a href="docs/readmes/README.nl.md">Nederlands</a> · <a href="docs/readmes/README.pl.md">Polski</a> · <a href="docs/readmes/README.cs.md">Čeština</a> · <a href="docs/readmes/README.id.md">Bahasa Indonesia</a> · <a href="docs/readmes/README.ms.md">Bahasa Melayu</a> · <a href="docs/readmes/README.th.md">ไทย</a> · <a href="docs/readmes/README.hi.md">हिन्दी</a> · <a href="docs/readmes/README.he.md">עברית</a> · <a href="docs/readmes/README.vi.md">Tiếng Việt</a> · <a href="docs/readmes/README.tr.md">Türkçe</a> · <a href="docs/readmes/README.hu.md">Magyar</a> · <a href="docs/readmes/README.prs.md">دری</a>

<a href="https://x.com/saborsarem"><img src="docs/assets/badges/x-follow.svg" alt="Follow me on X"></a>

</div>

> **Featured on [blood.so](https://blood.so/)** — Blood Office is listed in the Featured section of the Blood ecosystem directory: *“Write a report, crunch numbers and build a slide deck in one desktop app.”*

Blood Office runs three full document studios inside one GPU-accelerated window on Blood's own `ui` / `ui.app` / `ui.desktop` packages (Win32 + Direct3D 12 + DirectWrite on Windows, Vulkan on Linux, Metal on macOS). Document models, the spreadsheet formula engine, OpenXML codecs, CSV/Markdown support, and the PDF 1.4 writer are pure Blood source files — no Electron, no browser engine, no C# or Python runtime in the app.


> **Language status:** Blood is pre-alpha. Blood Office pins compiler and packages to **`0.0.30`** in `package.blood` and `package.lock`.


---

## Table of contents

- [Screenshots](#screenshots)
- [Studios](#studios)
- [Download and quick start](#download-and-quick-start)
- [Command-line interface](#command-line-interface)
- [Building from source](#building-from-source)
- [Testing and verification](#testing-and-verification)
- [Architecture](#architecture)
- [Format support](#format-support)
- [Documentation](#documentation)
- [Scope and limitations](#scope-and-limitations)
- [Contributing](#contributing)
- [Star history](#star-history)
- [License and credits](#license-and-credits)

---

## Screenshots

Illustrative banner: `docs/screenshots/banner.png` (promotional artwork, not a UI capture).

Rendered by Blood Office's native Direct3D 12 + DirectWrite pipeline (1440×900 window, 2× scale):

| Writer | Calc |
|---|---|
| ![Blood Office Writer](docs/screenshots/writer.png) | ![Blood Office Calc](docs/screenshots/calc.png) |

| Slides | Present mode |
|---|---|
| ![Blood Office Slides](docs/screenshots/slides.png) | ![Blood Office Present mode](docs/screenshots/present.png) |

---

## Studios

### Writer — `src/model.blood`, `src/docx.blood`, `src/pdfout.blood`

- Paragraph styles (Normal, Title, Subtitle, Heading 1–3, Quote, Code), alignment (left, center, right, justify), bold, italic, underline, font sizing, text colors, bullet and numbered lists.
- Direct on-page editing, document outline navigator, find and replace, live word/character/paragraph/page statistics.
- Tables with editable rows and columns, a header-row toggle, per-cell bold and alignment, and cell selection; they export as real Word tables, render as grids in the PDF, and round-trip through Markdown pipe tables.
- Reads and writes **`.docx` (WordprocessingML)** with named styles, numbering definitions, run properties, document properties, and tables; also **Markdown**, plain text, native **`.bdoc`**, and multi-page **PDF 1.4** export (Helvetica/Courier Type1 fonts, WinAnsi encoding, xref table, page numbers).

### Calc — `src/calc_model.blood`, `src/formula.blood`, `src/xlsx.blood`, `src/csvcodec.blood`

- Multi-sheet workbooks with sheet tabs (add, rename, remove, switch), row insert/delete, numeric-aware sorting, AutoSum, bold, fills, alignment, and five number formats.
- Formula bar with live results, arrow-key navigation, click selection, and a recursive-descent formula engine covering references (`A1`, `$B$2`), ranges, arithmetic, `%`, comparisons, `&` concatenation, and 30+ functions (`SUM`, `AVERAGE`, `IF`, `IFERROR`, `AND`, `OR`, `NOT`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `ROUND`, `MOD`, `POWER`, `SQRT`, `CONCAT`, `LEFT`, `RIGHT`, `MID`, `FIND`, `SEARCH`, `SUBSTITUTE`, `VALUE`, `ISNUMBER`, `ISTEXT`, …) with `#DIV/0!`, `#NAME?`, `#REF!`, `#CYCLE!`, `#NUM!`, and `#VALUE!` error handling.
- Conditional formatting rules per column (above / below / equal to a number, with a color picker) that highlight matching cells from their evaluated value; rules persist in the native `.bsheet` format.
- Reads and writes **`.xlsx` (SpreadsheetML)** with shared strings, formula cells plus cached results, multi-sheet parts, and style roundtrip (`numFmt`, alignment, bold); also **CSV/TSV** (RFC 4180 quoting, multiline fields, BOM handling) and native **`.bsheet`**.

### Slides — `src/slides_model.blood`, `src/pptx.blood`

- Six layouts (Title Slide, Title + Content, Two Column, Section, Quote, Blank), five theme presets, speaker notes, slide rail with insert/duplicate/delete/reorder, and inline editing on a 16:9 canvas.
- Full-screen **Present** mode with keyboard navigation (`←` `→` `Space` `Enter` `PageUp` `PageDown` `Esc`).
- **Presenter View** with the next slide, speaker notes and a clock, while a second window shows the slides to the audience.
- Reads and writes **`.pptx` (PresentationML)** with slide master, layout, theme, 16:9 slide size, DrawingML text shapes and bullets, contrast-aware colors, and solid backgrounds; also native **`.bslides`**.

### Shared shell — `src/gui.blood`, `src/app_state.blood`, `src/app_files.blood`, `src/cli.blood`

- All three documents stay open at once; switching Writer / Calc / Slides never discards work.
- Undo / Redo buttons in the top chrome, separate undo/redo history per studio, native Win32 Open/Save dialogs via `ui.desktop`, shortcuts (`Ctrl+S`, `Ctrl+Shift+S`, `Ctrl+O`, `Ctrl+N`, `Ctrl+Z`, `Ctrl+Y`, `Esc`), status bar, modal dialogs, starter templates, and batch CLI conversion.
- Native application icon (the transparent rounded-square Blood Office logo) embedded as a Windows icon resource and applied to the window, taskbar, and Alt+Tab switcher at runtime.
- **Simple shell (v0.17.0):** each studio opens with **one toolbar row** of everyday actions and no ribbon — Writer: Open, Save, Normal / Heading 1 / Heading 2, B / I / U, bullet and numbered lists, alignment, **Panel**, **More**; Calc: Open, Save, B, $, %, alignment, Σ Sum, A→Z, **More**; Slides: Open, Save, + Slide, Duplicate, Delete, Text Box, Picture, ▶ Present, **Panel**, **More**.
- **More** opens the full tabbed menus — Writer: File / Home / Insert / Draw / Design / Layout / References / Mailings / Review / View; Calc: Home / Insert / Page Layout / Formulas / Data / Review / View; Slides: File / Home / Insert / Draw / Design / Transitions / Animations / Slide Show / Record / Review / View — and **Less** closes them again.
- **Panel** opens the side panel on request; the Writer outline (under **More → View → Outline**) and the side panels start closed. Working zoom (Ctrl+= / Ctrl+- / Ctrl+0, status-bar − / +, and fit-width / fit-page under **More → View**, 25–400% stored per Writer document tab), multi-document tabs, a merged single-row top bar with window controls, and a compact dark palette with a blue accent.
- **Slides effects:** 14 transition presets with duration and on-click/after timing, 9 animation presets with start mode, duration and delay, Apply To All, eight design themes, 16:9 / 4:3 size, slide sorter and outline views; transitions and animations round-trip through `.pptx`.
- **Slides shape kinds:** pictures (embedded media parts + relationships), tables (DrawingML `a:tbl`) and group containers (`p:grpSp`) alongside text, title, subtitle, body and rect shapes; group/ungroup, group-aware move/resize/rotate/delete, and Insert -> Pictures / Table actions.
- **Slides canvas painting (v0.10.0):** picture shapes decode PNG/JPEG/GIF/WebP/BMP/QOI/PPM bytes to RGBA with the pure-Blood `image` package and paint on the canvas and in Present mode at full resolution, where they are placed; drag to move them and drag the corner to resize; table shapes paint as a bordered grid with a bold header row; the inspector edits table cells and scales groups (-/+).
- **Slides nested groups (v0.11.0):** groups form a tree, so a group of groups nests in the model and in `.pptx` (`p:grpSp` inside `p:grpSp`); Group +/- and group drag transform the whole subtree, and the inspector prints the group path.
- **Slides shape model:** every slide owns a shape list (stable ids, kind, geometry, rotation, text, fill) instantiated from the layout on 16:9 and 4:3; shapes can be selected, moved, resized, rotated, duplicated, deleted, arranged (front/back/forward/backward), aligned (6 anchors) and distributed, and animations bind to the selected shape id and round-trip through `<p:timing>` (`spTgt spid`).
- **Calc data tools:** Remove Duplicates keeps the first row of each duplicate set, Text to Columns splits a column on a delimiter, and Pivot Summary groups rows by the current column and aggregates the next one (Sum / Count / Average) into a new sheet.
- **Calc Data tools (v0.10.0):** Subtotals insert a bold label + SUM row after each group, Consolidate merges the other sheets by label, Flash Fill learns a transform from the column to the left, Group/Ungroup rows write Excel outline levels, What-If opens a Goal Seek dialog with a +/-20% preview, and Validate Numbers adds a whole-number rule that blocks bad entries. Data validation rules and row outlines round-trip through `.xlsx`.
- **Calc power tools:** editable Name Box, formula bar cancel/enter controls, sheet Sum / Average / Count in the status bar, gridlines / formula bar / headings toggles, Freeze Panes, and 25+ Excel-compatible functions (SUMIF, COUNTIF, VLOOKUP, INDEX, MATCH, CHOOSE, MEDIAN, PRODUCT, ROUNDUP, CEILING, REPT, PROPER, REPLACE, NA …).
- **Writer tools:** page-color themes, watermark, table of contents from headings, footnotes and citations on the document model (real `word/footnotes.xml` and CITATION fields in DOCX, plus a footnote/references block in PDF export), and pen presets for the Draw tab.
- **Writer layout (v0.10.0):** 1/2/3 columns, page borders, line numbers and hyphenation toggles that round-trip through DOCX (`w:cols`, `w:pgBorders`, `w:lnNumType`, `w:background`), and a VML watermark in the exported header.
- **Formula engine:** 60+ Excel-compatible functions including SUMIF/COUNTIF/AVERAGEIF, VLOOKUP/HLOOKUP/XLOOKUP, INDEX/MATCH/CHOOSE, date serials (DATE/YEAR/MONTH/DAY), financial (PMT/FV/PV/NPV), statistics (MEDIAN/STDEV/VAR), text (CONCAT/FIND/SEARCH/MID/LEFT/RIGHT/SUBSTITUTE/TRIM/REPT/PROPER/REPLACE) with Excel error codes.

---

## Download and quick start

| Platform | Asset | Status |
| --- | --- | --- |
| Windows x64 (10/11, Direct3D 12) | `blood-office-windows-x86_64.zip`, `blood-office-v0.17.0.exe` | Stable |
| Linux x86-64 (glibc 2.34+, Vulkan) | `blood-office-linux-x86_64.AppImage`, `blood-office-linux-x86_64.tar.gz` | Stable — file dialogs need `xdg-desktop-portal` |
| macOS arm64 (15+, Metal) | `blood-office-macos-arm64.zip` | Verified — not notarised, [open it once by hand](#macos-build) |
| macOS x86-64 (15+, Metal) | `blood-office-macos-x86_64.zip` | Tested in CI on an Intel Mac, in releases after 0.16.0 — not notarised, [open it once by hand](#macos-build) |

### macOS build

Unzip `blood-office-macos-arm64.zip` on Apple Silicon, or `blood-office-macos-x86_64.zip` on an Intel Mac, and move `Blood Office.app` to Applications. The app is not signed with an Apple Developer ID, so macOS blocks the first launch of a downloaded copy: try to open it once, then choose **Open Anyway** in System Settings → Privacy & Security.

Open documents from inside the app. Double-clicking a document in Finder does not open it in Blood Office yet.

### Prebuilt Linux build

Make the AppImage executable and run it:

```sh
chmod +x blood-office-linux-x86_64.AppImage
./blood-office-linux-x86_64.AppImage
```

The `.tar.gz` holds the same binary with its library, menu entry and icon. To add Blood Office to the menu of your user:

```sh
mkdir -p ~/.local
tar -xzf blood-office-linux-x86_64.tar.gz --strip-components=1 -C ~/.local
```

### Prebuilt Windows build

1. Download **`blood-office-windows-x86_64.zip`** from the [latest release](https://github.com/saboorsarem/Blood-Office/releases/latest).
2. Optionally verify it against `SHA256SUMS.txt` from the same release:

   ```powershell
   certutil -hashfile blood-office-windows-x86_64.zip SHA256
   ```

3. Extract the archive and run `blood-office.exe`. The package bundles `README.md`, `LICENSE`, `CHANGELOG.md`, and sample documents.

**Requirements:** Windows 10/11 x86-64 with Direct3D 12 — a hardware GPU or the built-in WARP software adapter both work.

---

## Command-line interface

```text
blood-office                           Launch the GUI (Writer)
blood-office <file>                    Open a document in the GUI
blood-office --tab writer|calc|slides  Launch the GUI on a specific studio
blood-office slides --present          Launch directly into slide show mode
blood-office --convert <in> <out>      Convert a document (format chosen by extension)
blood-office --info <file> [--json]    Print a document summary (headings, sheets, slides)
blood-office read <file> [--json]      Read a document into markdown or JSON (pdf/docx/xlsx/pptx/html)
blood-office --merge <tpl> <csv> <dir> [--pdf]
                                       Merge a template with CSV recipients into .docx or .pdf files
blood-office docs read <file> [--range A-B]
                                       Print Writer paragraphs as JSON
blood-office docs apply <file> --ops <f>
                                       Apply atomic paragraph/table ops in place
blood-office docs compare <orig> <rev> [--out <redline.docx>]
                                       Compare two .docx files into a redline with tracked changes
blood-office sheet read <file>         Print sheets, cells, and rules as JSON
blood-office sheet apply <file> --ops <f>
                                       Apply atomic cell/rule ops in place
blood-office slides replace <file> --ops <f>
                                       Apply slide title/body/notes ops in place
blood-office mcp                       Run the MCP JSON-RPC stdio server for coding agents
blood-office --write-samples <dir>     Write sample files in every supported format
blood-office --version                 Print version information
blood-office --help                    Show help
```

| Studio | Conversion inputs | Conversion outputs |
|---|---|---|
| Writer | `.docx`, `.md`, `.markdown`, `.txt`, `.bdoc`, `.odt` (read) | `.docx`, `.pdf`, `.md`, `.txt`, `.bdoc` |
| Calc | `.xlsx`, `.ods` (read), `.csv`, `.tsv`, `.bsheet` | `.xlsx`, `.csv`, `.tsv`, `.bsheet` |
| Slides | `.pptx`, `.odp` (read), `.bslides` | `.pptx`, `.bslides` |
| Reader (`read`, and `--convert` to `.md`/`.txt`/`.json`) | `.pdf` (born-digital), `.docx`, `.xlsx`, `.pptx`, `.html`, `.md`, `.txt` | `.md`, `.txt`, `.json` |

Exit codes: `0` success, `1` conversion or I/O failure, `2` invalid usage. See the [User Guide](docs/USER_GUIDE.md) for examples and workflows.

---

### Agent automation

Beyond the flags above, Blood Office ships an agent surface: `docs apply`, `sheet apply`, and `slides replace` take a JSON array of atomic operations (paragraph edits, cell and rule updates, slide title/body/notes) and rewrite the file in place only when every operation validates. `docs compare` reads two Writer documents and exports a redline `.docx` carrying `<w:ins>` and `<w:del>` tracked revisions. `blood-office mcp` runs a JSON-RPC 2.0 stdio Model Context Protocol server exposing the same operations as tools, and `skills/blood-office/SKILL.md` documents the whole surface for coding agents.

## Building from source

Blood's package manager fetches `ui`, `ui.app`, `ui.desktop`, `zip`, and `xml` from `anomalyco/blood` at tag `v0.0.30` (`source: .Blood`, locked in `package.lock`). `pdf` is a runtime dependency: the document reader uses its parser for PDF text extraction, and the tests cross-check exported PDFs with it.

### Windows — Visual Studio C++ Build Tools (standard flow)

Open an **x64 Native Tools Command Prompt for VS 2022** with Clang 16+ and `lld-link.exe` on `PATH`:

```bat
blood pkg lock
blood check
blood lint src/
blood test --engine vm --all-reaching
blood build office.main -o blood-office.exe
blood-office.exe
```

### Windows — standalone LLVM + Windows SDK (no Visual Studio CRT)

If your machine has Clang/LLVM and the Windows 10/11 SDK but no MSVC CRT headers or import libraries, use the self-contained bootstrap in `build-support/win/` and `scripts/windows_toolchain.py`:

```sh
python scripts/windows_toolchain.py setup     # build CRT import/startup libs into .blood-win/crt-libs
python scripts/windows_toolchain.py check     # blood check --all-errors
python scripts/windows_toolchain.py lint src/
python scripts/windows_toolchain.py test      # blood test --engine vm --all-reaching
python scripts/windows_toolchain.py build     # native office.main -> .blood-win/blood-office.exe (+ PE TLS fixup)
python scripts/windows_toolchain.py run -- --write-samples examples
```

The bootstrap provides CRT header shims (including an `intrin.h` that forwards to Clang's own `immintrin.h` so SDK 26100's `wchar.h` sees AVX2 types without MSVC's inline-asm headers), a `mainCRTStartup` that runs `.CRT$XCA`…`.CRT$XCZ` initializers, a real page-probing `__chkstk`, TLS anchors, a `wmemchr` stub for ucrt 26100 `dllimport` call sites, clean import libraries generated from system DLL exports, and a post-link PE fixup that points `_tls_used` at the linked `.tls` bounds. The script also installs the header shims inside Clang's resource include tree and builds a small CRT-free launcher (`scripts/cc_include_shim.c`) that prepends them via `-I` before Blood's external-package C scan. CI on `windows-latest` uses this same `python scripts/windows_toolchain.py build -o blood-office.exe` path. PowerShell wrappers are available as `scripts/build-windows.ps1` and `scripts/test-windows.ps1`. See [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md#5-windows-native-bootstrap) for the technical rationale.

The executable's icon and the runtime window-icon helper are part of the package itself: `package.blood` links `assets/icon/blood-office.res.lib` (compiled from `blood-office.rc` + `blood-office.ico`) and compiles `build-support/icon/window_icon.c`. After changing the logo, regenerate the ICO, resource file, and web branding with `python scripts/build_icon_res.py --web`.

### macOS and Linux

On Ubuntu 22.04 or newer, `scripts/linux-build-deps.sh` installs what the build needs as root, and `scripts/build-linux.sh` builds the AppImage and the `.tar.gz` in `dist/`.

Use the standard Blood flow (`blood pkg lock && blood test --engine vm --all-reaching && blood build office.main -o blood-office`) with upstream `pkg/ui` requirements:

- **macOS 15+ Apple Silicon:** Xcode Command Line Tools 16.3+. `python3 scripts/build_macos_app.py` writes `Blood Office.app` and `blood-office-macos-arm64.zip` to `dist/`, and `scripts/smoke-macos.sh` tests them.
- **macOS 15+ Intel:** Xcode Command Line Tools 16.3+. Blood has no compiler for Intel Macs, so run `blood build office.main --target macos-x64 --emit ir -o target/macos-x64-ir` on Linux or Apple Silicon and copy that folder over. On the Intel Mac, `python3 scripts/build_macos_app.py --ir target/macos-x64-ir` then writes `Blood Office.app` and `blood-office-macos-x86_64.zip`.
- **Linux x86-64:** Clang 19+, a Vulkan driver, `wgpu-native` v29, and development packages for Wayland, XCB, xkbcommon, FreeType, HarfBuzz, Fontconfig, and D-Bus.

Native file dialogs and links go through `ui.desktop` on Windows and macOS, and through `xdg-desktop-portal` on Linux, so the desktop's own file chooser opens. Linux needs the portal service and a file chooser backend, which GNOME and KDE install by default.

---

## Testing and verification

```sh
blood test --engine vm --all-reaching     # 196 unit, roundtrip, formula, codec, and state tests
blood lint src/                           # static lint (exit 0, no warnings)
python scripts/validate_samples.py <dir>  # independent parser validation of generated files
```

What is verified on every push and pull request ([`.github/workflows/windows.yml`](.github/workflows/windows.yml)):

1. **Static analysis:** `blood pkg lock`, `blood check`, and `blood lint src/`.
2. **Blood VM test suite (196 tests):** document models, Markdown/CSV/JSON roundtrips, undo/redo and pure GUI state transitions, cross-sheet formulas and conditional/lookup functions, formula precedence/functions/cycles/error handling, JSON ops, and `.docx`/`.xlsx`/`.pptx` encode→decode roundtrips. Exported PDF bytes are parsed by Blood's independent `pdf` package.
3. **Native Windows build:** compiled on `windows-latest` through Blood's real `ui` stack, checked for an embedded icon resource, and exercised by the CLI smoke test (`--version`, `--help`, `--write-samples`, conversions, and error exit codes).
4. **Independent interoperability checks:** `scripts/validate_samples.py` opens the generated and converted `.docx`, `.xlsx`, `.pptx`, `.pdf`, `.csv`, `.md`, and native JSON files with `python-docx`, `openpyxl`, `python-pptx`, and `pypdf`, asserting styles, numbering, formulas, cached values, number formats, slide geometry, and extracted text.
5. **Visual and window checks:** offscreen `--headless-render` captures (the screenshots above) and a Win32 lifecycle test covering window creation, `PrintWindow` capture, and clean `WM_CLOSE` exit.

---

## Architecture

```text
src/
  main.blood           Entry point: CLI dispatch vs native GUI, capability layers
  cli.blood            --convert, --info, --merge, docs/sheet/slides commands, --write-samples, --version, --help, tab/present flags
  ops.blood            Atomic JSON ops application for docs, sheets, and slides
  mcp.blood            MCP JSON-RPC 2.0 stdio server for coding agents
  odf.blood            Read-only ODF import (.odt, .ods, .odp)
  docreader.blood      Native document reader: PDF text + needs_ocr, HTML, XLSX and PPTX to markdown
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
  gui_theme.blood      Design tokens, styles, tabbed-menu helpers
  gui_simple.blood     One-row toolbar shown while the menus are closed
  gui_writer.blood     Writer tabbed menus, outline rail, A4 canvas, inspector
  gui_page.blood       Writer page: drawing and input
  writer_layout.blood  Lines and pages
  writer_edit.blood    Cursor, selection and edits
  gui_calc.blood       Calc tabbed menus, formula bar, grid, sheet tabs
  gui_slides.blood     Slides tabbed menus, thumbnails, 16:9 canvas, inspector, Present mode
  presenter.blood      Presenter View and the audience window
  gui.blood            App shell, modals, status bar, shortcuts, update loop
  linux_portal.blood   LinuxPortal service: file dialogs and links over xdg-desktop-portal
  win_icon.blood       WindowIcon service: applies the exe icon to the native window at startup
assets/icon/           Logo source, multi-size .ico, .rc and compiled icon resource (.res.lib)
build-support/win/     Optional CRT bootstrap and header shims for minimal Windows hosts
build-support/icon/    Portable runtime window-icon installer (Win32 WM_SETICON helper)
scripts/               Toolchain, icon build, validation, and release helpers
docs/                  Architecture, user guide, compatibility matrix, project site
examples/              Sample files generated by Blood Office itself
```

Pure logic, codecs, and state transitions declare no host `needs`, so they run on Blood's VM engine; I/O is confined to the shell (`gui.blood`, `app_files.blood`) and CLI. Read [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md) for layer diagrams, OOXML/PDF pipeline details, the Windows TLS bootstrap, and design trade-offs.

---

## Format support

| Format | Studio | Import | Export | Notes |
|---|---|---|---|---|
| `.docx` | Writer | Yes | Yes | Styles, numbering, alignment, run properties, core properties, tables |
| `.pdf` | Writer | — | Yes | PDF 1.4, A4, Helvetica/Courier Type1 fonts, extractable text, table grids |
| `.md`, `.txt` | Writer | Yes | Yes | Headings, quotes, code fences, lists, emphasis markers, pipe tables |
| `.html`, `.htm` | Writer | Yes | — | Headings, paragraphs, lists, quotes, entities, and tables become Writer content |
| `.bdoc` | Writer | Yes | Yes | Lossless native JSON |
| `.xlsx` | Calc | Yes | Yes | Shared strings, formulas with cached values, styles, multiple sheets |
| `.csv`, `.tsv` | Calc | Yes | Yes | RFC 4180 quoting; export writes evaluated values of the active sheet |
| `.bsheet` | Calc | Yes | Yes | Lossless native JSON |
| `.pptx` | Slides | Yes | Yes | Master, layout, theme, 16:9, DrawingML text shapes |
| `.bslides` | Slides | Yes | Yes | Lossless native JSON |

Legacy binary formats (`.doc`, `.xls`, `.ppt`) and encrypted archives are not supported. The full feature-by-feature matrix lives in [docs/COMPATIBILITY.md](docs/COMPATIBILITY.md).

---

## Documentation

| Document | Contents |
|---|---|
| [User Guide](docs/USER_GUIDE.md) | Studio tours, formula reference, shortcuts, CLI examples, troubleshooting |
| [Architecture](docs/ARCHITECTURE.md) | Layers, module map, OOXML/PDF pipelines, Windows bootstrap, extension points |
| [Compatibility Matrix](docs/COMPATIBILITY.md) | Import/export/preservation status for every format and feature |
| [Contributing](CONTRIBUTING.md) | Development setup, coding conventions, quality gates, release process |
| [Changelog](CHANGELOG.md) | Release history in Keep a Changelog format |
| [Security Policy](SECURITY.md) | Supported versions and private vulnerability reporting |
| [Support](SUPPORT.md) | Where to ask questions and report problems |
| [Code of Conduct](CODE_OF_CONDUCT.md) | Community expectations (Contributor Covenant 2.1) |

---

## Scope and limitations

Blood Office is a substantial native application, not a feature-complete Microsoft Office clone. Intentional boundaries of the current models and codecs:

- **Writer:** tables store one bold/alignment flag per cell. Floating images, headers/footers, footnotes, tracked changes, and embedded fonts are not round-tripped; inline runs from external `.docx` files are flattened on import.
- **Calc:** formulas evaluate per cell on demand with a cycle-depth guard; conditional-format rules persist in the native `.bsheet` format, not yet in `.xlsx` exports. Defined names, Excel PivotTable caches (the native pivot summary exports as a normal sheet), and macros are not implemented. Bar, line, and pie charts round-trip through `.xlsx` and `.bsheet`, and column widths are stored and exported.
- **Slides:** slides are built from text placeholders, rectangles, pictures, tables, groups, and chart shapes, with speaker notes, themes, transitions, and animations; free-form vector paths, audio/video media, and SmartArt diagrams are not modelled.
- **Platform:** Blood itself is pre-alpha, and `ui` on Windows is experimental upstream (D3D12 + DirectWrite).

---

## Contributing

Issues and pull requests are welcome. Start with [CONTRIBUTING.md](CONTRIBUTING.md), use the issue forms for bug reports and feature requests, and run the quality gates listed there before opening a pull request. Security issues should follow [SECURITY.md](SECURITY.md).

Blood Office is a member project of [Build on Blood](https://github.com/build-on-blood), the Blood ecosystem organization, and is listed in [awesome-blood](https://github.com/build-on-blood/awesome-blood).

---

## Star history

**183 stars** on GitHub — thank you to everyone who has starred Blood Office. Star the repository or follow the chart below to see how the community is growing.

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="docs/assets/star-history-dark.png">
    <source media="(prefers-color-scheme: light)" srcset="docs/assets/star-history-light.png">
    <img src="docs/assets/star-history-dark.png" width="1200" alt="Blood Office GitHub star history">
  </picture>
</p>

---

## License and credits

[MIT License](LICENSE).

Built for the [Blood](https://github.com/anomalyco/blood) language ecosystem (Blood is MIT-licensed, `anomalyco/blood`, compiler and packages `v0.0.30`). Uses Blood's official `ui`, `ui.app`, `ui.desktop`, `zip`, and `xml` runtime packages, and the `pdf` package for test verification.

**Featured on [blood.so](https://blood.so/)** — the independent Blood ecosystem directory — with the line *“Write a report, crunch numbers and build a slide deck in one desktop app.”* See the [Blood Office listing](https://blood.so/project/saboorsarem--blood-office/).
