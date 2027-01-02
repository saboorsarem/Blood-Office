# Architecture

Blood Office is a single-process, native desktop application written in [Blood](https://github.com/anomalyco/blood) `0.0.30`. It combines three document studios (Writer, Calc, Slides) behind one GPU-accelerated window and exposes the same document engines through a command-line converter.

The design follows three constraints:

1. **Pure Blood for documents.** Models, the formula engine, codecs, and state transitions contain no host calls so they can be unit-tested on Blood's VM engine.
2. **One-way data flow in the UI.** User input becomes a `Msg`, a pure function updates `State`, and the view is redrawn from `State`.
3. **No runtime beyond the operating system.** On Windows the binary links only against system DLLs (`msvcrt.dll`, `vcruntime140.dll`, `kernel32.dll`, Direct3D 12, DirectWrite, and Win32 dialog libraries).

---

## 1. Layered view

```text
+---------------------------------------------------------------+
|  Shell: gui.blood, gui_theme.blood                            |
|  top chrome, modals, status bar, shortcuts, Present mode      |
+----------------+------------------+---------------------------+
| gui_writer     | gui_calc         | gui_slides                |
| ribbon, page,  | ribbon, formula  | ribbon, rail, 16:9 canvas |
| outline, insp. | bar, grid, tabs  | notes, inspector          |
+----------------+------------------+---------------------------+
| app_state.blood  State, Msg, undo/redo, apply_ui_msg          |
| app_files.blood  ui.desktop dialogs, filesystem load/save     |
+---------------------------------------------------------------+
| model.blood | calc_model.blood | slides_model.blood            |
| formula.blood                                                  |
+---------------------------------------------------------------+
| docx.blood | xlsx.blood | pptx.blood | csvcodec.blood           |
| pdfout.blood | nativejson.blood | opc.blood                    |
+---------------------------------------------------------------+
| Blood standard library + packages: zip, xml (pdf in tests)     |
| Host: ui, ui.app, ui.desktop (Win32 + D3D12 + DirectWrite)     |
+---------------------------------------------------------------+
```

The CLI (`cli.blood`) bypasses the GUI layers and calls the document engines directly, which keeps batch conversion fast and headless.

---

## 2. Module map

| File | Layer | Responsibility | Host needs |
|---|---|---|---|
| `src/main.blood` | Entry | Dispatches CLI commands or starts the GUI inside `provide { ... }` | `std.sys.Host`, `ui.WindowHost`, `ui.desktop.*` |
| `src/cli.blood` | CLI | `--convert`, `--write-samples`, `--version`, `--help`, tab/present flag parsing | `std.sys.Fs`, `std.sys.Stdio` |
| `src/model.blood` | Model | Writer document, paragraph styles, Markdown and plain-text serialisation, hex colors | none |
| `src/calc_model.blood` | Model | Workbooks, sheets, cells, A1 references, cell properties, sorting, sample data | none |
| `src/formula.blood` | Model | Tokenizer, recursive-descent parser, evaluator, error values, number formatting | none |
| `src/slides_model.blood` | Model | Decks, slides, layouts, theme presets, sample deck | none |
| `src/opc.blood` | Codec | XML escaping, XML attribute/text helpers, core/app property parts, ZIP text packaging | none |
| `src/docx.blood` | Codec | WordprocessingML export and import | none |
| `src/xlsx.blood` | Codec | SpreadsheetML export and import (shared strings, styles, formulas, cached values) | none |
| `src/pptx.blood` | Codec | PresentationML export and import (theme, master, layout, DrawingML shapes) | none |
| `src/csvcodec.blood` | Codec | RFC 4180 CSV/TSV parsing and writing | none |
| `src/pdfout.blood` | Codec | PDF 1.4 writer with word wrapping, Type1 fonts, and cross-reference table | none |
| `src/nativejson.blood` | Codec | JSON serialisation for `.bdoc`, `.bsheet`, `.bslides` via `@derive(std.Json)` | none |
| `src/app_state.blood` | State | `State`, `Msg`, per-studio undo/redo, pure `apply_ui_msg` | none |
| `src/app_files.blood` | Shell | Open/save dialogs, extension filters, filesystem load/save/export | `std.sys.Fs`, `ui.desktop.Host`, `LinuxPortal` |
| `src/gui_theme.blood` | View | Color tokens, box/field styles, shared button and label helpers | none |
| `src/gui_writer.blood` | View | Writer ribbon, outline rail, A4 page canvas, inspector | none |
| `src/writer_spans.blood` | Model | Format of words inside a paragraph | none |
| `src/writer_layout.blood` | View | Lines, pages and cursor positions of the Writer page | none |
| `src/writer_edit.blood` | State | Cursor, selection, typing, copy and paste in Writer | none |
| `src/writer_faces.blood` | View | Loads italic and named fonts (`fc-match` on Linux) | process |
| `src/gui_page.blood` | View | Draws the Writer page and reads its input | none |
| `src/gui_calc.blood` | View | Calc ribbon, formula bar, grid, sheet tabs | none |
| `src/gui_slides.blood` | View | Slides ribbon, thumbnail rail, canvas, notes, inspector, Present mode | none |
| `src/presenter.blood` | View | Presenter View and the show window for the audience | none |
| `src/gui.blood` | Shell | Top chrome, status bar, modals, shortcuts, `ui.app.run`, effectful `on` | `std.sys.Env`, `std.sys.Fs`, `ui.desktop.Host`, `LinuxPortal`, `WindowIcon` |
| `src/linux_portal.blood` | Shell | `LinuxPortal` extern service; starts and polls `xdg-desktop-portal` file dialogs without blocking the window, and opens links | `LinuxPortal` |
| `src/win_icon.blood` | Shell | `WindowIcon` extern service; asks the native helper to apply the exe icon to the main window | `WindowIcon` |
| `src/*_tests.blood` | Tests | VM-engine unit, roundtrip, state, and CLI helper tests | none |

Files in the **none** rows are pure Blood: they run under `blood test --engine vm` without a native link step.

---

## 3. Document pipelines

### 3.1 Writer

```text
WriterDoc ──export_docx──▶ ZIP([Content_Types].xml, _rels/.rels, docProps/*,
                                word/document.xml, word/styles.xml,
                                word/numbering.xml, word/_rels/document.xml.rels)
WriterDoc ──export_pdf───▶ PDF 1.4 bytes
WriterDoc ──writer_to_markdown / writer_plain_text / writer_to_json──▶ text
```

- **Styles.** `docx.blood` emits named paragraph styles (`Normal`, `Title`, `Subtitle`, `Heading1`–`Heading3`, `Quote`, `Code`) and maps them back on import, including `Heading 3` documents created by other editors.
- **Lists.** Bullet and numbered paragraphs reference `numbering.xml` definitions (`numId` 1 and 2); the importer recognises `w:numPr` to restore list type.
- **Inline formatting.** Export writes run properties (`w:b`, `w:i`, `w:u`, `w:sz`, `w:color`, `w:rFonts` for code) per run. A `WPara` holds the format most of its text has, and `spans` holds the byte ranges that differ (`src/writer_spans.blood`).
- **PDF.** `pdfout.blood` wraps text with per-font width estimates, selects among Helvetica, Helvetica-Bold, Helvetica-Oblique, and Courier (WinAnsi encoding), paginates on A4 with margins and page numbers, and writes a classic `xref` table ending in `%%EOF`. The `pdf` test dependency independently parses exported bytes.

### 3.2 Calc

```text
CalcBook ──export_xlsx──▶ ZIP(xl/workbook.xml, xl/worksheets/sheetN.xml,
                               xl/styles.xml, xl/sharedStrings.xml, docProps/*)
CalcBook ──export_sheet_csv──▶ RFC 4180 text (evaluated values of the active sheet)
```

- **Formula cells.** Each formula cell is written as `<f>SUM(B2:C2)</f><v>2650</v>`: the formula text without `=` plus the evaluated cached value, so viewers that do not recalculate still display results.
- **Shared strings.** Text cells are interned into `sharedStrings.xml`; import resolves `t="s"` indices back to strings.
- **Styles.** The exporter builds a deduplicated style table from cell properties (`bold`, `fill`, `align`, `fmt`) and maps number formats to built-in IDs or custom `numFmt` entries (`$#,##0.00`, `0.00%`, `0.00`, `0`). The importer reads custom formats, cell XFs, and font bold flags, restoring alignment, bold, and number formats (fills are export-only).
- **Import.** `import_xlsx` resolves relationship targets, loads shared strings, styles, and each worksheet listed in `workbook.xml`, parses A1 references, and keeps raw formula text so the formula engine recomputes values in-app.

### 3.3 Slides

```text
Deck ──export_pptx──▶ ZIP(ppt/presentation.xml, ppt/slideMasters/slideMaster1.xml,
                           ppt/slideLayouts/slideLayout1.xml, ppt/theme/theme1.xml,
                           ppt/slides/slideN.xml, ppt/slides/_rels/*, docProps/*)
```

- **Package skeleton.** A 16:9 presentation (`12192000 × 6858000` EMU) with one master, one blank layout, and a `BloodOffice` theme defining a full color scheme, font scheme, and format scheme.
- **Slide shapes.** Each slide is expressed as DrawingML text shapes positioned on the layout grid: accent bar, title, bullet body, right column, quote, or section text depending on the slide layout. Solid backgrounds come from the slide's background color; text colors are chosen for contrast against it.
- **Import.** `import_pptx` reads presentation size, slide order via `presentation.xml.rels`, and every `a:t` text run in each slide, grouping them by placeholder/position into the deck model.

### 3.4 Native JSON

`.bdoc`, `.bsheet`, and `.bslides` use Blood's `@derive(std.Json)` codecs (`nativejson.blood`). They preserve the full in-memory model, including properties that OOXML maps only partially, which makes them suitable for lossless local saves and for roundtrip tests.

### 3.5 CSV

`csvcodec.blood` implements RFC 4180 quoting: fields containing commas, quotes, or newlines are quoted with doubled inner quotes; the parser handles CRLF/LF, multiline fields, and UTF-8 BOM stripping. TSV uses the same codec with a tab delimiter.

---

## 4. Application state and UI flow

```text
ui event ──▶ Msg ──▶ on(mut s, msg)  [gui.blood]
                        │
                        ├─ file effects (OpenDialog, Save, SaveAs, ExportPrimary)
                        │     └─ app_files.blood → ui.desktop dialogs / std.sys.Fs
                        └─ everything else: apply_ui_msg(mut s, msg)  [app_state.blood]
                              └─ pure state transition (+ undo/redo snapshot)

State ──▶ draw(s, mut v)  [gui.blood → studio draw functions]
```

- **Single `State`.** All three documents live in one struct (`writer`, `calc`, `slides`, active studio, selection indices, input buffers, modal name, status line, per-studio undo/redo stacks). Switching studios never discards work.
- **Pure transitions.** `apply_ui_msg` has no `needs` clause. It is covered by `app_state_tests.blood`, which exercises editing, undo/redo, sheet operations, slide operations, and modal flows without opening a window.
- **Undo/redo.** Each studio keeps its own snapshot stack; mutating messages push a snapshot before applying, and `Ctrl+Z` / `Ctrl+Y` pop and restore within the active studio.
- **Effect boundary.** Only `on` in `gui.blood` performs I/O. It calls `handle_file_action` in `app_files.blood` for open/save/export and forwards every other message to `apply_ui_msg`.
- **Modals.** `State.modal` selects between the About, New Document, and Rename Sheet cards rendered as an overlay stack above the main layout.
- **Retained widget state.** Blood's `ui` retains focus, caret, and scroll position per node key, so every interactive node uses a stable key (`w-edit`, `c-bar-input`, `s-title-0`, …).

### Present mode

`--present` or the **▶ Present** button sets `State.presenting`. The shell then renders only `draw_present` (slide canvas plus navigation bar) and binds `Escape`, `Left`/`PageUp`, `Right`/`PageDown`, `Enter`, and `Space` to presenter messages. `Space` is left unbound when `State.headless` is set, because the capture script presses it.

### Presenter View

`PresenterStart` sets `State.presenting` and `State.presenter`. While both are set, the shell in `run_gui_app` declares a second window, `WinId.Show`, and a one-second timer that sends `PresenterTick`. `presenter.blood` draws both windows: `draw_presenter` in the editor window and `draw_show` in the show window. Pictures belong to the window that uploaded them, so `load_pictures` keeps `State.show_pics` for the show window next to `State.pics`. On Windows, `window_icon.c` finds the show window by its title and moves it to another screen before it goes full screen. Other systems open it as a normal window.

### Headless rendering

`blood-office --headless-render out.png --frames N` drives Blood's offscreen Win32/D3D12/DirectWrite shell. The shell feeds a scripted smoke sequence (move, `Tab`, `Space`, arrows, text `'a'`, `Ctrl+F`) and writes a PNG after the frame budget. Because `Tab` + `Space` activates the first focusable control (the brand badge, which normally opens the About modal), `start_state` records `State.headless` when `--headless-render` is present and `apply_ui_msg` skips the About modal in that mode. All screenshots in `docs/screenshots/` are produced by this path at 2× scale.

---

## 5. Windows native bootstrap

Blood's Windows target expects a C toolchain with MSVC-compatible headers and import libraries. Many Windows machines (and GitHub's `windows-latest` image when using standalone LLVM) provide **Clang + Windows SDK** without the Visual Studio CRT headers and import libraries. `build-support/win/` and `scripts/windows_toolchain.py` fill that gap without changing Blood itself.

### Components

| Path | Purpose |
|---|---|
| `crt/crt_start.c` | `mainCRTStartup`: runs `.CRT$XCA`…`.CRT$XCZ` initializers, converts `CommandLineToArgvW` output to UTF-8 `argv`, calls Blood's `main`, and exits with its return code |
| `crt/chkstk.s` | Real `__chkstk` stack-probe loop for allocations larger than one page |
| `crt/tls_begin.s`, `crt/tls_end.s` | Anchors placed in `.tls$` so `lld-link` emits a well-formed TLS directory and relocations |
| `crt/stdio_shim.c`, `crt/wmemchr.c`, `crt/guid.c` | Minimal stdio bridges, a `wmemchr` plus `__imp_wmemchr` stub for ucrt 26100 `dllimport` call sites (no system DLL exports it), and the `IID_IDXGIFactory6` data symbol |
| `include/*.h` | Compatibility headers (`vcruntime.h`, `stdint.h`, `intrin.h`, `d3d12.h`, …) used when MSVC headers are absent. `intrin.h` forwards to Clang's own `immintrin.h` so SDK 26100's `wchar.h` sees AVX2 types without MSVC's inline-asm headers |
| `scripts/cc_include_shim.c` | CRT-free Clang launcher (`mainCRTStartup` only) that prepends a shim `-I` directory and forwards the raw command line to the real `clang.exe` |
| `scripts/windows_toolchain.py` | Builds import libraries from `msvcrt.dll` and `vcruntime140.dll` exports, compiles the CRT objects, installs the shim launcher, runs `blood build`, and patches the PE TLS directory |

### TLS bounds fixup

Blood's generated Windows code addresses thread-local storage with COFF `SECREL` offsets relative to the start of the merged `.tls` section. When the linker places the CRT anchors outside the raw-data range that `_tls_used` describes, the Windows loader allocates a TLS block that is too small or misaligned and the process fails at startup. `fix_pe_tls_bounds()` in `scripts/windows_toolchain.py` rewrites `_tls_used.StartAddressOfRawData` and `EndAddressOfRawData` to the exact linked `.tls` section bounds. The patch is idempotent and only touches PE32+ images that contain a `.tls` section.

Because `blood test` on Windows links temporary native test executables internally (before the fixup can run), the test suite is executed on Blood's VM engine (`--engine vm`), which is also faster and deterministic.

### Header shims and the Clang launcher

Blood's external C scanner rejects `__asm__` tokens in preprocessed external-package sources. On SDK 26100, `<winnt.h>` includes `<intrin.h>`, which in Clang's resource directory pulls inline-assembly headers (`sgxintrin.h`, `hresetintrin.h`, and others). `windows_toolchain.py` therefore:

1. Copies `build-support/win/include/*.h` into `<clang resource dir>/include/blood_shims`, so the shims are both `-I`-first and inside the system-header roots Blood admits for dependency scanning.
2. Compiles `scripts/cc_include_shim.c` into `.blood-win/ccshim.exe` — a CRT-free launcher linked only against `kernel32.lib` and `chkstk.obj`.
3. Sets `BLOOD_CC` to the launcher, `BLOOD_CC_REAL` to the real `clang.exe`, and `BLOOD_CC_SHIM_INCLUDE` to the shim directory. The launcher rebuilds the command line explicitly (properly quoted for paths with spaces), prepends `-I<shim dir>`, and forwards to the real compiler.

CI on `windows-latest` runs the same `python scripts/windows_toolchain.py build -o blood-office.exe` path as local standalone-LLVM machines, so there is one Windows native build code path to maintain.

### Application icon

The Blood Office logo (`assets/icon/blood-office.png`, a 600×600 RGBA image with transparent corners) feeds two independent icon paths:

1. **Executable resource.** `scripts/build_icon_res.py` downsamples the logo into `assets/icon/blood-office.ico` — nine sizes (16–256 px) with 32-bit BMP entries for 16–128 px and a PNG-compressed 256 px entry — then compiles `blood-office.rc` (`1 ICON "blood-office.ico"`) with `llvm-rc` into `assets/icon/blood-office.res.lib`. The odd `.lib` suffix exists because Blood appends `.lib` to every `libs` entry in `package.blood`; `lld-link` detects resource files by content and merges the icon directory into the PE image. Blood adds its own `VERSIONINFO` resource from the package metadata, so the `.rc` deliberately contains only the icon (two `VERSIONINFO` resources are rejected as duplicates). Windows Explorer, shortcuts, and the taskbar read this resource.
2. **Runtime window icon.** `ui`'s Win32 shell creates its window class without an icon, so `build-support/icon/window_icon.c` (compiled as the root package's own C source via `ffi.common`) starts a short-lived Win32 thread that waits for the process's first visible top-level window and sends `WM_SETICON` with the `ICON_BIG` and `ICON_SMALL` handles loaded from resource id 1. Blood calls it once from `run_gui_app` through the `WindowIcon` extern service (`src/win_icon.blood`, declared in `package.blood`'s `ffi` block). On non-Windows targets the C file compiles to an empty stub.

`python scripts/build_icon_res.py --web` additionally produces the site favicons, PWA icons, and the 1200×630 Open Graph card under `docs/assets/`.

---

## 6. Testing and verification strategy

| Layer | Mechanism | Location |
|---|---|---|
| Pure logic | 24 VM-engine tests (`blood test --engine vm --all-reaching`) | `src/*_tests.blood` |
| Static quality | `blood check`, `blood lint src/` | CI |
| Native build | `python scripts/windows_toolchain.py build -o blood-office.exe` on `windows-latest`, including an embedded-icon assertion | CI |
| CLI behaviour | `--version`, `--help`, `--write-samples`, conversions, error exit codes, embedded icon group | CI smoke step |
| External interoperability | `scripts/validate_samples.py` with `python-docx`, `openpyxl`, `python-pptx`, `pypdf` | CI + local |
| Visual output | Offscreen `--headless-render` screenshots (D3D12 + DirectWrite) | `docs/screenshots/` |
| Window lifecycle | Win32 window creation, `PrintWindow` capture, clean `WM_CLOSE` exit | Manual verification |

---

## 7. Design trade-offs

- **The Writer page draws itself.** `writer_layout.blood` breaks the text into lines and pages from measured letter widths, `writer_edit.blood` holds the cursor, selection and edits without any UI, and `gui_page.blood` draws the visible lines and turns input into edits. Every draw lays out the whole document.
- **On-demand formula evaluation.** Formulas are parsed and evaluated per cell with a recursion-depth guard instead of building a dependency graph. This is simple and fast for typical sheets; large dependency chains and cross-sheet references are intentionally out of scope.
- **One blank PowerPoint layout.** Export uses a single master/layout and positions shapes explicitly. PowerPoint and LibreOffice render the deck faithfully, while users cannot re-flow slides through alternative layouts inside PowerPoint.
- **Self-contained JSON formats.** Native files store the full model directly, avoiding lossy mapping through OOXML for local saves.
- **Pinned pre-alpha toolchain.** Blood `0.0.30` is pinned in `package.blood` and `package.lock`; upgrades are deliberate and validated through the full CI matrix.

---

## 8. Extension points

- **New formula function.** Add the name and arity handling in `formula.blood`, implement evaluation next to the existing built-ins, and add cases to `formula_tests.blood`.
- **New OOXML feature.** Extend the exporter, mirror it in the importer, add a roundtrip test in `codecs_tests.blood`, and update `docs/COMPATIBILITY.md`.
- **New CLI conversion.** Add the extension pair to `cli.blood` and a check to `scripts/validate_samples.py` so CI verifies the output with an independent parser.
- **New UI message.** Add a `Msg` variant in `app_state.blood`, handle it in `apply_ui_msg`, add a state test, and wire the control in the relevant `gui_*.blood` file. Keep I/O inside `gui.blood`'s `on`.
