# Changelog

All notable changes to Blood Office are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Added

- `Space` moves to the next slide in Present mode, like `→`, `Enter` and `PageDown`.
- **Presenter View** for Slides: the editor window shows the current slide, the next slide, the speaker notes and a clock that can be paused, while a second window shows only the slides. On Windows with two screens, the slides open full screen on the screen the editor is not on.

### Changed

- **Calmer shell.** The window chrome is one clean line: a small brand dot, the Writer / Calc / Slides switch as filled pills, the document tabs, then undo, redo, theme and the window buttons. The toolbar uses flat ghost buttons with short labels (`H1`, `H2`, `•`, `1.`, `Σ`) and a soft tinted state for the active style, list and alignment instead of a heavy ribbon border, and the status bar drops the duplicated file name so the page, word and zoom readouts sit on the right.
- **Palette.** Dark mode is a neutral graphite (`#0E0F12` desk, `#141519` panels, `#23252B` hairlines) and the accent is the Blood Office red (`#E11D3A`) instead of blue; the light theme uses the same red on near-white. Group separators, button radii and hover colours were aligned across all three studios.

### Documentation

- Replaced the README banner (`docs/screenshots/banner.png`) with the new Blood Office Futuristic Suite artwork and refreshed the star history chart, stars/downloads badges, and README star count (183 stars).
- **Featured on [blood.so](https://blood.so/):** Blood Office is listed in the Featured section of the Blood ecosystem directory with the line *“Write a report, crunch numbers and build a slide deck in one desktop app.”* Added the `featured on blood.so` badge to `README.md` and the 23 localized READMEs, a featured callout and Credits entry in `README.md`, and a mention on the project site.
- Brought `README.md` up to date with v0.17.0: one toolbar row with the tabbed menus behind **More**, 196 VM tests, and current Calc and Slides scope (charts, column widths, pictures, speaker notes, transitions, animations).

### Fixed

- Writer: importing a `.docx` ignores old formatting stored in tracked-change history (`w:rPrChange`, `w:pPrChange`, and related property-change records), so the current formatting wins.
- Writer: `.docx` import reads a single `mc:AlternateContent` branch (the first supported `mc:Choice`, otherwise `mc:Fallback`) instead of duplicating text from every branch.
- Writer: text boxes no longer drop the text before and after them in the same paragraph; text box paragraphs join into the containing paragraph or table cell on their own lines, inner paragraph formatting does not leak out, and tables inside a text box stay inline.
- Writer: `w:sym` Wingdings and Symbol characters now import as Unicode (checks, crosses, boxes, bullets and arrows), including inside table cells; PDF export draws the supported symbols with ZapfDingbats (`/F5`) and no longer counts them as unsupported.
- Writer keeps paragraph line breaks from `<w:cr/>` and newlines in PDF export, including empty lines, edge breaks, styled runs, and list markers.
- Writer keeps separate paragraphs inside imported table cells as line breaks, including empty paragraphs, and renders each line in the PDF.
- Writer pads table rows with short cell counts to the widest row so later cells stay in their columns in import, PDF and conversions.
- Writer PDF export paginates table rows instead of dropping them, and splits rows taller than a page by lines without losing text.
- Writer imports and exports non-breaking and soft hyphens, drawing U+2011 as a hyphen and breaking lines at U+00AD without counting it as visible text.
- Writer preserves manual and paragraph page breaks (`w:br w:type="page"`, `w:pageBreakBefore`) in DOCX and PDF, keeping column breaks as line breaks and treating form feeds as line breaks in text exports.
- Writer keeps hidden (`w:vanish`) runs in the model and saved DOCX but omits them from PDF output, including hidden paragraphs that should take no space or list number. Hidden text in table cells still prints.
- Writer PDF export centers and right-aligns lines using exact Helvetica width metrics, including styled runs and list markers.
- Writer PDF export draws underlines under underlined runs and whole paragraphs at the aligned position, leaving list markers unlined.
- Writer records DOCX revision state per run so deleted and inserted text exports back inside `w:del` / `w:ins` and prints in the PDF marked with a strike-through or underline instead of as normal text, and accept / reject settle every tracked run. Tracked text in table cells is not marked yet.
- Writer reads and writes `w:moveFrom` / `w:moveTo` runs, counting them as deletions and insertions for paragraph revisions and the editor while printing them in green with double lines in the PDF.

## [0.17.0] - 2027-01-02

### Changed

- **Simpler interface.** Each studio opens with one toolbar row of everyday actions; **More** shows the full tabbed menus and **Less** hides them.
- The Writer outline and the side panel of Writer and Slides are closed at start. The outline is under View; the side panel has a **Panel** button and now scrolls.
- The side panel no longer repeats controls that the menus have (track changes, indent, line spacing, page settings).
- The status bar no longer shows the version or the Fit buttons (both stay in the menus), and the Calc formula bar hint and the Rows/Cols scroll buttons are gone.
- Upgraded the pinned Blood toolchain and packages to **0.0.30** (`package.blood`; `package.lock` refreshed against tag `v0.0.30`). README, localized READMEs, badges, docs, CI workflows and the web OG card now reference `0.0.30`. Blood 0.0.30 is a point release with no `std`/`pkg` signature changes.

### Fixed

- Calc keeps leading and intervening blank rows when opening CSV or TSV files and pasting a single column. Values below a blank row used to shift up.
- Writer preserves literal pipes in Markdown table cells when saving and reopening a document. An escaped pipe could shift the remaining cells into the wrong columns.
- Writer: after Select All (Cmd+A), Backspace, Delete and Cut work again when the selection ends on a table row. The delete keys were ignored whenever the caret sat in a non-text paragraph, so a document that ended with a table could not be cleared.

### Added

- **macOS app for Intel Macs:** releases carry `Blood Office.app` for Intel as `blood-office-macos-x86_64.zip` (macOS 15+). Blood translates the app on Linux, and `scripts/build_macos_app.py --ir` builds it on an Intel Mac, where CI also tests it. A failure there does not hold back the other downloads.
- `--convert input output.json` now writes the same document data as `read input --json` for DOCX, HTML, Markdown, plain text, CSV and TSV files.

## [0.16.0] - 2026-12-29

### Added

- **Native document reader (`read`, and `--convert` to `.md`/`.txt`/`.json`):** reads born-digital PDFs (text per page, page count, and a `needs_ocr` flag when a page has no text), DOCX, XLSX (one markdown table per sheet), PPTX (per-slide headings, body, tables and notes), HTML (script, style, nav, header and footer removed) and plain text. `blood-office read <file> [--json]` prints markdown or a JSON record with `kind`, `title`, `pages`, `needs_ocr`, `ocr_pages` and `text`.
- **Search covers PDF and HTML:** `blood-office search` extracts text from PDFs and strips HTML markup before counting matches.

### Changed

- The `pdf` package moved from test-only to a runtime dependency; it is pure Blood with no FFI.

### Not in this release

- **EPUB reading — BLOCKED:** needs an XHTML-to-model path for the container; documented in `GAP_ANALYSIS.md`.
- **PDF font-size heading detection, two-column reading order, table reconstruction and the heading-aware chunker — BLOCKED:** the bundled `pdf` parser returns raw text without font sizes or coordinates. Documented in `GAP_ANALYSIS.md`.

## [0.15.0] - 2026-12-29

macOS support contributed by [@ssraavi](https://github.com/ssraavi) (PR #25) and thirteen Calc, Writer and Slides improvements by [@tryingtoaec](https://github.com/tryingtoaec) (PRs #12–#24).

### Added

- **macOS app:** `scripts/build_macos_app.py` builds `Blood Office.app` for Apple Silicon (macOS 15+), and releases carry it as `blood-office-macos-arm64.zip`. A macOS failure does not hold back the Windows release.
- **Redo with Ctrl+Shift+Z**, or Cmd+Shift+Z on macOS, next to Ctrl+Y.
- **Calc File tab** with New, Open, Save, Save As and Export, like Writer and Slides.
- **Double click on the top bar** zooms or minimises the window on macOS, as set in System Settings.
- **Calc selection and typing:** drag, Shift and the headers select blocks, rows and columns. Typing goes straight into the cell, Enter and Tab keep it and move on, F2 or a double click edits, Delete clears the selection, and Ctrl with an arrow goes to the edge of the data.
- **Calc copy, cut and paste:** blocks go through the system clipboard as tab separated text, so they work with Excel and LibreOffice. Inside Blood Office they keep formulas and formats, and references without `$` move with the copy.
- **Calc feel:** the selection has one outline with a handle to fill down or right, which continues a series of numbers, repeats text and moves formulas. Columns resize by dragging the edge of their header, with its pointer, and a double click fits them to their text. The widths of an opened `.xlsx` show in the grid.
- **Calc columns:** insert and delete columns, next to the row buttons.
- **Calc details:** a dashed line marks copied and cut cells, a click while typing a formula writes the reference, the right button opens a menu, long text runs over empty cells, a number that does not fit shows `###`, and Ctrl+B is bold.
- **Unsaved changes:** closing the app, closing a Writer tab or opening another file now asks to save, discard or go back. Before, the changes were lost without a word. Ctrl+W closes.

### Changed

- **Calc grid:** it fills the window instead of stopping at 12 columns and 21 rows, scrolls with the mouse wheel, and follows the name box. Freeze Panes now keeps the frozen rows in sight; before, it only drew a line.
- **Calc buttons act on the selection:** bold, number format, alignment, fill, row insert and delete, AutoSum, new charts, and the sum, average and count of the status bar. The totals of the status bar now add the values and not their rounded text.
- **Writer is one continuous page now.** Paragraphs were separate one-line boxes; the text is now edited in place, on real pages with the margins, orientation, columns, header, footer and watermark of the document. A selection can run over many paragraphs, by mouse or keyboard, and bold, color, size and font apply to it, to the word under the cursor, or to what is typed next. Copy, cut and paste keep formats inside Writer. Italic and the chosen fonts are drawn.
- **Slides pictures and tables sit where they belong.** They were drawn one under another below the text, and a picture was a mosaic of 16 cells. Now they show at their real place and resolution, in the editor and in the show. Drag one to move it, drag its corner to resize it, use the arrows to nudge it and Delete to remove it.


### Fixed

- The About window and the sample document name the Cmd key on macOS instead of Ctrl.
- **Documents keep all their parts while they are edited.** Opening a file, or adding, deleting or replacing a paragraph, dropped the header, footer, margins, watermark, footnotes and comments that the document had, and adding or moving a slide set the deck back to 16:9 and the Office theme. Page settings changed in an opened `.docx` are now saved too.
- **Slides fit the window.** The canvas and the slide show had a fixed size, so in a small window they covered the panels or left the screen. They now shrink to the space there is, keep 4:3 in the show too, and the slide previews no longer draw outside their card.
- **Slides text in the dark theme:** the text of a white slide was drawn black on black. The editor now picks a readable colour, and the slide show uses the real colours of the slide.
- **Calc formulas follow their cells.** Inserting, deleting or sorting rows left every formula pointing at the old place, so totals could be wrong without a sign. Formulas in all sheets, chart ranges, rules, validations, merges and widths now move, and a reference to a deleted cell says `#REF!`.
- **Bold, color and size of single words survive in Word files.** A paragraph had one format, so a `.docx` with one bold word lost it, or turned the whole paragraph bold, as soon as the paragraph was edited. Each word now keeps its format when it is opened, edited, replaced and saved, in `.docx` and `.bdoc`, and shows in the PDF.
- **Writer: Find Next** stops at every match and selects it. It jumped to the last matching paragraph.

## [0.14.0] - 2026-12-29

First release with Linux packages, with contributions from [@tryingtoaec](https://github.com/tryingtoaec).

### Added

- **Open a file from the command line:** `blood-office report.docx` opens the document in its studio, so file managers can use Blood Office for a double click. (PR #8, @tryingtoaec)
- **Linux packages:** releases carry an AppImage and a `.tar.gz` for x86-64, built on Ubuntu 22.04 and tested by CI. A Linux failure does not hold back the Windows release. (PR #11, @tryingtoaec)
- **Linux file dialogs and links:** Open, Save As, Export and Insert Picture open the desktop's file chooser through `xdg-desktop-portal`, and links open in the browser. The window keeps drawing while the dialog is open and Esc cancels it. (PR #7, @tryingtoaec)

### Fixed

- **Writer: typing goes on after Enter (#5).** Enter added the new paragraph but left it without the cursor, so what was typed next was lost until it was clicked. The new paragraph now takes the cursor, and Enter in Find, Replace or the header and footer fields no longer adds a paragraph. (PR #10, @tryingtoaec)
- **Linux symbols and agent skill:** the help, full screen and help menu symbols no longer show as empty boxes on Linux, and Install Agent Skill finds the home folder on Linux and macOS. (PR #9, @tryingtoaec)

### Notes

- macOS arm64 (15+) remains pending on the `macos-local` branch; no macOS asset is attached to this release.
- Linux needs glibc 2.34 and a Vulkan driver; file dialogs need a running `xdg-desktop-portal`.

## [0.13.0] - 2026-12-29

### Added

- **PPTX chart round-trip.** A slide can carry `chart` shapes: the chart part XML is preserved verbatim, written to `ppt/charts/chart_s<slide>_<shape>.xml` with a slide relationship, a content-type override and a `<p:graphicFrame><a:graphicData uri="…/chart"><c:chart r:id="…"/>` referencing it. On import the chart part is read back into the shape, with its kind (column/bar/line/pie) and title parsed for the model. Charts therefore survive a deck round-trip with their original series data.
- **XLSX chart import.** `import_xlsx` now follows the worksheet drawing and its chart relationships and rebuilds `Chart { kind, title, range }` for column, bar, line and pie charts, so charts round-trip through export → import.
- **PDF outline (bookmarks).** `export_pdf` writes a `/Outlines` tree over the Title, Heading 1 and Heading 2 paragraphs, each pointing at the page and vertical position where the heading is drawn; viewers show a navigable sidebar.

### Not in this batch

- PDF image embedding and hyperlink annotations stay out: the Writer model has no image or hyperlink fields to carry them (design note in `GAP_ANALYSIS.md`).
- Excel PivotTable cache: the native pivot summary sheet is unchanged and still exports as a normal sheet, not an Excel PivotTable.

## [0.12.0] - 2026-12-29

### Changed

- **Blood 0.0.26:** the compiler pin, the dependency lock, both CI workflows, the Windows build helper, the version the binary prints, the docs, the localized readmes and the badges moved to 0.0.26. Of the 0.0.26 API changes only the `image` additions are used: `image.tga_encode`/`image.tga_decode` and TIFF decoding, so `picture_decode` now also reads TGA and TIFF pictures on the Slides canvas (new VM test). Nothing else in 0.0.26 changes what Blood Office calls; check, lint and the VM suite pass unchanged.

### Fixed

- **Writer: Enter starts a new paragraph (#5).** The paragraph editor is a single-line field, so Enter only ended the edit. Enter is now bound in the Writer studio (when no modal is open): it snapshots undo, inserts an empty paragraph after the current one with the same style, list kind and font, and moves the selection to it.
- **MCP `tools/list` returned invalid JSON (#3).** The `docs_compare` description was emitted without its opening quote; it is a proper string now.
- **`--convert` wrote the wrong format and reported success (#3).** Writer accepts `.docx .pdf .md .txt .bdoc`, Calc `.xlsx .csv .tsv .bsheet`, Slides `.pptx .bslides`; anything else fails with the reason instead of writing CSV or bslides JSON to a `.pdf` path.
- **CLI `slides read` hung (#3).** The subcommand did not exist and fell through to the GUI launch. It is implemented and prints the same JSON as MCP `slides_read`.
- **Picture/group/table PPTX wrote invalid OOXML (#3).** Slide relationships were emitted after `</Relationships>`; both branches now place them inside.
- **PPTX roundtrip lost shape fills (#3).** Solid fills of autoshapes are read on import and written back as a filled rectangle behind the shape's text. Chart parts are still not carried through a roundtrip.
- **XLSX roundtrip lost merged cells and column widths (#4).** Both load into the sheet model and are written back. The row and cell grouping in the writer no longer rescans the sheet per row.
- **`docs read` and `docs_apply` table-cell gaps (#4).** `docs read` items carry a `cells` array with the table text; `replace_text` now edits table cells and counts them.
- **PDF tables were clipped (#4).** Table cells wrap onto as many lines as they need with the row growing to fit, which restores DOCX and Markdown table text in PDF export.

## [0.11.0] - 2026-12-28

### Added

- **Slides nested groups:** slides now carry a group tree (`GroupNode { id, parent }`). Grouping a selection whose existing groups are fully covered nests them under the new group, ungrouping dissolves the innermost group, and selection expansion, bounds, scaling and moving follow the whole subtree. PPTX export writes nested `<p:grpSp>` recursively and import rebuilds the tree; the inspector shows the selected shape's group path.
- **Showcase deck:** `--demo-slides` loads a sample deck whose last slide carries a generated gradient picture (fill crop) and a 3x2 table for checking the canvas paint path.

### Fixed

- **Local native build under Blood 0.0.25:** the D3D12 shim skipped the Windows SDK 10.0.19041 descriptor-handle prototypes and re-declares `ID3D12DescriptorHeapVtbl` with the out-pointer ABI, so `ui/win/d3d12_win.c` compiles locally again and `windows_toolchain.py build` produces a TLS-verified `blood-office.exe`.

### Changed

- **Version:** bumped to `0.11.0`.

## [0.10.0] - 2026-12-28

### Added

- **Slides canvas painting:** picture shapes are decoded to RGBA (PNG, JPEG, GIF, WebP, BMP, QOI, PPM) with the pure-Blood `image` package and painted on the slide canvas and in Present mode as a sampled colour mosaic that honours the shape's `fit` (letterbox) or `fill`/`crop` (center-crop) mode; table shapes paint as a bordered grid with a bold header row and cell text. Both get a selection ring when selected.
- **Slides table editing:** the inspector gains a TABLE CELLS editor backed by a new `ShapeCellInput` message that writes cells through `shape_set_cell`.
- **Slides group tools:** group bounds, group scale about the centre (-/+ buttons in the inspector) and group move; PPTX export writes an `a:srcRect` crop for `fill`/`crop` pictures.
- **Calc data tools:** data validation rules (`list`, `whole`, `decimal`, `textLength`) that block invalid entries in the formula bar, Subtotals (label + SUM row after each group), Consolidate across the other sheets, Flash Fill pattern inference, row Group / Ungroup with outline markers, and a What-If modal with Goal Seek and a +/-20% preview.
- **XLSX round trip:** `<dataValidations>` and `<row outlineLevel hidden>` parts are exported and imported, including outline rows that carry no cells.
- **Writer layout controls:** 1/2/3 columns, page borders, line numbers and hyphenation toggles that round-trip through `w:cols`, `w:pgBorders`, `w:lnNumType` and `w:background`; a VML watermark now ships in the header part of exported DOCX files.

### Changed

- The document model stores the new Writer layout fields and Calc validation/outline records; `.bsheet` and `.bdoc` JSON keep round-tripping them.
- Tests: the VM suite grows from 79 to 100 tests (picture decode + mosaic, table paint data, group scaling, PPTX crop, XLSX validation/outline, data tools, what-if/goal seek, DOCX layout + watermark, CSV mail merge to DOCX and PDF).
- **Version:** bumped to `0.10.0`.

## [0.9.2] - 2026-12-28

### Fixed

- `--version` and the bundled agent skill text still reported the Blood 0.0.22 toolchain after the 0.0.25 upgrade; both now say 0.0.25.

### Changed

- **Version:** bumped to `0.9.2`.

## [0.9.1] - 2026-12-27

### Fixed

- **PDF export text encoding (issue #2):** `pdf_literal_text` now encodes Latin-1 accented letters (U+00A0-U+00FF) as their WinAnsi bytes and maps common WinAnsi punctuation (euro sign, ellipsis, curly quotes, en/em dash, bullet, trademark, OE/oe, S/Z caron, Y diaeresis, dagger, permille, circumflex, tilde) through a mapping table instead of writing `?`.
- Characters with no WinAnsi representation are still written as `?`, but they are now counted (`pdf_unsupported_chars`, `pdf_doc_unsupported`) and reported: `export_pdf_report` returns `{ bytes, unsupported }` and `--convert ... .pdf` prints a warning line when the count is nonzero.

### Changed

- **Version:** bumped to `0.9.1`.

### Tests

- VM suite is now 79 tests (was 77): WinAnsi byte encoding for accents and the euro sign, and the unsupported-character report.

## [0.9.0] - 2026-12-27

### Added

- **Slides picture shapes:** `Shape` gains `src`, `data` (embedded bytes) and `crop`; Insert -> Pictures opens the native picker, reads the file and adds a picture shape; PPTX export writes real `p:pic` elements, media parts under `ppt/media/`, per-slide image relationships and png/jpeg/gif content types; import resolves `r:embed` back to the media bytes and geometry.
- **Slides table shapes:** `rows`, `cols`, `cells` (row-major) and `header` on `Shape`; Insert -> Table inserts a 2x3 table; PPTX export writes a DrawingML `a:tbl` inside `p:graphicFrame` (grid columns, row heights, header bold) and import parses it back.
- **Slides group containers:** shapes carry a `group` id; group/ungroup operations assign and clear it; move, resize, rotate and delete expand a selection to the whole group; PPTX wraps grouped shapes in `p:grpSp` and parses the group id back.
- **Shape helpers:** `slide_pictures`, `image_ext`, `shape_expand_groups`, `shape_add_picture`, `shape_add_table`, `shape_set_cell`.
- **OPC writer:** `zip_write_text_and_bytes` supports binary media parts alongside XML parts.

### Changed

- **Version:** bumped to `0.9.0`; toolchain pinned to Blood `0.0.25`.

### Tests

- VM suite is now 77 tests (was 75): picture, table and group PPTX round trip plus grouped-shape state operations.

### Notes

- Pictures and tables round-trip in the model and PPTX and appear in the inspector shape list, but they are not yet painted on the D3D slide canvas (image upload/decode plumbing is not wired); see `GAP_ANALYSIS.md`.
### Changed

- **Toolchain:** upgraded Blood from `0.0.22` to `0.0.25` (`package.blood`, `package.lock`, CI `BLOOD_VERSION`, installer docs, `--version` output, README, translations, project site, badges, and OG card). `blood check`, `blood lint src/`, and the 75-test VM suite pass on 0.0.25.
- **Windows CRT shim:** `vcruntime_string.h` now declares `strchr`, `strrchr`, `strstr`, `strpbrk`, and `strtok`, which Blood 0.0.25's `ui` renderer uses.

## [0.8.0] - 2026-12-27

### Added

- **Slides shape model:** `Slide.shapes` holds persistent shapes (id, kind, x/y/w/h in slide points, rotation, text, fill, animation preset/start/duration/delay) instantiated from the layout for every layout and both 16:9 and 4:3 decks.
- **Slides arrange and align:** move, resize, rotate, duplicate, delete, add text box, z-order (front, back, forward, backward), align (left/centre/right/top/middle/bottom) and distribute (horizontal, vertical).
- **Per-shape animation targeting:** selecting a shape makes the Animations ribbon target that shape id instead of the slide; the PPTX timing tree is written per shape with `spTgt spid` and parsed back into the same shape.
- **PPTX shape round trip:** shapes are exported with EMU geometry from the model and imported with their ids, kinds and geometry.
- **Shapes UI:** the Slides inspector lists the slide's shapes with selection, arrange, align, distribute, rotate, duplicate, delete and Deselect; Insert gains a Text Box action.
- **Calc data tools:** `calc_remove_duplicates`, `calc_text_to_columns`, `PivotSpec` / `pivot_summary` / `calc_add_pivot_sheet` with Sum / Count / Average aggregation, wired to the Data ribbon.
- **Calc fix:** `set_cell` now preserves a sheet's charts when it rewrites the sheet.

### Changed

- **Version:** bumped to `0.8.0`.

### Tests

- VM suite is now 75 tests (was 72): shape selection/arrange/align/rotate + per-shape animation state, PPTX shape and animation-target round trip, and the Calc data tools.

### Notes

- Grouping and on-canvas drag/resize handles remain deferred/blocked (see `GAP_ANALYSIS.md`).
## [0.7.1] - 2026-12-27

### Added

- **Writer footnotes and citations in DOCX:** export writes a real `word/footnotes.xml` part with separator entries, its content-type override and document relationship, `w:footnoteReference` runs, and Word `CITATION` field runs; import reads the footnotes part back into `WriterDoc.footnotes`, parses CITATION field instructions into `citations`, and drops the reference-only trailing paragraph so the body paragraph count is unchanged.
- **PDF footnotes and references:** `export_pdf` appends a footnote block and a References block below the body text.
- **Formula engine:** date functions `DATE`, `YEAR`, `MONTH`, `DAY` (Excel serial dates), financial functions `PMT`, `FV`, `PV`, `NPV`, statistics `STDEV`, `STDEVP`, `VAR`, `VARP`, and lookups `HLOOKUP`, `XLOOKUP` with `#N/A` / `#REF!` semantics.

### Changed

- **Version:** bumped to `0.7.1`.

### Tests

- VM suite is now 72 tests (was 69): DOCX footnote/citation round trip, PDF footnote text, and the new date/financial/lookup functions.

### Notes

- Remaining parity gaps (per-shape animation targeting, Presenter View, narration recording, legacy `.doc`/`.xls`/`.ppt`, SmartArt layout, OMML equations, ink persistence) stay documented in `GAP_ANALYSIS.md`.

## [0.7.0] - 2026-12-27

### Added

- **Slides ribbon (11 tabs):** File / Home / Insert / Draw / Design / Transitions / Animations / Slide Show / Record / Review / View.
- **Slide transitions:** 14 presets (none, morph, fade, push, wipe, split, reveal, cut, random bars, shape, uncover, cover, flash, fall over), duration in seconds, on-click or after-N-seconds advance, and Apply To All.
- **Slide animations:** 9 presets (appear, fade, fly in, float in, grow/shrink, blinds, checkerboard, disappear) with start mode (on click / with previous / after previous), duration, delay, and Apply To All.
- **PPTX effects round trip:** `<p:transition>` (including `p159:morph`) and a minimal `<p:timing>` animation tree are written on export and parsed back on import, with advance time read from `advTm`.
- **Design and View for Slides:** eight themes (Office, Indigo, Forest, Graphite, Ember, Cream, Rose, Midnight), 16:9 / 4:3 slide size, slide sorter and outline views, notes-pane toggle, hidden-slide flag.
- **Calc ribbon (7 tabs):** Home / Insert / Page Layout / Formulas / Data / Review / View, with View offering gridlines, formula bar and headings toggles, Freeze Panes / Unfreeze, and 100% / Fit W / Fit Page zoom.
- **Calc formula bar:** editable Name Box (type `B12` to jump), cancel and enter controls around the fx input; the status bar shows sheet Sum / Average / Count.
- **Formula engine additions:** PRODUCT, MEDIAN, SIGN, EXP, LN, LOG, LOG10, PI, ROUNDUP, ROUNDDOWN, TRUNC, CEILING, FLOOR, SUMPRODUCT, COUNTBLANK, EXACT, REPT, PROPER, REPLACE, INDEX, MATCH, CHOOSE, ISBLANK, ISERR, ISNA and NA, keeping Excel-compatible error codes.
- **Writer ribbon (10 tabs):** File / Home / Insert / Draw / Design / Layout / References / Mailings / Review / View.
- **Writer Design and References:** page-color themes, watermark text rendered across the page, Insert Table of Contents from document headings, footnotes with text entry, and citations, all stored on the document model.
- **Writer Draw:** pen presets and a Draw toggle for annotating (ink is not persisted to DOCX yet).
- **Release assets:** the workflow now also publishes `blood-office-vX.Y.Z.exe` and checksums both artifacts.

### Changed

- **Version:** bumped to `0.7.0`.

### Tests

- VM suite is now 69 tests (was 64): slide transition/animation state, PPTX transition/animation round trip, calc view toggles + name box, extended formula functions, and Writer design/reference state.

## [0.6.2] - 2026-12-27

### Added

- **Styles gallery cards + Styles Pane:** the Writer Home ribbon now renders the eight built-in styles (Normal, Title, Subtitle, Heading 1–3, Quote, Code) as "AaBb" preview cards with a blue active border, plus a **Styles Pane** toggle that lists the same styles in the right inspector. The View tab exposes both Styles Pane and Inspector toggles.
- **Merged single-row top bar:** the app mark, Writer/Calc/Slides mode tabs, the in-line Writer document tab strip, undo/redo, theme toggle, help, and window controls (maximize/restore, close) now share one 40 px bar. New/Open/Save/Save As/Export PDF moved into a new Writer **File** ribbon tab; Calc and Slides expose Export on their ribbons.
- **Per-tab zoom:** each Writer document tab stores its own zoom (`DocTab.zoom`, 25–400, default 100) and restores it when you switch tabs.
- **Fit Width and Fit Page:** the status bar has separate `Fit W` and `Fit P` buttons (page fit also accounts for viewport height).
- **Collapsible Inspector:** the right inspector collapses to a slim rail, and gains a Document summary plus Track Changes / Accept / Reject controls.

### Changed

- The status bar is pinned to the bottom of the window.
- **Version:** bumped to `0.6.2`.

### Tests

- VM suite is now 64 tests (was 61), adding per-tab zoom persistence, Fit Width/Fit Page clamping, and Styles Pane / Inspector / File ribbon coverage.

## [0.6.1] - 2026-12-27

### Added

- **Working zoom:** `State.zoom` (25–400, default 100) with Ctrl+= / Ctrl+- / Ctrl+0 and status-bar controls (minus, percent, plus, Fit uses the viewport width). Zoom proportionally scales the Writer page and text, the Calc grid metrics, and the Slides canvas text.
- **Calc chart insert group + per-app ribbon tabs:** Calc ribbon now has Home / Insert / Formulas / Layout / Data / Review tabs, with Insert offering bar, line, and pie chart creation plus the conditional-format entry; Slides ribbon gains Home / Insert / Design / Slide Show / Review tabs.

### Changed

- **Compact dark palette:** background `#1A1A1A`, panels `#222222`, ribbon `#262626`, canvas backdrop `#141414`, borders `#333333`, and a blue accent (`#2F80ED`) replacing the red accent.
- **Window size:** default window 1240×720 so it fits a 1366×768 work area without vertical overflow.
- **Version:** bumped to `0.6.1`.

### Tests

- VM suite is now 61 tests (was 59), adding zoom clamp/reset/fit and Calc/Slides ribbon tab + chart insert coverage.

## [0.6.0] - 2026-12-27

### Added

- **Byte-preserving DOCX re-save:** opening a `.docx` now anchors the document model to the source XML. Re-saving copies every untouched package part byte-for-byte (from the original ZIP compressed bytes) and reuses the original `word/document.xml` block for every paragraph whose modelled fields are unchanged; only edited or newly inserted blocks are regenerated. `WriterDoc` carries `src_zip` / `src_prefix` / `src_suffix` and each `WPara` carries `orig_xml` / `orig_key`.
- **GenOffice feature-port gap analysis:** `GAP_ANALYSIS.md` maps the 11 GenOffice feature areas to the current `src/` modules.

- **Writer formatting:** strikethrough, subscript/superscript, highlight colour, font family, left indent, and line spacing — modelled on `WPara` (`strike`, `vert`, `highlight`, `font`, `indent_left`, `indent_right`, `indent_first`, `line`), exported as `w:strike`/`w:vertAlign`/`w:shd`/`w:rFonts`/`w:ind`/`w:spacing`, imported back, and wired to ribbon/inspector controls plus a Clear Formatting action.
- **Local search (CLI):** `blood-office search <dir> <query>` scans a folder's `.docx`/`.xlsx`/`.pptx`/`.md`/`.txt`/`.csv`/`.html`/native files, extracts their text, and returns JSON hit counts per file. New `src/search.blood` with `count_occurrences`, `extract_search_text`, and `search_ext_supported`.
- **CLI parity additions:** `blood-office create doc|sheet|slides <out> [title]` writes a blank document, spreadsheet, or deck in the extension's format, and `blood-office slides audit <file>` reports empty titles, over-long bodies, and missing speaker notes as JSON. Help text updated.
- **Writer mail-merge preview:** a new Mailings ribbon tab opens a modal that loads a recipients CSV, steps through records, and shows the merged document text per record via `writer_merge_template`; `State` gains `mm_path`, `mm_rec`, `mm_records`.
- **Calc charts in XLSX:** native bar, line, and pie charts now export as real `xl/charts/chartN.xml` with a drawing anchor, drawing rels, and worksheet `<drawing>` reference (openpyxl loads the workbook), alongside the existing `.bsheet` persistence.
- **Writer page layout + headers/footers:** `WriterDoc` gains `orientation` (portrait/landscape), `margin_top/right/bottom/left` (twips), and `header`/`footer` text. Export writes `w:pgSz`/`w:pgMar`, plus `word/header1.xml`/`word/footer1.xml` parts when set; import reads them back. Layout tab gains orientation and margin controls, the inspector gains header/footer fields.
- **Writer multi-document tabs:** `DocTab` (`doc`, `path`, `dirty`, `sel`) on `State.w_tabs` with a tab strip above the ribbon — open up to N Writer documents, switch tabs without losing state, close tabs, and add a new blank tab. `open_active_impl` now carries the source-preservation fields and comments through a file open.
- **Writer comments:** `WComment` (`para`, `author`, `text`, `resolved`) on `WriterDoc.comments` with a Comments toggle and panel in the inspector — add a comment on the current paragraph, resolve/reopen, and delete. `State` gains `comments_open` and `comment_buf`.
- **Tracked changes accept/reject:** `WPara.rev` (`""` / `"ins"` / `"del"`) is exported as `<w:ins>`/`<w:del>` revisions, imported back from DOCX, and consolidated with `accept_revisions` / `reject_revisions`; the Review ribbon tab gains Accept All and Reject All.
- **Writer UI shell (part 1):** tabbed ribbon (Home / Insert / Layout / Review / View), a Track Changes toggle in the Review tab, and an extended Writer status bar showing page X of Y, word/character counts, and track-changes state. `State` gains `ribbon_tab` and `track_changes`.
- **GAP_ANALYSIS:** research-scale items (in-place PDF editing, PDF→OOXML layout analysis, OCR, `.glb` PowerPoint 3D, whiteboard/Visio import) marked BLOCKED with design notes.

### Changed

- **Version:** bumped to `0.6.0` across `package.blood`, `app_version()`, the About modal, status strip, and CLI output.

### Tests

- VM suite now has 59 tests (up from 46) covering byte-preserving DOCX re-save, formatting round-trips, tracked revisions, comments, multi-document tabs, layout, mail merge, xlsx charts, deck audit, and search.

## [0.5.0] - 2026-12-27

### Added

- **Writer redline compare:** `blood-office docs compare <orig> <rev> [--out <redline.docx>]` aligns two documents and exports a WordprocessingML redline carrying `<w:ins>`/`<w:del>` tracked revisions (author "Blood Office"); the CLI prints insert/delete counts as JSON.
- **Agent ops CLI and MCP server:** `docs read`/`docs apply`, `sheet read`/`sheet apply`, and `slides replace` apply atomic JSON operations in place only when every operation validates; `blood-office mcp` runs a JSON-RPC 2.0 stdio Model Context Protocol server exposing the same operations as tools, documented in `skills/blood-office/SKILL.md`.
- **In-app agent skill installer:** a Help-menu "Install Agent Skill" dialog writes the agent skill to `~/.claude/skills/blood-office/SKILL.md` or `~/.cursor/skills/blood-office/SKILL.md` from an embedded copy (regenerate with `scripts/gen_agent_skill.py`).
- **Calc native charts:** bar, line, and pie charts over a cell range, drawn in a theme-aware chart panel with Dark/Light parity; charts persist in the native `.bsheet` JSON format and are managed through the new `add_chart`/`remove_chart` JSON ops.
- **ODF import:** read-only import of `.odt`, `.ods`, and `.odp` documents wired into `--convert` and the open dialog.
- **Calc cross-sheet formulas:** references like `=Sheet2!A1` plus conditional and lookup functions.
- **Slides speaker notes:** notes are written to and read back from `.pptx` (`ppt/notesSlides`).

### Changed

- **xlsx conditional-format roundtrip:** conditional-format rules now survive `.xlsx` import and export; `--info` gained `[--json]` and `--merge` gained `[--pdf]`.
- **Version:** bumped to `0.5.0` across `package.blood`, `app_version()`, the About modal, status strip, and CLI output.
- **Tests:** the VM suite now contains 46 tests (up from 30), covering JSON ops, the redline exporter, ODF import, speaker notes, charts, and the embedded agent skill.

## [0.4.0] - 2026-12-27

### Added

- **Writer tables:** insert N x M tables from the ribbon with click-to-edit cells, a header-row toggle, add/remove rows and columns, and per-cell bold and alignment; tables export as real Word tables with a shaded header, render as a bordered grid in the PDF writer, and round-trip through Markdown pipe tables.
- **HTML import:** `.html`/`.htm` files open into Writer - headings, paragraphs, lists, blockquotes, code blocks, entity escapes, and tables become document content; also wired into `--convert`.
- **Calc conditional formatting:** per-column rules (above / below / equal to a number) with a color picker in a rule modal; matching cells highlight at render time from their evaluated display value, and rules persist in the native `.bsheet` format. The sample book ships with a rule.
- **Status strip:** a live strip under the chrome shows the dirty-state dot, status message, open file label, and version.
- **Document summary CLI:** `blood-office --info <file>` prints the type, title, counts, headings, sheets with rule counts, or slide titles for every supported format.
- **Mail-merge CLI:** `blood-office --merge <template> <recipients.csv> <dir>` fills `{Field}` placeholders across paragraphs, titles, and table cells and writes one `.docx` per CSV record.
- **Localized READMEs:** all 23 language READMEs under `docs/readmes/` are now genuine full translations (Spanish, Portuguese, German, French, Simplified and Traditional Chinese, Japanese, Korean, Arabic, Russian, Italian, Polish, Czech, Hungarian, Dutch, Indonesian, Malay, Vietnamese, Turkish, Thai, Hindi, Hebrew, and Dari), with working language-switcher links in every README.

### Changed

- **Theming:** theme tokens per mode with a Light/Dark toggle, plus help-dropdown and window-icon wiring fixes.
- **Version:** bumped to `0.4.0` across `package.blood`, `app_version()`, the About modal, status strip, and CLI output.
- **Screenshots:** refreshed studio captures at 2x resolution showing the new tables and conditional-format rules, with matching WebP/JPEG site variants.
- **Tests:** the VM suite now contains 30 tests covering tables, conditional-format rules, HTML import, and mail merge.

## [0.3.0] - 2026-12-27

### Added

- **Application icon:** new transparent rounded-square Blood Office logo, embedded in `blood-office.exe` as a nine-size Windows icon resource (16–256 px, BMP entries plus a PNG 256 px entry) and applied to the window, taskbar, and Alt+Tab switcher at runtime through `WM_SETICON` (`build-support/icon/window_icon.c`, `src/win_icon.blood`).
- **Icon pipeline:** `assets/icon/` (source logo, multi-size `.ico`, `.rc`, compiled `.res.lib`) and `scripts/build_icon_res.py` to rebuild the ICO, resource file, favicons, PWA icons, and Open Graph card.
- **Branding:** README logo header, site favicon/apple-touch-icon/manifest, social preview card, and icon-based navigation and footer on the project site.
- **Editor upgrades (Writer):** ribbon buttons now reflect the selected paragraph's style, bold/italic/underline, list, and alignment; Heading 3 joins the ribbon; color chips gain hover and picked borders; inspector swatches show real colors; Find reports a match count and offers a single Replace action; underline renders on the page.
- **Editor upgrades (Calc):** number-format and alignment buttons reflect the selected cell; Sort Z-A and Clear Fill join the ribbon; row headers select their row; cell text truncates at 28 characters; `Escape` reverts the formula bar.
- **Editor upgrades (Slides):** two-column slides edit as two columns; bullets gain delete buttons; thumbnails preview the accent bar and bullet lines; Blank joins the insert ribbon; title-style slides get deeper padding.
- **Shell:** Undo and Redo buttons in the top chrome; `Ctrl+O`, `Ctrl+N`, `Ctrl+Shift+S`, and `Escape`/`Enter` shortcuts; one `app_version()` constant for the About box, status bar, and CLI.

### Changed

- **Version:** bumped to `0.3.0` across `package.blood`, `app_version()`, the About modal, status bar, and CLI output.
- **Screenshots:** refreshed for the updated UI at 2× resolution with matching WebP/JPEG site variants.
- **Windows toolchain:** LLVM auto-discovery now searches generic hidden/local tool directories instead of a vendor-specific workspace path.
- **CI:** smoke tests assert that the built executable contains at least one embedded icon group.
- **Tests:** the VM suite now contains 24 tests, including headless-capture modal suppression.

### Fixed

- Offscreen `--headless-render` captures no longer show the About modal opened by the scripted `Tab` + `Space` smoke input.

## [0.2.0] - 2026-12-27

### Added

- **Calc formula functions:** `IFERROR`, `MID`, `FIND`, `SEARCH`, `SUBSTITUTE`, and `VALUE`, with VM test coverage (the suite now contains 23 tests).
- **Project documentation:** `README.md` with badges, table of contents, and download links; `CONTRIBUTING.md`, `CODE_OF_CONDUCT.md`, `SECURITY.md`, `SUPPORT.md`, and `CHANGELOG.md`.
- **Technical documentation:** `docs/ARCHITECTURE.md` (layers, module map, OOXML/PDF pipelines, Windows bootstrap), `docs/USER_GUIDE.md` (studio tour, shortcuts, CLI workflows), and `docs/COMPATIBILITY.md` (format support matrix).
- **Project site:** static landing page in `docs/` published with GitHub Pages.
- **Automated validation:** `scripts/validate_samples.py` verifies generated `.docx`, `.xlsx`, `.pptx`, `.pdf`, `.csv`, `.md`, and native JSON files with independent third-party parsers (`python-docx`, `openpyxl`, `python-pptx`, `pypdf`), including CLI conversion roundtrips.
- **Tag-driven releases:** `.github/workflows/release.yml` builds, verifies, packages, and publishes a GitHub Release with `SHA256SUMS.txt` and release notes extracted from this changelog via `scripts/release_notes.py`.
- **Community health files:** issue forms, pull request template, Dependabot configuration for GitHub Actions, `CODEOWNERS`, and `.editorconfig`.

### Changed

- **CI pipeline:** caches the Blood toolchain, runs `blood lint src/`, builds the native Windows GUI through `scripts/windows_toolchain.py build`, exercises CLI error paths, validates every sample and converted artifact with third-party parsers, and publishes a single `blood-office-windows-x86_64` artifact that the release workflow reuses.
- **Windows native toolchain:** `windows_toolchain.py` now installs the header shims inside Clang's resource include tree and builds its own CRT-free `ccshim.exe` launcher; the CRT stubs gained `wmemchr`/`__imp_wmemchr` for ucrt 26100 `dllimport` call sites, and the `intrin.h` shim forwards to Clang's `immintrin.h` so SDK 26100's `wchar.h` compiles without MSVC inline-asm headers.
- **Release archive:** `blood-office-windows-x86_64.zip` now bundles `README.md`, `LICENSE`, `CHANGELOG.md`, and sample files alongside `blood-office.exe`, with a `SHA256SUMS.txt` companion asset.
- **`--help` output:** restructured with a usage block, option descriptions, and the list of supported formats; version strings now report `0.2.0`.

### Fixed

- `--help` printed a literal `Usage:/n` instead of a line break.

## [0.1.0] - 2026-12-26

### Added

- Initial public release of Blood Office, a native desktop office suite written in Blood `0.0.22`.
- **Writer:** styled paragraphs (Title, Subtitle, Heading 1–3, Quote, Code, Normal), alignment, bold/italic/underline, font sizing, text colors, bullet and numbered lists, outline navigator, find and replace, document statistics, `.docx` OpenXML import/export, Markdown, plain text, `.bdoc`, and multi-page PDF 1.4 export.
- **Calc:** multi-sheet workbooks, recursive-descent formula engine with 25+ functions and error values, cycle detection, number formats, AutoSum, sorting, row insertion/deletion, `.xlsx` OpenXML import/export with cached formula results and styles, CSV/TSV, and `.bsheet`.
- **Slides:** six layouts, theme presets, speaker notes, slide rail with reorder/duplicate/delete, 16:9 widescreen canvas, full-screen Present mode, `.pptx` OpenXML import/export, and `.bslides`.
- **Shell:** shared GPU-accelerated window (Win32 + Direct3D 12 + DirectWrite via Blood's `ui` toolkit), per-studio undo/redo, native open/save dialogs, keyboard shortcuts, modal dialogs, and batch CLI conversion.
- **Windows bootstrap:** CRT-free startup, header compatibility shims, and post-link PE TLS fixup for hosts with standalone LLVM + Windows SDK.
- **Tests:** 22 VM-engine unit and roundtrip tests covering models, formulas, codecs, CSV, JSON, state transitions, and PDF output.

[Unreleased]: https://github.com/saboorsarem/Blood-Office/compare/v0.17.0...HEAD
[0.17.0]: https://github.com/saboorsarem/Blood-Office/compare/v0.16.0...v0.17.0
[0.14.0]: https://github.com/saboorsarem/Blood-Office/compare/v0.13.0...v0.14.0
[0.3.0]: https://github.com/saboorsarem/Blood-Office/compare/v0.2.0...v0.3.0
[0.2.0]: https://github.com/saboorsarem/Blood-Office/compare/v0.1.0...v0.2.0
[0.1.0]: https://github.com/saboorsarem/Blood-Office/releases/tag/v0.1.0
