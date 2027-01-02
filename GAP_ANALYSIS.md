# GenOffice Writer Feature Port — Gap Analysis

Status against **Blood Office v0.5.0** (`src/`, Blood 0.0.30, pure Blood, Win32 + D3D12 + DirectWrite).
Every row names the real file(s) and function(s) in this repository. Registered against the 46-test VM suite.

Legend: **Shipped** = already in the repo · **Partial** = some of the capability exists · **Missing** = nothing yet · **Out of scope** = conflicts with the port's hard rules (AI, web runtime, trademarks).

---

## 1. UI shell & chrome (Writer)

| Item | Status | Where it lives today | Gap / plan |
|---|---|---|---|
| Multi-document tab bar | **Missing** | `src/app_state.blood` `State.writer: WriterDoc` — one document per studio | Add `docs: Vec<WriterDoc>` + active index + per-tab path/dirty/undo stacks in `State`; tab strip in `src/gui.blood` chrome |
| AutoSave toggle | **Missing** | `src/app_files.blood` save path is manual only | Add `autosave: bool` state, timer-less trigger after input commit in `src/gui.blood` `on()` |
| Save | **Shipped** | `src/gui.blood` `.Save` → `save_active_to`, `src/app_files.blood` | — |
| Undo / Redo | **Shipped** | `src/app_state.blood` `w_undo` / `w_redo` stacks, `apply_undo` / `apply_redo` | — |
| Editing mode selector (Editing / Viewing / Suggesting) | **Missing** | `src/app_state.blood` `State` has no edit-mode field | Add `wire_mode` + gate input handlers in `gui_writer.blood` / `app_state.blood` |
| Show Comments toggle + Comments panel | **Missing** | no comment model at all | Needs comment model (see §2) then a toggle in `gui_writer.blood` inspector |
| Tabbed ribbon (File/Home/Insert/Draw/Design/Layout/References/Mailings/Review/View) | **Missing** | `src/gui_writer.blood` `draw_writer_ribbon` is a single flat ribbon | Add `ribbon_tab` state and per-tab row builders |
| Bottom status bar (Page X of Y, counts, Track Changes state, view buttons, zoom slider) | **Partial** | `src/gui_theme.blood` status strip + `State.status`; `word_count`/`char_count` in `src/model.blood` | Status strip exists but lacks page X of Y, track-changes indicator, zoom slider |
| Page canvas — A4, margins, crop marks, zoom | **Partial** | `src/gui_writer.blood` `draw_writer`: fixed `816×1056` A4 page | Add margin/crop marks and a `zoom: f64` transform |
| Dark / Light parity | **Shipped** | `src/gui_theme.blood` token functions, `State.dark_mode` | Keep parity for every new surface |

## 2. Writer engine & formatting

| Item | Status | Where | Gap |
|---|---|---|---|
| Font family picker | **Missing** | `WPara` (`src/model.blood`) has `size_pt`, `color`, no font | Add `font_family: str` to `WPara`, emit `w:rFonts` in `src/docx.blood` `docx_run_xml` |
| Font size dropdown | **Partial** | `WFontSizeStep(bool)` in `src/app_state.blood` steps size | Add a dropdown in `gui_writer.blood` |
| Strikethrough | **Missing** | — | Add `strike: bool` to `WPara`, `w:strike` run prop |
| Subscript / superscript | **Missing** | — | Add `vert_align: str` (`""`/`sub`/`sup`), `w:vertAlign` |
| Highlight colour | **Missing** | — | Add `highlight: str`, `w:highlight` |
| Text colour | **Shipped** | `WColor` msg, `para.color`, `w:color` in `docx_run_xml` | — |
| Clear formatting | **Missing** | — | Add a `WClearFormat` msg resetting the formatting fields to style defaults |
| Indents (left / right / first-line) | **Missing** | — | Add `indent_left/right/first: i64` (twips), `w:ind` in `docx_para_props` |
| Line spacing | **Missing** | — | Add `line_spacing: u64` (240 = single), `w:spacing` |
| Bullet / numbered lists | **Shipped** | `WPara.list_kind`, `docx_numbering_xml`, `gui_writer.blood` | — |
| Styles gallery (incl. "No Spacing") | **Partial** | `style_default_size` / `style_default_bold` in `src/model.blood` cover Title, Subtitle, H1–3, Quote, Code; no "No Spacing" | Add style + gallery row |
| Styles pane (create / edit / apply named styles) | **Missing** | outline rail in `gui_writer.blood` is structure-only | Add a style registry to `WriterDoc` |
| Tables | **Shipped** | `WTable`/`WCell`, `table_*` helpers in `src/model.blood`, `docx_table_xml`, ribbon/inspector controls | — |
| Headers / footers | **Missing** | `docx_document_xml` writes a fixed `<w:sectPr>` | Add `header: str`, `footer: str` to `WriterDoc`, `word/header1.xml` + rels in `docx_package` |
| Footnotes | **Missing** | — | Needs footnotes part + `w:footnoteReference` |
| Comments | **Missing** | — | Needs comment model + `word/comments.xml` + anchors |
| Equations | **Missing** | — | Needs OMML (`m:oMath`) in `docx_run_xml` |
| Content controls | **Missing** | — | Needs `w:sdt` blocks |
| Multi-column layout | **Missing** | — | `w:sectPr/w:cols` |
| Track changes (`w:ins` / `w:del`) + accept / reject | **Partial** | `src/docx.blood` `export_redline` writes `<w:ins>`/`<w:del>` into a redline `.docx`; no revision model inside `WriterDoc` and no accept/reject | Add a revision model (`Rev { kind, text, author }`) and `WAcceptAll` / `WRejectAll` |
| Mailings — MERGEFIELD insertion, merge from CSV/XLSX, preview per record, merge to one doc | **Partial** | `src/cli.blood` `--merge <tpl> <csv> <dir>` (writes one `.docx` per record) | Add in-GUI field insertion + preview and a single-doc merge mode |
| References — footnotes/endnotes, citations, table of contents | **Missing** | — | TOC = generated paragraph list; citations = bibliography model |
| Design theme presets | **Missing** | only Dark/Light in `gui_theme.blood` | Add document theme presets (font/colour sets) |
| Layout — margins, orientation, columns, page breaks | **Missing** | `docx_document_xml` hard-codes `pgSz`/`pgMar` | Move layout into `WriterDoc` |
| Markdown import/export, HTML import | **Shipped** | `src/model.blood` (`writer_to_markdown`, markdown reader), `src/cli.blood` | — |
| PDF export | **Shipped** | `src/pdfout.blood` | — |

## 3. Byte-preserving OOXML (Writer)

| Item | Status | Where | Gap |
|---|---|---|---|
| Open DOCX → block tree anchored to original XML | **Missing** | `src/docx.blood` `import_docx` parses into `WriterDoc` and drops the source XML | Store `document.xml` + per-paragraph byte spans (or source XML fragments) in the model |
| Save: splice only dirty blocks; copy untouched ZIP entries byte-for-byte | **Missing** | `docx_package` always rebuilds every part via `zip_write_text_entries` | Add `export_docx_preserving`, copying non-`document.xml` entries from the original archive |
| Round-trip styles / numbering / comments / tracked changes / headers / footers / equations | **Missing** | model flattening (see §2) | Depends on §2 model fields |

## 4. PDF engine (Writer)

| Item | Status | Where | Gap |
|---|---|---|---|
| PDF export (multi-page A4, fonts, tables, page numbers) | **Shipped** | `src/pdfout.blood` | — |
| In-place PDF text edit (rewrite content stream, original fonts) | **BLOCKED** | no PDF reader/parser exists | Design note below; pure-Blood rewrite is research-scale |
| PDF → DOCX / XLSX / PPTX conversion with layout analysis | **BLOCKED** | — | Design note below; needs a layout-analysis engine |
| OCR for scanned pages | **BLOCKED** | — | Requires a host-specific OCR binding; no pure-Blood path |

## 5. Markdown & HTML

| Item | Status | Where | Gap |
|---|---|---|---|
| Markdown read/write | **Shipped** | `src/model.blood` | — |
| Markdown block editor (headings, lists, tables, images, code, Mermaid, wiki-links `[[...]]`, backlinks, graph view) | **Partial** | plain Markdown text import/export only | Needs a block-level markdown model + mermaid/wiki-link handling |
| Markdown → DOCX on-device | **Shipped** | `--convert` path in `src/cli.blood` | — |
| HTML → DOCX (headings, paragraphs, lists, tables, cards, KPI rows, form fields) | **Partial** | HTML import in `src/model.blood` (headings, paragraphs, lists, quotes, tables, entities) | Add card/KPI/form-field mapping |
| HTML editor (click restyle, double-click edit, source view) | **Missing** | — | — |

## 6. Calc (sheets)

| Item | Status | Where | Gap |
|---|---|---|---|
| Cross-sheet references | **Shipped** | `src/formula.blood`, `calc_model.blood` | — |
| Defined names | **Missing** | — | Add a name table to `CalcBook` |
| Pivot tables / slicers / formula tracing | **Missing** | — | — |
| Charts (column/bar/line/pie) with Dark/Light parity | **Shipped** | `src/calc_model.blood` `Chart` + `chart_points`, `src/gui_calc.blood` `draw_calc_charts` | — |
| Charts persisted in XLSX | **Shipped** | `src/xlsx.blood` `xlsx_chart_xml`, `xl/drawings/drawing1.xml` | — |
| Conditional formatting in XLSX | **Shipped** | `src/xlsx.blood` `conditionalFormatting` + `dxfs`, round-trip test | — |
| Cell-embedded pictures / cell notes with pictures | **Missing** | — | — |
| More functions + robust error handling | **Partial** | 30+ functions in `src/formula.blood` | Extend function table |
| Data validation, Consolidate, Subtotals, Flash Fill, What-If, row Group/Ungroup | **Shipped** | `src/calc_tools.blood`, Data ribbon, XLSX `<dataValidations>` + outline rows | — |
| XLSX import/export (shared strings, formulas + cached values, styles, multi-sheet) | **Shipped** | `src/xlsx.blood` | — |

## 7. Slides

| Item | Status | Where | Gap |
|---|---|---|---|
| Slide masters / layouts / theme presets | **Partial** | layouts + 5 presets in `src/slides_model.blood`; masters in `src/pptx.blood` | Add editable master model |
| Picture/table painting on the canvas | **Shipped** | `src/slide_canvas.blood`, `src/slide_pics.blood` (full-resolution `ui.ImageId` via `ui.app.Runner.with_window` → `Window.upload_image`), `image` package | — |
| On-canvas selection ring, drag-to-move and drag-resize | **Shipped** | `src/slide_drag.blood`: pointer coordinates from `ui.InputEvent`, corner grip for resize, undo snapshot per drag | Drag-rotate stays on the inspector |
| Group scaling + group move | **Shipped** | `shape_group_bounds`, `shape_group_scale`, `shape_group_move` | — |
| Picture crop on export | **Shipped** | `pptx_crop_src_rect` writes `a:srcRect` for fill/crop pictures | — |
| Nested groups (group inside a group) | **Shipped** | `GroupNode` tree on `Slide`, recursive group ops and `p:grpSp` export/import |
| Smart guides, non-destructive cropping | **Missing** | — | — |
| Insert `.glb` 3D model → PowerPoint 3D | **BLOCKED** | — | Design note below; PPTX 3D is model3d + embedded GLB, beyond current codec |
| Record narration (pause/resume) + timings in PPTX | **Missing** | — | — |
| Speaker notes in PPTX | **Shipped** | `src/pptx.blood` `ppt/notesSlides` (v0.5.0) | — |
| PPTX round-trip (masters, layouts, theme, 16:9, DrawingML, bullets, backgrounds) | **Shipped** | `src/pptx.blood` | — |

## 8. Whiteboard

| Item | Status | Where | Gap |
|---|---|---|---|
| Flowcharts, swimlanes, org charts, mind maps, architecture, sequence diagrams | **BLOCKED** | no whiteboard module | Design note below; full whiteboard engine out of scope for this batch |
| Import Visio `.vsdx`, Mermaid, draw.io, Excalidraw | **BLOCKED** | — | Design note below |
| Export PNG / SVG / PDF / `.vsdx` | **BLOCKED** | — | Design note below |

## 9. Legacy & ODF import (read-only)

| Item | Status | Where | Gap |
|---|---|---|---|
| `.odt` / `.ods` / `.odp` read-only import | **Shipped** | `src/odf.blood` (v0.5.0) | — |
| `.ott` / `.ots` / `.otp` templates | **Missing** | — | Add template extensions to the `odf.blood` detect path |
| `.doc` / `.dot` (Word binary) | **Missing** | — | — |
| `.xls` (BIFF) | **Missing** | — | — |
| `.ppt` | **Missing** | — | — |
| `.hwp` / `.hwpx` | **Missing** | — | — |
| `.csv` / `.tsv` | **Shipped** | `src/csvcodec.blood` | — |

## 10. Local search (non-AI)

| Item | Status | Where | Gap |
|---|---|---|---|
| On-device full-text index (DOCX/XLSX/PPTX/PDF/MD/HTML), CJK-aware | **Missing** | — | New index module; no SQLite dependency in pure Blood — use the native JSON store + linear scan or a small inverted index |
| Search UI on home screen | **Missing** | — | `src/gui.blood` start screen is a studio launcher only |

## 11. CLI parity (non-AI)

| Item | Status | Where | Gap |
|---|---|---|---|
| `--convert`, `--info [--json]`, `--merge`, `--write-samples`, `--version`, `--help` | **Shipped** | `src/cli.blood` | — |
| `docs read` / `docs apply` / `docs compare` | **Shipped** | `src/cli.blood` `docs_cmd`, `src/ops.blood` | — |
| `sheet read` / `sheet apply` | **Shipped** | `src/cli.blood` `sheet_cmd` | — |
| `slides replace` | **Shipped** | `src/cli.blood` `slides_replace_cmd` | — |
| `create` (new doc from template/sample) | **Missing** | — | — |
| `slides render` / `slides audit` | **Missing** | — | — |
| `render` (headless render to PNG/PDF for docs/sheets/slides) | **Partial** | `--headless-render` exists as a GUI smoke path | Add a real render command |
| JSON output + atomic edits (a rejected op leaves the file untouched) | **Shipped** | `src/ops.blood` `apply_sheet_ops` validates before write | Keep for new commands |

---

## Hard-rule reconciliation

- **No AI surface** — no sidebar, no LLM calls, no voice, no AI reranking. This port does not add any.
- **Existing MCP server + `SKILL.md`** — these are already in v0.5.0 (`src/mcp.blood`, `skills/blood-office/SKILL.md`, `src/agent_skill.blood`) from the Batch 3/4 work and are agent-facing tooling, not a GenOffice AI feature. They are left untouched by this port. Removing them is a separate decision — flag it and they can be dropped.
- **No Electron / TS / Node / React / web deps** — every item above is planned as pure Blood.
- **No GenOffice / Genspark trademarks** — new modules use Blood Office naming; no `ee/` code is copied.
- **Keep 46 tests passing, add tests for every feature** — the VM suite is at 46 (test files: `src/*_tests.blood`); each new engine feature lands with a test.
- **`validate_samples.py`** — `scripts/validate_samples.py` already validates the generated `.docx/.xlsx/.pptx/.pdf` with independent parsers; new exports must stay green there.

## Recommended sequencing

1. **Byte-preserving DOCX round-trip** (§3) — the foundational piece; keep `document.xml` and untouched ZIP entries, reuse original XML for unchanged blocks.
2. **Writer formatting + track changes** (§2): font family, strike, sub/sup, highlight, indents, line spacing, clear-format, headers/footers, comments, accept/reject revisions.
3. **Writer UI shell** (§1): multiple document tabs, ribbon tabs, status bar, editing modes, zoom/margins.
4. **Calc XLSX parity** (§6): charts and conditional formatting in XLSX, defined names.
5. **Slides + whiteboard** (§7, §8), then **legacy/ODF** (§9), **markdown/HTML** (§5), **local search** (§10), **CLI** (§11).
6. Update `docs/COMPATIBILITY.md`, `CHANGELOG.md`, and docs after each step.

---

## BLOCKED items — design notes

These items are marked **BLOCKED** rather than attempted: each needs an engine that
is research-scale in pure Blood and would not fit the current codec architecture.

### In-place PDF text editing (rewrite content stream, original fonts)
- **Why blocked:** requires a full PDF read path (objects, xref, streams, font/encoding
  tables) plus a content-stream tokenizer/rewriter that can map a text run back to its
  font and metrics. `src/pdfout.blood` is a write-only PDF 1.4 emitter; no reader exists.
- **What a real path would need:** PDF parser (cross-reference table, object streams),
  font parser for the embedded Type1/TrueType subset, content-stream tokenizer with
  text-matrix tracking, and a writer that keeps untouched bytes. Out of scope for the
  pure-Blood port; would need a dedicated module + large test corpus.

### PDF → DOCX / XLSX / PPTX conversion with layout analysis
- **Why blocked:** needs text extraction plus layout reconstruction (column detection,
  table inference, line grouping). Depends on the same missing PDF reader as above.
- **What a real path would need:** PDF text-with-position extraction, a layout analyzer,
  and a mapping to the Writer/Calc/Slides models.

### OCR for scanned pages
- **Why blocked:** OCR needs a model/runtime binding to the OS or an external engine, and
  Blood Office is a pure-Blood app with no such binding (and no external deps allowed by
  the port's hard rules).
- **What a real path would need:** a host OCR binding (e.g. Windows.Media.Ocr) exposed
  through `std.sys`/FFI, which is platform-specific and not part of Blood's standard library.

### Insert `.glb` 3D model → PowerPoint 3D
- **Why blocked:** PowerPoint 3D requires `p:model3d` with an embedded GLB part, camera,
  and `mc:AlternateContent` fallback; `src/pptx.blood` has no 3D/DrawingML media support.
- **What a real path would need:** GLB container embedding into the PPTX package, a
  `model3d` XML writer, and viewer support in the Slide canvas.

### Whiteboard engine (diagrams, Visio/Mermaid/draw.io imports, exports)
- **Why blocked:** a full whiteboard is a new subsystem (scene graph, connectors, text
  layout, hit-testing, export) and the importers (`.vsdx` OPC XML, Mermaid, draw.io,
  Excalidraw) each are their own codec.
- **What a real path would need:** a `src/board*.blood` scene model, a canvas renderer,
  and per-format importers/exporters. Deferred; not attempted in this batch.

## v0.7.0 port status (Calc / Writer / Slides)

Landed in 0.7.0 (pure Blood, all VM-tested):

- **Slides:** 11-tab ribbon, transitions (14 presets, duration, advance timing, apply to all), animations (9 presets, start mode, duration, delay), eight themes, 16:9 / 4:3 size, slide sorter and outline views, notes toggle, hidden flag, PPTX `<p:transition>` + `<p:timing>` round trip.
- **Calc:** 7-tab ribbon, editable Name Box, cancel/enter around the fx bar, sheet stats in the status bar, gridlines / formula bar / headings toggles, freeze-pane marker, extended function library with Excel-compatible error codes.
- **Writer:** 10-tab ribbon, page colors, watermark, TOC from headings, footnotes and citations on the model, pen presets.

### Deferred or blocked in this batch

| Feature | Status | Notes |
|---|---|---|
| Freehand ink persistence (Writer Draw / Slides Draw) | **DEFERRED** | Pen presets toggle and the canvas shows the mode, but stroke geometry is not captured (the `ui` package exposes no pointer path/position events) and DOCX/PPTX ink parts are not written. |
| PowerPoint Presenter View, Rehearse Timings, narration recording | **BLOCKED** | Needs a second display surface and audio capture host; no pure-Blood path to `ui` audio or a second window. |
| Legacy binary `.xls` / `.doc` / `.ppt` import | **BLOCKED** | CFB/OLE compound-file parsing plus BIFF/MS-DOC format decoders are each their own codec; `.xlsx` / `.docx` / `.pptx` / `.ods` remain supported. |
| SmartArt / diagram auto-layout | **DEFERRED** | Diagrams render as text boxes; a layout engine for SmartArt hierarchies is not implemented. |
| PDF export for footnotes and citations | **DEFERRED** | Footnotes and citations render on the page and live in the model; the PDF writer emits body paragraphs, tables and page numbers only. |
| Equations (OMML) editor | **DEFERRED** | Equation text is plain text in the model; OMML is not generated. |

## v0.7.1 port status

Landed in 0.7.1:

- Writer footnotes + citations now export to a real `word/footnotes.xml` part and CITATION fields, import back, and render in the PDF export.
- Formula engine gains `DATE`/`YEAR`/`MONTH`/`DAY`, `PMT`/`FV`/`PV`/`NPV`, `STDEV`/`STDEVP`/`VAR`/`VARP`, `HLOOKUP`, `XLOOKUP`.

### Still deferred or blocked after v0.7.1

| Feature | Status | Notes |
|---|---|---|
| Per-shape animation targeting (Slides) | **DEFERRED** | Slide shapes are generated from the layout at export time (no persistent shape list with ids); animations bind to the title placeholder (`spid=2`). Adding a shape model is the prerequisite. |
| Shape selection, z-order, align/distribute, rotate, group | **DEFERRED** | Same reason: the deck model has no shape objects to select, only layout + text fields. |
| Presenter View, Rehearse Timings, narration recording | **BLOCKED** | Needs a second present window surface and audio capture; the `ui` package exposes neither. |
| Freehand ink (Draw tabs, Writer and Slides) | **BLOCKED** | No pointer-path / pointer-position events in `ui`; stroke geometry cannot be captured, so no DOCX/PPTX ink parts are written. |
| PivotTable model + XLSX pivot cache | **DEFERRED** | Native pivot grouping is not implemented; Excel pivot cache XML is out of scope for this batch. |
| Slicers / Timeline | **BLOCKED** | Depends on the pivot model above. |
| What-If Analysis, Data Validation, Consolidate, Subtotals, Text to Columns, Flash Fill, Remove Duplicates, Group/Ungroup | **DEFERRED** | Not implemented in this batch; the Calc ribbon keeps the core Home/Insert/Formulas/Data/Page Layout/Review/View commands only. |
| Employee-style advanced spelling/thesaurus/translate | **BLOCKED** | No local dictionary or translation data ships with the repository; no pure-Blood oracle to call. |
| OMML equation editor | **BLOCKED** | Equation text stays plain text; OMML generation is not implemented. |
| Legacy `.doc` / `.xls` / `.ppt` import | **BLOCKED** | CFB/OLE compound-file parsing plus BIFF/MS-DOC decoders are research-scale; `.docx`/`.xlsx`/`.pptx`/`.odt`/`.ods`/`.odp` are supported. |
| SmartArt / diagram auto-layout | **DEFERRED** | Diagrams remain text boxes; no SmartArt layout engine. |

## v0.8.0 port status

Landed in 0.8.0:

- Slides now have a persistent shape model (ids, geometry, rotation, text, fill) with selection, z-order, align, distribute, rotate, duplicate, delete and add-text-box; animations bind to shape ids and round-trip through <p:timing> (spTgt spid); shapes export/import with geometry.
- Calc data tools: Remove Duplicates, Text to Columns, Pivot summary sheet (Sum/Count/Average).

### Still deferred or blocked after v0.8.0

| Feature | Status | Notes |
|---|---|---|
| On-canvas shape selection handles, drag-to-move, drag-resize, drag-rotate | **BLOCKED** | `ui.Box` is flex-only: there is no absolute canvas positioning or pointer-coordinate event, so shape geometry cannot be edited by dragging on the slide canvas. All geometry edits go through the inspector (move/rotate/align/distribute) and the model. |
| Group / ungroup shapes | **DEFERRED** | Needs a group container in the model and grouped hit-testing; not implemented. |
| Picture and table shapes in the model | **DEFERRED** | Shapes support text, title/subtitle/body placeholders and rectangles; pictures and tables are not yet shape kinds. |
| Freehand ink (Draw tabs) | **BLOCKED** | No pointer-path events in `ui`; no DOCX/PPTX ink parts are written. |
| Presenter View, Rehearse Timings, narration recording | **BLOCKED** | No second present window surface or audio capture in `ui`. |
| Pivot table Excel cache (XLSX pivot XML) | **BLOCKED** | The native pivot summary sheet is implemented; Excel's pivotCacheDefinition/Records parts are not written, so pivots are not exported as Excel PivotTables. |
| Slicers / Timeline | **BLOCKED** | Depends on the Excel pivot cache. |
| Data Validation, Consolidate, Subtotals, Group/Ungroup rows, Flash Fill, What-If Analysis | **DEFERRED** | Not implemented in this batch; the Calc Data ribbon now carries sort, insert/delete row, Remove Duplicates, Text to Columns and Pivot Summary. |
| Conditional formatting in XLSX | **DONE** | Rules already round-trip through `dxfs`/`conditionalFormatting` parts (existing test). |
| Spelling / thesaurus / translate | **BLOCKED** | No local dictionary or translation data ships with the repo. |
| OMML equations, SmartArt auto-layout | **BLOCKED** | Equation text stays plain text; no SmartArt layout engine. |
| Legacy `.doc` / `.xls` / `.ppt` import | **BLOCKED** | CFB/OLE + BIFF/MS-DOC decoders are research-scale; `.docx`/`.xlsx`/`.pptx`/`.odt`/`.ods`/`.odp` remain supported. |

## v0.9.0 port status

Landed in 0.9.0:

- Slides: picture shapes with embedded media parts, table shapes (DrawingML tables), group containers with group/ungroup and group-aware transforms; PPTX round trip for all three.
- Toolchain: the repo is pinned to Blood 0.0.30.

### Still deferred or blocked after v0.9.0

| Feature | Status | Notes |
|---|---|---|
| Painting pictures and tables on the D3D slide canvas | **DEFERRED** | `ui` exposes `View.image` + `ui.Window.upload_image`, but the app shell does not decode PNG/JPEG into RGBA or hold a window image store, so pictures/tables round-trip in the model and PPTX and list in the inspector without being drawn on the canvas. |
| On-canvas handles / drag-move / drag-resize / drag-rotate | **BLOCKED** | `ui.Box` is flex-only with no absolute positioning or pointer-coordinate events; geometry edits go through the inspector and model. |
| Nested groups, group scaling, picture crop mode applied on export | **DEFERRED** | Groups are a flat id; crop mode is stored but PPTX export uses stretch fill. |
| Excel PivotTable cache, slicers, timeline | **BLOCKED** | Native pivot summary sheets only; Excel pivot cache XML is not written. |
| Data Validation, Consolidate, Subtotals, row Group/Ungroup, Flash Fill, What-If | **DEFERRED** | Not implemented; Data ribbon covers sort, row insert/delete, Remove Duplicates, Text to Columns and Pivot Summary. |
| Presenter View, narration/rehearse recording, freehand ink | **BLOCKED** | No second present window surface, audio capture or pointer-path events in `ui`. |
| Spelling / thesaurus / translate, OMML equations, SmartArt auto-layout | **BLOCKED** | No local dictionary/translation data or layout engine. |
| Legacy `.doc` / `.xls` / `.ppt` import | **BLOCKED** | CFB/OLE + BIFF/MS-DOC decoders are research-scale; `.docx`/`.xlsx`/`.pptx`/`.odt`/`.ods`/`.odp` remain supported. |

## v0.10.0 port status

Landed in 0.10.0 (pure Blood, VM-tested):

- **Slides canvas painting:** pictures decode to RGBA through the pure-Blood `image` package (PNG, JPEG, GIF, WebP, BMP, QOI, PPM) and paint on the slide canvas and in Present mode as uploaded textures (`src/slide_pics.blood`), center-cropped for `fill`/`crop`; table shapes paint as a bordered grid with a bold header row and cell text; the inspector edits table cells and the selected picture/table gets a selection ring.
- **Slides groups and crop:** group bounds, group scaling about the centre, group move, plus `a:srcRect` crop export for fill/crop pictures.
- **Calc:** data validation (list, whole, decimal, textLength) enforced in the formula bar, Subtotals, Consolidate, Flash Fill, row Group/Ungroup, What-If/Goal Seek; XLSX round-trip for `<dataValidations>` and row outline levels.
- **Writer:** columns, page border, line numbers, hyphenation, page color and VML watermark round-trip through DOCX.
- **Tests:** 100 VM tests (was 79).

### Still deferred or blocked after v0.10.0

| Feature | Status | Notes |
|---|---|---|
| Nested groups (group inside a group) | **DEFERRED** | `Shape.group` is a single flat id. True nesting needs a group tree (`groups: Vec<GroupLink>`) in `Slide`, recursive hit-testing and recursive `p:grpSp` export; single-level groups scale, move and export today. |
| GPU texture upload for pictures | **DONE** | The app runs its own `ui.app.Runner` loop, and `Runner.with_window` reaches `ui.Window.upload_image` |
| On-canvas handles / drag-move / drag-resize / drag-rotate | **BLOCKED** | `ui.Box` is flex-only with no absolute positioning or pointer-coordinate events; geometry edits go through the inspector and model. |
| Excel PivotTable cache, slicers, timeline | **BLOCKED** | Native pivot summary sheets only; Excel pivot cache XML is not written. |
| Legacy `.doc` / `.xls` / `.ppt` import | **BLOCKED** | CFB/OLE + BIFF/MS-DOC decoders are research-scale; `.docx`/`.xlsx`/`.pptx`/`.odt`/`.ods`/`.odp` remain supported. |
| Presenter View, narration/rehearse recording, freehand ink | **BLOCKED** | No second present window surface, audio capture or pointer-path events in `ui`. |
| Spelling / thesaurus / translate, OMML equations, SmartArt auto-layout | **BLOCKED** | No local dictionary/translation data or layout engine. |

## v0.11.0 port status

Landed in 0.11.0:

- **Local native build restored under Blood 0.0.28:** `build-support/win/include/d3d12.h` now re-declares the descriptor-heap vtable with the out-pointer ABI that Blood 0.0.28 and D3D12Core use, so `python scripts/windows_toolchain.py build` produces a TLS-verified `blood-office.exe` on this machine (the generated binary reports 0.11.0 and passes `validate_samples` 40/40).
- **Slides nested groups:** a `GroupNode` tree on `Slide`, nested group/ungroup, subtree bounds/scale/move and recursive `p:grpSp` export + import; inspector shows the group path.
- **Canvas verification:** `--demo-slides` loads a showcase deck with a picture and table; the offscreen Present render paints the picture (fill crop) and the bordered table with its bold header.
- **Tests:** 102 VM tests.

### Still deferred or blocked after v0.11.0

| Feature | Status | Notes |
|---|---|---|
| GPU texture upload for pictures | **DONE** | The app runs its own `ui.app.Runner` loop, and `Runner.with_window` reaches `ui.Window.upload_image` |
| On-canvas handles / drag-move / drag-resize / drag-rotate | **BLOCKED** | `ui.Box` is flex-only with no absolute positioning or pointer-coordinate events; geometry edits go through the inspector and model. |
| Excel PivotTable cache, slicers, timeline | **BLOCKED** | Native pivot summary sheets only. |
| Legacy `.doc` / `.xls` / `.ppt` import | **BLOCKED** | CFB/OLE + BIFF/MS-DOC decoders are research-scale. |
| Presenter View | **DONE** | `src/presenter.blood`; `ui.app.Runner` opens the audience window as a second window. |
| Narration/rehearse recording, freehand ink | **BLOCKED** | No audio capture or pointer-path events in `ui`. |
| Spelling / thesaurus / translate, OMML equations, SmartArt auto-layout | **BLOCKED** | No local dictionary/translation data or layout engine. |

## 0.13.0 parity batch — design notes

- **PPTX charts (shipped):** chart shapes keep the chart part XML verbatim (`Shape.chart_xml`), so a deck round-trip keeps series, caches and styling exactly as PowerPoint wrote them. The chart is not rendered on the slide canvas; it is preserved, re-anchored and re-labelled by kind/title.
- **XLSX charts (shipped):** `import_xlsx` reads `xl/drawings`, resolves chart relationships and rebuilds `Chart { kind, title, range }` from the value/category formulas. A `bar` chart exported by Blood Office is written with `barDir="col"`, so it returns as `column`.
- **PDF images and hyperlinks — BLOCKED:** the Writer model (`WPara`) has no image or hyperlink field, so there is nothing to place into a PDF XObject or link annotation. Adding them means extending the DOCX import/export and the Writer model first; the PDF writer already wraps table cells and writes an outline of Title/Heading 1/Heading 2 paragraphs.
- **PDF font embedding — BLOCKED in pure Blood for this batch:** the writer uses the 14 PDF base fonts (Helvetica, Helvetica-Bold, Helvetica-Oblique, Courier) with WinAnsi encoding. Embedding a subset needs a TrueType parser and a CID/Widths table; out of scope here.
- **Excel PivotTable cache — BLOCKED (unchanged):** the native pivot summary sheet is exported as a plain sheet; `pivotCacheDefinition`/`pivotCacheRecords` parts are not written.
- **macOS — pending:** branch `macos-local` (rebuilt on 0.0.28) carries `scripts/build-macos.sh` and `.github/workflows/macos.yml`; the hosted macOS runner has not scheduled, so no macOS asset is published.

## 0.14.0 — Linux support

- **Linux x86-64 is shipped (contributed by @tryingtoaec):** the Linux workflow builds an AppImage and a `.tar.gz` from Ubuntu 22.04; file dialogs and links go through `xdg-desktop-portal` (`src/linux_portal.blood`, `build-support/linux/portal.c`); the help/full-screen symbols render correctly and the agent skill finds the home folder. Requirements: glibc 2.34+, a Vulkan driver and a running portal service for dialogs.
- **macOS arm64 — still pending:** branch `macos-local`, no verified Apple Silicon/CI run, no macOS asset in this release.

## 0.15.0 — macOS support

- **macOS arm64:** `scripts/build_macos_app.py` builds `Blood Office.app` and `blood-office-macos-arm64.zip`; `scripts/smoke-macos.sh` tests the archive. This replaces the `macos-local` branch.
- **macOS x86-64 (after 0.16.0):** Blood has no compiler for Intel Macs, so `.github/workflows/macos-intel.yml` lets Blood emit LLVM IR on Linux and builds and tests `blood-office-macos-x86_64.zip` from it on an Intel Mac.
- **Opening documents from Finder — BLOCKED:** Blood's `ui` shell does not pass on macOS open-file events, so the app declares no document types.
- **Notarisation — not done:** it needs an Apple Developer ID. The app is signed ad hoc.

## 0.16.0 — native document reader

- **Done:** `src/docreader.blood` reads born-digital PDFs (`pdf` package text extraction, per-page form-feed split, `needs_ocr` when a page carries no text), DOCX (Writer importer), XLSX (markdown table per sheet), PPTX (per-slide headings, body, shape tables, notes), HTML (Writer HTML importer after removing script, style, nav, header and footer blocks) and plain text. Wired into `blood-office read <file> [--json]`, `--convert` to `.md`/`.txt`/`.json` for PDF, XLSX and PPTX input, and `search` (PDF and HTML text extraction).
- **PDF layout (columns, headings by font size, table reconstruction) — BLOCKED:** the bundled `pdf` package returns bounded raw text; it does not expose font sizes, coordinates or drawing operators, so column order and heading levels cannot be derived without a second parser. Not faked.
- **EPUB — BLOCKED:** needs an `application/oebps-package+xml` reader plus an XHTML-to-Writer path; not implemented in this pass.
- **Heading-aware chunking for search/export — future:** the reader returns one markdown string; a chunker can split on `#`/`##` headings in a later pass.
- **Scanned PDFs:** flagged as `needs_ocr`, never OCR'd locally (no OCR engine in a native Blood build).
