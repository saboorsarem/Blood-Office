# Compatibility Matrix

This document records exactly what Blood Office reads, writes, and preserves for each supported format. It reflects version 0.2.0 and is updated whenever a codec changes.

Legend: **Yes** = fully supported · **Partial** = supported with documented limits · **No** = not supported (ignored on import, omitted on export).

---

## 1. Format overview

| Format | Studio | Import | Export | Lossless roundtrip | Validated by |
|---|---|---|---|---|---|
| `.docx` (WordprocessingML) | Writer | Yes | Yes | Model-level | `python-docx`, Blood `zip` + `xml` tests |
| `.pdf` (PDF 1.4) | Writer | No | Yes | n/a | `pypdf`, Blood `pdf` package |
| `.md` | Writer | Yes | Yes | Partial (see below) | VM tests |
| `.txt` | Writer | Yes | Yes | Partial | VM tests |
| `.bdoc` | Writer | Yes | Yes | Yes | VM tests |
| `.xlsx` (SpreadsheetML) | Calc | Yes | Yes | Model-level | `openpyxl`, VM tests |
| `.csv` | Calc | Yes | Yes | Active sheet only | Python `csv`, VM tests |
| `.tsv` | Calc | Yes | Yes | Active sheet only | VM tests |
| `.bsheet` | Calc | Yes | Yes | Yes | VM tests |
| `.pptx` (PresentationML) | Slides | Yes | Yes | Model-level | `python-pptx`, VM tests |
| `.bslides` | Slides | Yes | Yes | Yes | VM tests |
| `.doc`, `.xls`, `.ppt` (legacy binary) | — | No | No | — | — |
| Encrypted / password-protected OOXML | — | No | No | — | — |

"Model-level roundtrip" means every property the Blood Office document model stores survives export followed by import. Properties the model does not represent (see the per-studio tables) are not preserved.

**Byte-preserving DOCX re-save (v0.5.0+):** when a `.docx` is opened, `WriterDoc` retains the source package (`src_zip`, `src_prefix`, `src_suffix`) and each paragraph retains its source XML block (`orig_xml`) plus a fingerprint of the modelled fields (`orig_key`). Re-saving copies every untouched package part with its original compressed bytes and reuses the original `word/document.xml` block for paragraphs whose fingerprint still matches; only edited or inserted paragraphs are regenerated. Unmodelled body-level elements outside the block spans (for example bookmarks between paragraphs) are preserved only while the surrounding block is unchanged.

---

## 2. Writer

### 2.1 Features

| Feature | Import `.docx` | Export `.docx` | Export `.pdf` | Notes |
|---|---|---|---|---|
| Paragraph text, line breaks | Yes | Yes | Yes | `<w:br/>`, `<w:cr/>` and multiline text are preserved |
| Page breaks | Yes | Yes | Yes | `<w:br w:type="page"/>` maps to U+000C and `w:pageBreakBefore` round-trips; PDF starts a new page, while column breaks stay line breaks and form feeds become line breaks in text exports |
| Non-breaking and soft hyphens | Yes | Yes | Yes | `<w:noBreakHyphen/>` maps to U+2011 and `<w:softHyphen/>` to U+00AD; PDF draws U+2011 as `-` and breaks at U+00AD with a trailing `-` |
| Paragraph styles | Partial | Yes | Yes | Normal, Title, Subtitle, Heading 1–3, Quote, Code; unknown style names map to Normal |
| Bold / italic / underline | Yes | Yes | Yes | Per word, with size, color, font, highlight, strike and super/subscript; PDF draws underlines under underlined runs and leaves list markers unlined |
| Strikethrough, subscript/superscript, highlight | Yes | Yes | No | `w:strike`, `w:vertAlign`, `w:shd` fill; PDF renderer approximates sub/sup by a smaller size |
| Hidden text | Yes | Yes | Omitted | `w:vanish` stays in the model and saved DOCX; PDF leaves it out, and wholly hidden paragraphs take no space or list number; hidden text in table cells still prints |
| Font family | Yes | Yes | No | `w:rFonts` ascii/hAnsi; PDF uses the built-in Helvetica/Courier faces |
| Symbols (`w:sym`) | Partial | No | Partial | Wingdings and Symbol glyphs map to Unicode on import (unknown symbol-font glyphs become U+FFFD); PDF draws common checks, crosses, boxes, squares and arrows with ZapfDingbats |
| Indents and line spacing | Yes | Yes | No | `w:ind` left/right/firstLine in twips and `w:spacing` line (240 = single) in twips |
| Font size | Yes | Yes | Yes | Stored in points |
| Text color | Yes | Yes | Yes | Hex RGB; PDF writes exact RGB values via the `rg` operator |
| Alignment | Yes | Yes | Yes | Left, center, right, justify; PDF centers and right-aligns using measured Helvetica widths (styled runs and list markers included) |
| Bullet and numbered lists | Yes | Yes | Partial | PDF renders list markers as text; OOXML uses `numbering.xml` (`numId` 1 = bullet, 2 = decimal) |
| Document title / author | Yes | Yes | No | Written to `docProps/core.xml`; PDF output carries no document-info dictionary |
| Tables | Partial | Yes | Yes | Rows, columns, header and cell bold/alignment export as real `<w:tbl>`; imported tables keep cell text, paragraph line breaks, and bold/alignment (inline formatting inside cells is flattened) |
| Text boxes | Partial | No | No | Text inside `w:txbxContent`, including paragraphs and nested tables, is kept inline in the containing paragraph or table cell; box geometry is dropped |
| Images, shapes, charts | No | No | No | — |
| Headers and footers | Yes | Yes | No | `header1.xml` / `footer1.xml` parts with `w:headerReference` / `w:footerReference` |
| Footnotes, fields | No | No | No | — |
| Tracked changes | Yes | Yes | Yes | `w:ins` / `w:del` and `w:moveFrom` / `w:moveTo` are tracked per run (`WFmt.rev`) and map to `WPara.rev` when a whole paragraph shares one revision; edited paragraphs export each run inside its revision mark, and PDF prints insertions underlined and deletions struck through in revision blue, moves in green with double lines; accept/reject settles every tracked run; tracked text in table cells is not marked |
| Comments | No | No | No | — |
| Hyperlinks | Partial | No | No | Link text is preserved; the link target is dropped |
| Embedded fonts | No | No | No | PDF uses the standard Type1 fonts Helvetica, Helvetica-Bold, Helvetica-Oblique, Courier, and ZapfDingbats |
| Page size and margins | Yes | Yes | A4 | `orientation` (portrait/landscape) and `margin_*` in twips round-trip via `w:pgSz` / `w:pgMar`; PDF stays A4 |

### 2.2 Markdown mapping

| Markdown construct | Import | Export |
|---|---|---|
| `#` Title, `##` Heading 1, `###` Heading 2, `####` Heading 3 | Yes | Yes (the same mapping in reverse) |
| Deeper `#####` / `######` headings | Treated as body paragraphs | n/a |
| `>` blockquote | Yes | Yes (Quote style) |
| Fenced code blocks (```` ``` ````) | Yes | Yes (Code style) |
| `- ` / `* ` bullets, `1. ` numbered items | Yes | Yes |
| Inline emphasis (`**bold**`, `*italic*`) | Markers stripped; paragraph stays plain | Yes, on non-heading paragraphs with the Bold/Italic flags |
| Inline code, links, images | Markers stripped; link text is kept, targets and images are dropped | No |
| Pipe tables | Yes; cell text is kept as written, and a backslash-escaped pipe is read as a literal pipe | Yes; literal pipes in cells are backslash-escaped, line breaks become spaces |

### 2.3 PDF output details

- PDF version 1.4, single content stream per page, classic cross-reference table, `%%EOF` trailer.
- Word-wrapped paragraphs using per-font character-width estimates; pagination on A4, including table rows that continue or split across pages.
- Page numbers rendered in the bottom margin.
- Text is extractable and searchable (standard WinAnsi encoding, plus ZapfDingbats for supported symbol glyphs; no outlines).

---

## 3. Calc

### 3.1 Workbook and cell features

| Feature | Import `.xlsx` | Export `.xlsx` | Notes |
|---|---|---|---|
| Multiple sheets | Yes | Yes | Sheet names, order, and active sheet index |
| Shared strings | Yes | Yes | Exporter interns text cells into `xl/sharedStrings.xml` |
| Formulas | Yes | Yes | Raw formula text is kept in the model; `<f>` plus cached `<v>` on export |
| Cached formula values | Ignored on import (recomputed) | Yes | Lets non-recalculating viewers show results |
| Bold | Yes | Yes | Font table deduplicated |
| Cell fill color | No | Yes | Exported as solid RGB `patternFill`; fills are not read back on import |
| Horizontal alignment | Yes | Yes | Left, center, right |
| Number formats | Yes | Yes | General, `$#,##0.00`, `0.00%`, `0.00`, `0`, plus custom `numFmt` entries preserved on import |
| Merged cells | No | No | — |
| Column widths / row heights | No | No | Fixed on screen; default on export |
| Cell borders | No | No | — |
| Charts | No | Yes | Native charts export as `xl/charts/chartN.xml` + drawing parts (bar, line, pie over a cell range); charts are not read back from `.xlsx` |
| Images, pivot tables | No | No | — |
| Defined names, macros, data validation | No | No | Macros are never executed |
| Cross-sheet references (`Sheet2!A1`) | No | No | Evaluates as `#REF!`/`#NAME?`; see limitations |
| Freeze panes, filters | No | No | — |

### 3.2 Formula functions

| Function | Status | Notes |
|---|---|---|
| `SUM`, `AVERAGE`, `AVG`, `MIN`, `MAX`, `COUNT`, `COUNTA` | Supported | Accept scalars and ranges; text cells are ignored in numeric aggregates |
| `IF` | Supported | Lazy: only the selected branch is evaluated |
| `IFERROR` | Supported | Returns the second argument when the first evaluates to any error value |
| `AND`, `OR`, `NOT` | Supported | Truthiness follows spreadsheet conventions |
| `ABS`, `SQRT`, `POWER`, `MOD`, `ROUND`, `INT` | Supported | `SQRT` of a negative number yields `#NUM!` |
| `LEN`, `UPPER`, `LOWER`, `TRIM`, `LEFT`, `RIGHT` | Supported | String arguments are coerced to text |
| `MID` | Supported | 1-based start position, character count; invalid ranges return an empty string |
| `FIND`, `SEARCH` | Supported | 1-based position with optional start argument; unmatched searches yield `#VALUE!`. Both are case-sensitive in 0.2.0 |
| `SUBSTITUTE` | Supported | Replaces every occurrence of the search text |
| `VALUE` | Supported | Parses numeric text; non-numeric input yields `#VALUE!` |
| `CONCAT`, `CONCATENATE` | Supported | Variadic |
| `ISNUMBER`, `ISTEXT` | Supported | Inspect the evaluated scalar kind |
| Anything else | `#NAME?` | Unknown function names are reported as errors |

Operators: `+ - * /`, unary `-`, postfix `%`, comparisons `= <> < > <= >=`, text concatenation `&`. Cell references accept optional `$` markers (`$A$1`). Circular references are detected at evaluation depth 48 and produce `#CYCLE!`. Range arguments are capped at 8192 cells (`#NUM!` beyond that).

### 3.3 Error values

| Error | Meaning |
|---|---|
| `#DIV/0!` | Division by zero; `AVERAGE` over no numeric inputs |
| `#NAME?` | Unknown function or name |
| `#REF!` | Invalid sheet or cell reference |
| `#NUM!` | Invalid numeric domain or oversized range |
| `#VALUE!` | Wrong argument type or count |
| `#CYCLE!` | Circular reference |

### 3.4 CSV and TSV

- RFC 4180 quoting: fields containing the delimiter, double quotes, `\r`, or `\n` are quoted; inner quotes are doubled.
- Multiline fields and UTF-8 BOM are handled on import.
- Calc preserves the row positions of values after blank lines, including in single-column sheets. Mail merge skips blank records.
- Import creates a workbook with a single sheet named after the file stem.
- Export writes the **active sheet's evaluated values** (not formulas).
- Delimiter is `,` for `.csv` and a tab for `.tsv`.

---

## 4. Slides

### 4.1 Features

| Feature | Import `.pptx` | Export `.pptx` | Notes |
|---|---|---|---|
| Slide order and count | Yes | Yes | Presentation part relationships define order |
| Slide size | No | Yes | Exports 16:9 (`12192000 × 6858000` EMU); import ignores the source size because the editor is fixed at 16:9 |
| Layouts | Partial | Yes | Six editor layouts map to DrawingML shape arrangements; exported files use one blank layout plus explicit shapes |
| Slide master, layout part, theme | Yes (parsed) | Yes | `BloodOffice` theme with full color, font, and format schemes |
| Title, subtitle, body bullets | Yes | Yes | Written as `p:sp` text shapes with placeholder types |
| Two-column content | Partial | Yes | Right column exported as a separate text shape; re-imported into the right-column field |
| Speaker notes | No | No | Notes stay in the editor and native `.bslides` files; notes slides are not written to `.pptx` |
| Solid background colors | Partial | Yes | Exported as slide background; imported from solid fill |
| Theme accent and text colors | Partial | Yes | Imported slides keep text; theme colors are approximated to RGB |
| Images, charts, SmartArt, media | No | No | — |
| Animations, transitions | No | No | — |
| Tables | No | No | — |
| Hyperlinks and actions | No | No | — |
| Fonts | Partial | Partial | Export uses Calibri / Calibri Light theme fonts; imported text keeps content, font face is not modelled |

### 4.2 Editor layouts

| Layout | Purpose |
|---|---|
| `title` | Title Slide: large centered title with subtitle |
| `title_content` | Title + Content: title and bullet body |
| `two_col` | Two Column: title, bullet body, and right column |
| `section` | Section divider: large centered title on an accent band |
| `quote` | Quote slide: centered italic statement and attribution |
| `blank` | Empty slide with background color only |

### 4.3 Theme presets

Paper Crimson, Ocean Blue, Forest Green, Dark Slate, and Solid Crimson are applied per slide in the editor. They set the slide background, accent, title, and body colors, and the chosen colors are written as explicit RGB values in `.pptx` exports.

---

## 5. Native JSON formats

| Format | Studio | Top-level keys | Characteristics |
|---|---|---|---|
| `.bdoc` | Writer | `title`, `author`, `paragraphs` | Complete `WriterDoc` model |
| `.bsheet` | Calc | `title`, `sheets`, `active` | Complete `CalcBook` model including raw formulas and cell properties |
| `.bslides` | Slides | `title`, `author`, `slides`, `active` | Complete `Deck` model including layouts, notes, and colors |

Native files are UTF-8 JSON, human-readable, and diff-friendly. They are the recommended format for lossless local storage and for fixtures in tests.

For text extraction, `--convert input output.json` writes the same document record as `read input --json`. The reader accepts PDF, DOCX, XLSX, PPTX, HTML (`.html`, `.htm`), Markdown (`.md`, `.markdown`), TXT, CSV and TSV. This record contains text and metadata. Use the native formats above to keep the editable document model.

---

## 6. Verification

Compatibility claims in this document are checked in two ways:

1. **VM tests** (`src/codecs_tests.blood`, `src/model_tests.blood`, `src/formula_tests.blood`) exercise encode/decode roundtrips, Markdown mapping, CSV quoting, JSON codecs, and PDF parsing through Blood's independent `pdf` package.
2. **Third-party validation** (`scripts/validate_samples.py`) opens generated and CLI-converted artifacts with `python-docx`, `openpyxl`, `python-pptx`, and `pypdf` and asserts structure, styles, formulas, cached values, slide geometry, and extracted text. It runs in CI on every push and pull request.

---

## 7. Known limitations summary

- **Writer:** tables, headers/footers, comments, and tracked changes round-trip; images, footnotes, equations, and content controls are not supported.
- **Calc:** cross-sheet formulas, conditional formatting, and chart export exist; merged cells, pivot tables, defined names, and macros are not supported; fixed column widths.
- **Slides:** text-centric slides with one exported master/layout; pictures and tables are drawn on the canvas, other free-form shapes are not; no media, animations, or speaker notes in `.pptx`.
- **Legacy and encrypted files:** binary `.doc`, `.xls`, `.ppt` and password-protected archives are refused cleanly.
- **Platform:** native file dialogs work on Windows, macOS, and Linux; Linux needs `xdg-desktop-portal` with a file chooser backend.
