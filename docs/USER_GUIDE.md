# User Guide

This guide covers everyday use of Blood Office: the three studios, keyboard shortcuts, the command-line interface, and supported file formats. For format-by-format details and limitations, see [COMPATIBILITY.md](COMPATIBILITY.md).

---

## 1. Getting started

### Launch

| Action | Command |
|---|---|
| Start in Writer (default) | `blood-office` |
| Open a document | `blood-office report.docx`; the studio follows the extension |
| Start on a specific studio | `blood-office --tab calc` or `blood-office --tab slides` |
| Start directly in slide show mode | `blood-office slides --present` |
| Show version | `blood-office --version` |
| Show help | `blood-office --help` |

On Windows, download `blood-office-windows-x86_64.zip` from the [latest release](https://github.com/saboorsarem/Blood-Office/releases/latest), extract it, and run `blood-office.exe`. Windows 10/11 x86-64 with Direct3D 12 is required; the built-in WARP software adapter is used automatically when no hardware GPU is available.

### Window layout

```text
+-----------------------------------------------------------------------+
| [logo] Writer | Calc | Slides | document      ↶ ↷ Light ⓘ  maximize ✕ |
+-----------------------------------------------------------------------+
| Toolbar: Open, Save, everyday actions                   Panel  More   |
+-----------------------------------------------------------------------+
| Studio workspace (Writer page / Calc grid / Slides rail + canvas)     |
+-----------------------------------------------------------------------+
| ● status message   file   page or selection totals   − zoom +         |
+-----------------------------------------------------------------------+
```

- **The toolbar** holds the everyday actions of the active studio. **More** opens the tabbed menus (File, Home, Insert, …) with every other command; **Less** closes them again.
- **Panel** (Writer and Slides) opens the side panel. It is closed at start.
- **Writer**, **Calc**, and **Slides** are always open at the same time. Switching tabs never discards unsaved work in the other studios.
- **↶ Undo / ↷ Redo** in the top chrome undo or redo the last change in the active studio.
- **New** opens a dialog to start a blank document or load a rich starter template for the active studio.
- **Open…** opens a native file dialog filtered to the formats the active studio can read: Writer `docx`, `md`, `txt`, `bdoc`; Calc `xlsx`, `csv`, `tsv`, `bsheet`; Slides `pptx`, `bslides`.
- **Save** writes to the current path, or prompts with **Save As…** if the document has not been saved yet. **Save As…** accepts any writable format for the active studio.
- **Export** opens a save dialog pre-filtered to secondary formats: Writer `pdf`, `md`, `docx`; Calc `csv`, `xlsx`; Slides `pptx`, `bslides`.
- The brand badge (or **About**) opens version information and shortcut reminders.

---

## 2. Writer

Writer is a focused word processor built around paragraph styles and a live A4 page canvas.

### Editing

- Click anywhere on the page and type. `Enter` starts a paragraph, `Shift+Enter` a line; `Backspace` and `Delete` join paragraphs.
- Select with the mouse, `Shift` and the arrows, a double click (word) or a triple click (paragraph). A selection can run over many paragraphs.
- `Ctrl+C`, `Ctrl+X` and `Ctrl+V` keep the format inside Writer and use plain text with other programs.
- `Tab` and `Shift+Tab` indent a list or a selection.
- The page shows the real size, margins, orientation, columns, header, footer and watermark, and the text flows over as many pages as it needs. Line breaks can differ a little from Word, because fonts differ between systems.
- Open **More → View → Outline** to show the **DOCUMENT OUTLINE** rail and jump between headings and paragraphs.
- The side panel (**Panel**) has the structure controls:
  - **↑ Up / ↓ Down** reorder the selected paragraph.
  - **+ Below** inserts a new paragraph after the selection.
  - **Delete** removes the selected paragraph.

### Formatting

- **Styles:** Normal, Title, Subtitle, H1 (Heading 1), H2 (Heading 2), H3 (Heading 3), Quote, Code. Toolbar buttons highlight to reflect the selected paragraph's current style, emphasis, list type, and alignment.
- Bold, color, size, font and the like apply to the selection. With no selection they apply to the word under the cursor, or to what is typed next. Styles, lists, alignment and indents apply to whole paragraphs.
- **Emphasis:** `B` bold (`Ctrl+B`), `I` italic (`Ctrl+I`), `U` underline (`Ctrl+U`).
- **Size:** `A-` and `A+` step the font size down or up.
- **Color:** five swatches in **More → Home** and six in the side panel apply text colors.
- **Lists:** `• List` and `1. List` toggle bulleted and numbered paragraphs. Numbering continues automatically across consecutive list paragraphs.
- **Alignment:** Left, Center, Right, Justify.

### Find and replace

Enter a search term under **Find & Replace** in the side panel. A live counter shows how many paragraphs match the current query.

- **Find Next** selects the next match after the cursor, wrapping around to the first match, and reports the match position in the status bar.
- **Replace** replaces the next match from the current selection and reports how many paragraphs still match.
- **All** replaces every occurrence in the document as a single undoable edit and reports how many occurrences were replaced.

### Statistics

The status bar shows the page and word count. The side panel also shows the character and paragraph counts.

### Saving and exporting

| Format | Open | Save As | Export dialog | Notes |
|---|---|---|---|---|
| `.docx` | Yes | Yes | Yes | WordprocessingML with styles, numbering, alignment, run properties |
| `.pdf` | — | — | Yes (default) | PDF 1.4, A4 pages, Helvetica/Courier fonts, page numbers |
| `.md` | Yes | Yes | Yes | Markdown with headings, quotes, code fences, and list markers |
| `.txt` | Yes | Yes | — | Plain text (read as Markdown-style plain text on import) |
| `.bdoc` | Yes | Yes | — | Native JSON format, lossless |

The CLI `--convert` command can additionally write `.pdf` and convert any of these formats into another.

---

## 3. Calc

Calc is a multi-sheet spreadsheet with a formula bar, formatted cells, and a pure-Blood calculation engine.

### Navigating and editing

- Click a cell to select it, or drag to select a block. `Shift` with a click or an arrow key extends the selection. Row and column headers select whole rows and columns, the corner or `Ctrl+A` selects the sheet. The name box shows the selection; type a reference or a range there and press `Enter` to go to it.
- Type to replace the selected cell. A double click or `F2` edits what it has, and the formula bar does the same.
- `Enter` and `Tab` keep what was typed and move down or right, with `Shift` up or left. A click on another cell keeps it too. `Escape` drops it.
- `Delete` clears the selected cells and leaves their format.
- Drag the square at the corner of the selection to fill down or right. Two or more numbers continue their series; one number, text and formulas repeat, and formulas move their references.
- Drag the right edge of a column header to resize it; a double click there fits it to its text.
- `Ctrl+C`, `Ctrl+X` and `Ctrl+V` copy, cut and paste blocks, also to and from Excel and LibreOffice. Inside Blood Office a paste keeps formulas and formats, and moves the references of a copied formula unless they have `$`. One copied cell fills the whole selection. A dashed line marks the copied cells until `Escape` or a change; after `Ctrl+X` the cells move when they are pasted.
- While a formula waits for a value, a click on a cell writes its reference, and a drag writes a range.
- The right button opens a menu to cut, copy, paste, and insert or delete rows and columns.
- Long text runs over the empty cells to its right. A number that does not fit shows `###`.
- `Ctrl` with an arrow key goes to the edge of the data. `Home` goes to column A, and `Ctrl+Home` to A1.
- **PageUp / PageDown** jump the selection by pages.
- The grid fills the window. The mouse wheel scrolls it, sideways with `Shift`, and the arrow keys scroll it as the selection moves. **Freeze Panes** keeps the rows above the selected cell in sight, up to 12. Long cell text is truncated at 28 characters in the grid; the full value is always visible in the formula bar.

### Formatting

Every button acts on all the selected cells.

- **B** toggles bold.
- Number formats: **General**, **Currency $** (`$#,##0.00`), **Percent %** (`0.00%`), **0.00** (two decimals), **Integer** (`0`). Format and alignment buttons highlight to reflect the selected cell.
- Alignment: **Left**, **Center**, **Right**.
- Five fill colors: cream, rose, mint, sky, lavender; the **□** button clears the fill.

### Rows, sorting, and AutoSum

- **+ Row** inserts as many rows as are selected above them; **- Row** deletes the selected rows. **+ Col** and **- Col** do the same with columns. Formulas in every sheet, charts, rules and validations follow the cells; a reference to a deleted cell becomes `#REF!`.
- **A→Z** and **Z→A** sort the data rows (row 2 onward, keeping row 1 as a header) by the selected column, or only the selected rows when there are several, comparing numbers numerically and text lexicographically.
- **Σ AutoSum** writes a `=SUM(...)` formula into the selected cell that totals up to eight numeric cells above it in the same column. With a block selected, it writes one total per column below it.
- The status bar shows the sum, average and count of the selected cells, or of the sheet when only one is selected.
- A new chart takes the selected block.

### Sheets

- Sheet tabs appear below the grid. Click a tab to switch sheets; **+** adds a sheet.
- **Rename Sheet** opens a dialog for the active sheet.
- **Del Sheet** removes the active sheet (a workbook always keeps at least one sheet).

### Formula language

Formulas start with `=`. Supported syntax:

| Category | Syntax | Examples |
|---|---|---|
| Cell references | `A1`, `$B$2` (absolute markers accepted) | `=A1+B1` |
| Ranges | `A1:B10` | `=SUM(B2:C2)` |
| Arithmetic | `+ - * /`, unary minus, postfix `%` | `=B2*(1+10%)` |
| Comparisons | `= <> < > <= >=` | `=IF(D5>5000,"High","Low")` |
| Text concatenation | `&` | `=A1&" - "&B1` |
| Strings | Double-quoted literals with `""` escapes | `="Total: "&D5` |

Supported functions:

| Group | Functions |
|---|---|
| Aggregation | `SUM`, `AVERAGE` / `AVG`, `MIN`, `MAX`, `COUNT`, `COUNTA` |
| Logic | `IF`, `IFERROR`, `AND`, `OR`, `NOT` |
| Math | `ABS`, `SQRT`, `POWER`, `MOD`, `ROUND`, `INT` |
| Text | `LEN`, `UPPER`, `LOWER`, `TRIM`, `CONCAT` / `CONCATENATE`, `LEFT`, `RIGHT`, `MID`, `FIND`, `SEARCH`, `SUBSTITUTE`, `VALUE` |
| Inspection | `ISNUMBER`, `ISTEXT` |

Function notes:

- `IFERROR(value, fallback)` returns `fallback` when `value` evaluates to an error value, otherwise `value`.
- `MID(text, start, count)` returns `count` characters starting at the 1-based position `start`; out-of-range arguments return an empty string.
- `FIND(needle, haystack [, start])` and `SEARCH(needle, haystack [, start])` return the 1-based position of the first occurrence at or after `start` (default 1), or `#VALUE!` when the needle is not found. Both are currently case-sensitive.
- `SUBSTITUTE(text, old, new)` replaces every occurrence of `old` with `new`.
- `VALUE(text)` parses trimmed numeric text into a number and returns `#VALUE!` when the text is not numeric.

Error values:

| Error | Meaning |
|---|---|
| `#DIV/0!` | Division by zero, or `AVERAGE` over no numeric values (`MIN`/`MAX` return `0`) |
| `#NAME?` | Unknown function or unparseable name |
| `#REF!` | Reference to a missing sheet or cell outside the model |
| `#NUM!` | Invalid numeric result (for example `SQRT(-1)`) or range too large |
| `#VALUE!` | Wrong argument type or count, unmatched `FIND`/`SEARCH`, or non-numeric `VALUE` input |
| `#CYCLE!` | Circular reference (evaluation depth exceeds 48) |

`IF` evaluates only the selected branch, so an error in the untaken branch does not propagate.

### Saving and exporting

| Format | Open | Save As | Export dialog | Notes |
|---|---|---|---|---|
| `.xlsx` | Yes | Yes | Yes | Multi-sheet workbook, shared strings, styles, formulas with cached values |
| `.csv` | Yes | Yes | Yes (default) | Active sheet's evaluated values, RFC 4180 quoting |
| `.tsv` | Yes | Yes | — | Tab-delimited equivalent |
| `.bsheet` | Yes | Yes | — | Native JSON format, lossless |

---

## 4. Slides

Slides is a widescreen presentation editor with a thumbnail rail, inline canvas editing, speaker notes, and a distraction-free Present mode.

### Building a deck

- The left rail lists all slides with their slide number, accent color, accent bar preview, and bullet-line preview. Click a thumbnail to select a slide.
- **+ Insert:** adds a slide after the current one using one of six layouts: **Title+Body**, **Title Slide**, **Two Col**, **Section**, **Quote**, **Blank**. **Add at End** appends a Title + Content slide.
- **Duplicate** copies the current slide; **Delete** removes it.
- **◀ Move / Move ▶** reorder the current slide.
- **▶ Present** starts slide show mode from the current slide.

### Editing a slide

- The 16:9 canvas shows the slide as it will present. Edit the title, subtitle, body bullets, right-column text, or quote directly on the canvas. Two-column slides are edited as two side-by-side columns.
- Pictures and tables are moved by dragging and resized by the lower right corner; a picture keeps its proportions unless `Shift` is held. The arrows nudge the selected one, `Delete` removes it and `Escape` deselects it.
- For bullet layouts, **+ Add Bullet** appends a bullet line to the body placeholder, and each bullet row has a delete button.
- The **Speaker Notes** field under the slide stores presenter notes for the selected slide.
- **Design & Theme** applies one of five presets to the current slide: Paper Crimson, Ocean Blue, Forest Green, Dark Slate, Solid Crimson.
- **Current Slide Layout** switches the selected slide between the six layouts: Title + Content, Title Slide, Two Column, Section, Quote, Blank.

### Present mode

Present mode hides the editor chrome and shows the current slide with a minimal control bar (**◀ Previous**, slide position, **Next ▶**, **Exit (Esc)**).

| Key | Action |
|---|---|
| `→`, `Space`, `Enter`, `PageDown` | Next slide |
| `←`, `PageUp` | Previous slide |
| `Esc` | Exit Present mode |

### Presenter View

**Presenter View**, next to **▶ Present**, starts the show from the current slide in two windows:

- The editor window shows the current slide, the next slide, the speaker notes, and a clock with **Pause** and **Reset**.
- The show window shows only the slides, for the audience.

On Windows with two screens, the show window opens full screen on the screen the editor is not on. Otherwise, move the show window to the screen you want and press `F11` in it for full screen. The Present mode keys work in both windows, and closing the show window ends the show.

### Saving and exporting

| Format | Open | Save As | Export dialog | Notes |
|---|---|---|---|---|
| `.pptx` | Yes | Yes | Yes (default) | Slide master, layout, theme, DrawingML text shapes, 16:9 size |
| `.bslides` | Yes | Yes | Yes | Native JSON format, lossless |

---

## 5. Keyboard shortcuts

On macOS, use `Cmd` instead of `Ctrl`.

| Shortcut | Scope | Action |
|---|---|---|
| `Ctrl+S` | All studios | Save the active document |
| `Ctrl+Shift+S` | All studios | Save As |
| `Ctrl+O` | All studios | Open a document |
| `Ctrl+N` | All studios | Open the New Document dialog |
| `Ctrl+Z` | All studios | Undo the last change in the active studio (also the **↶ Undo** chrome button) |
| `Ctrl+Y` or `Ctrl+Shift+Z` | All studios | Redo the last undone change in the active studio (also the **↷ Redo** chrome button) |
| `Esc` | All studios | Close an open modal; in Calc, revert the formula bar |
| `Enter` | Rename Sheet dialog | Confirm the sheet rename |
| Arrow keys | Calc | Move the selected cell; with `Shift` extend the selection, with `Ctrl` go to the edge of the data |
| `Enter` / `Tab` | Calc | Keep what was typed and move down / right; with `Shift` up / left |
| `Ctrl+W` | All | Close; asks first when something is not saved |
| `F2` | Calc | Edit the selected cell |
| `Ctrl+B` | Calc | Bold |
| `Delete` | Calc | Clear the selected cells |
| `Ctrl+A` | Calc | Select the whole sheet |
| `Ctrl+C` / `Ctrl+X` / `Ctrl+V` | Calc | Copy, cut and paste the selected cells |
| `Home` / `Ctrl+Home` | Calc | Go to column A / to A1 |
| `PageUp` / `PageDown` | Calc | Move the selection by one page |
| `→` / `←` / `PageDown` / `PageUp` | Present mode | Navigate slides |
| `Enter` / `Space` | Present mode | Next slide |
| `Esc` | Present mode | Exit to the editor |

Undo history is maintained separately for Writer, Calc, and Slides, so undoing an edit in one studio never affects the others.

---

## 6. Command-line interface

```text
blood-office                           Launch the GUI (Writer)
blood-office <file>                    Open a document in the GUI
blood-office --tab writer|calc|slides  Launch the GUI on a specific studio
blood-office slides --present          Launch directly into slide show mode
blood-office --convert <in> <out>      Convert a document (format chosen by extension)
blood-office --write-samples <dir>     Write sample files in every supported format
blood-office --version                 Print version information
blood-office --help                    Show help
```

### Conversion matrix

The input extension selects the document engine; the output extension selects the encoder. Any supported input can be converted to any supported output for that engine.

| Studio | Inputs | Outputs |
|---|---|---|
| Writer | `.docx`, `.md`, `.markdown`, `.txt`, `.bdoc` | `.docx`, `.pdf`, `.md`, `.txt`, `.bdoc` |
| Calc | `.xlsx`, `.csv`, `.tsv`, `.bsheet` | `.xlsx`, `.csv`, `.tsv`, `.bsheet` |
| Slides | `.pptx`, `.bslides` | `.pptx`, `.bslides` |

Examples:

```sh
# Generate one sample file in every supported format
blood-office --write-samples out

# Writer: Markdown to DOCX and PDF
blood-office --convert notes.md notes.docx
blood-office --convert notes.md notes.pdf

# Calc: Excel to CSV, then CSV to native JSON
blood-office --convert budget.xlsx budget.csv
blood-office --convert budget.csv budget.bsheet

# Slides: PPTX to native format and back
blood-office --convert pitch.pptx pitch.bslides
blood-office --convert pitch.bslides pitch-roundtrip.pptx
```

Exit codes: `0` success, `1` conversion or I/O failure, `2` invalid command-line usage. Errors are printed to standard output, for example `Conversion failed: missing.docx -> out.pdf`.

---

## 7. Troubleshooting

| Symptom | Resolution |
|---|---|
| Window fails to open or shows a GPU error | Update the graphics driver, or let Windows fall back to the built-in WARP adapter. Remote desktop sessions can use WARP. |
| **Open…** shows no files | The dialog filters by the active studio: Writer `docx`/`md`/`txt`/`bdoc`, Calc `xlsx`/`csv`/`tsv`/`bsheet`, Slides `pptx`/`bslides`. Switch to the matching studio. |
| A formula shows `#NAME?` | Check the function spelling and that the formula starts with `=`. |
| A formula shows `#CYCLE!` | A cell refers to itself directly or through a chain of references. |
| A conversion fails silently in a script | Check the exit code (`1` for conversion failure, `2` for usage errors) and confirm both paths are writable. |
| File dialogs do not appear on Linux | Install `xdg-desktop-portal` and the backend of your desktop, for example `xdg-desktop-portal-gtk` or `xdg-desktop-portal-kde`. |
