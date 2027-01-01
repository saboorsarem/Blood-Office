# Blood Office: what is new

Written on 1 January 2027 from `main` at commit `d01c180`, plus the simpler interface on the `minimal-ui` branch.

**Status of the simpler interface:** released in **0.17.0** (2 January 2027).

**Featured on blood.so:** Blood Office is listed in the [blood.so](https://blood.so/) Featured section — *“Write a report, crunch numbers and build a slide deck in one desktop app.”*

## 1. The project in short

Blood Office is a desktop office suite written in the Blood programming language, with three studios:

| Studio | Like | Opens and saves |
|---|---|---|
| Writer | Word | `.docx`, `.md`, `.txt`, `.bdoc`; exports `.pdf` |
| Calc | Excel | `.xlsx`, `.csv`, `.tsv`, `.bsheet` |
| Slides | PowerPoint | `.pptx`, `.bslides` |

It also has a command line, an MCP server for AI tools, an agent skill, and builds for Windows, Linux and macOS.

### Repository structure

| Path | Contents |
|---|---|
| `src/` | All program code: models, file formats, formulas, interface, tests |
| `docs/` | User guide, architecture, compatibility, translated READMEs, web page |
| `scripts/` | Build, test and release scripts |
| `.github/workflows/` | Automatic builds and tests for Windows, Linux, macOS and releases |
| `examples/`, `assets/`, `packaging/`, `skills/` | Samples, icons, packaging files, agent skill |

## 2. New: the simpler interface

### What you see now

- **One toolbar row** with the everyday actions, in place of the tab row and ribbon.
  - Writer: Open, Save, Normal, Heading 1, Heading 2, bold, italic, underline, lists, alignment.
  - Calc: Open, Save, bold, currency, percent, alignment, Sum, A→Z.
  - Slides: Open, Save, new slide, duplicate, delete, text box, picture, Present.
- **More** opens the full tabbed menus. **Less** closes them.
- **Panel** opens the side panel in Writer and Slides.
- The page, sheet or slide gets the space that was freed.

### What moved

| Before | Now |
|---|---|
| Ribbon always open | **More** |
| Writer outline always open | **More → View → Outline** |
| Writer inspector always open | **Panel** |
| Slides design panel always open | **Panel** |
| Table button (Writer) | **More → Home** or **Insert** |
| New, Save As, Export | **More → File** |
| Fit width and Fit page in the status bar | **More → View** |
| Version number in the status bar | About window and **More → File** |

### What was removed

- **Rows ↑↓ and Cols ◀▶ buttons** in Calc. Use the mouse wheel, Shift + wheel, or the arrow keys.
- **Hint text** beside the Calc formula bar.
- **Repeated controls** in the Writer side panel: track changes, indent, line spacing, page settings. They are in the menus.
- **Character count** in the status bar. It is in the side panel.

### Fixes made along the way

- The side panels now **scroll**. Before, the bottom of the Writer panel (such as Comments) could be cut off on a small window.
- The **Find & Replace** heading now sits above the find fields. It was above Header & Footer.

## 3. Earlier updates

The full list is in `CHANGELOG.md`.

### 0.17.0 (2 January 2027)

- Blood toolchain 0.0.30.
- macOS app for Intel Macs.
- `--convert` can write `.json`.
- Fixed: blank rows kept when opening CSV or TSV files.
- Fixed: `|` inside Markdown table cells.
- Fixed: Select All then Delete or Cut when the document ends with a table.

### 0.16.0 (29 December 2026)

- `read` command for PDF, Word, Excel, PowerPoint, HTML and text files.
- `search` also looks inside PDF and HTML files.

### 0.15.0 (29 December 2026)

- macOS app for Apple Silicon.
- Calc: range selection, copy and paste with Excel and LibreOffice, fill handle, column resize, right-click menu.
- Writer: continuous page editing, and formatting of single words.
- Slides: drag and resize pictures and tables.
- Asks before closing unsaved work.
- Fixed: formulas now follow their cells after insert, delete and sort.

### 0.14.0 (29 December 2026)

- Linux packages (AppImage and `.tar.gz`).
- Open a file from the command line.

### 0.13.0 (29 December 2026)

- Charts survive saving and reopening `.xlsx` and `.pptx`.
- PDF export has bookmarks.

## 4. How to use it

1. Start the program. Choose **Writer**, **Calc** or **Slides** at the top.
2. Work with the toolbar. Click **More** when you need something else.
3. Save with **Save** or `Ctrl+S` (`Cmd+S` on macOS).
4. To export, click **More → File → Export**.

Useful shortcuts: `Ctrl+O` open, `Ctrl+N` new, `Ctrl+Z` undo, `Ctrl+Y` redo, `Ctrl` `+` / `-` / `0` zoom.

Command line examples:

```
blood-office report.docx
blood-office read report.pdf
blood-office --convert notes.md notes.docx
```

## 5. How the new interface was checked

| Check | Result |
|---|---|
| Code check (Blood 0.0.30) | Passed |
| Automatic tests | 196 of 196 passed |
| Linux build | Passed |
| Running app on Linux (virtual screen) | More, Less, Panel, panel scrolling and studio switching worked when clicked |
| Windows and macOS | **Not tested** |

Not every button was clicked. Try your normal work on Windows before a release.

## 6. Suggested next improvements

- Update `docs/COMPATIBILITY.md` (it says it describes version 0.2.0) and `GAP_ANALYSIS.md` (0.5.0).
- Update "Scope and limitations" in `README.md`. It lists some things as missing that the project now has, such as charts.
- Take new screenshots for the README and website.
- Update the translated READMEs for the new interface.
- Make "Report an issue" and "Request a feature" in the help menu open your repository. Now they open `github.com`.
- Remember whether the menus and panel were open the last time.
