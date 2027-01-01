# Blood Office headless automation (CLI + MCP)

Blood Office (`saboorsarem/Blood-Office`) is a native Writer/Calc/Slides suite written in Blood. This skill tells coding agents how to drive it headlessly: inspect documents, apply atomic JSON ops, and convert between formats — via the CLI or the bundled MCP server. Everything runs locally; no cloud calls.

## Binary and build

- Released exe: download `blood-office-windows-x86_64.zip` (or the standalone `blood-office.exe`) from the repo's Releases page.
- Build from source (Windows, Blood toolchain `0.0.30` pinned in `package.blood`):
  `python scripts/windows_toolchain.py check | lint | test | build` (build outputs `.blood-win/blood-office.exe`).
- Every command below is `blood-office ...` — substitute the exe path.

## CLI

All `read`/`info` commands print a single JSON line. All `apply` commands are atomic: the ops array is fully validated and applied in memory, then the file is written in place. On bad ops the file is untouched and the process exits non-zero with a JSON error on stderr-shaped output.

| Command | Purpose |
|---|---|
| `blood-office --info <file> [--json]` | Summarize any supported file (type, title, counts, headings/sheets/slides) |
| `blood-office --convert <in> <out>` | Convert; formats chosen by extension |
| `blood-office docs read <file> [--range A-B]` | Writer paragraphs as JSON (`{"i",style,text}`, tables as `{"kind":"table",rows,cols}`) |
| `blood-office docs apply <file> --ops <ops.json>` | Apply Writer ops in place (`.docx`, `.bdoc`, `.md`, `.txt`) |
| `blood-office docs compare <orig> <rev> --out <redline.docx>` | Write a tracked-changes redline: `<w:ins>`/`<w:del>` Word revisions |
| `blood-office sheet read <file>` | Sheets, cells (`ref`/`raw`/`fmt`), and rule counts as JSON |
| `blood-office sheet apply <file> --ops <ops.json>` | Apply Calc ops in place (`.xlsx`, `.bsheet`, `.csv`, `.tsv`) |
| `blood-office slides replace <file> --ops <ops.json>` | Apply slide ops in place (`.pptx`, `.bslides`) |
| `blood-office --write-samples <dir>` | Write `sample.*` files in every supported format (great for smoke tests) |
| `blood-office mcp` | Run the MCP server (newline-delimited JSON-RPC 2.0 on stdio) |

Read-only imports: `.odt`, `.ods`, `.odp` (OpenDocument) and `.html` can be converted/inspected but not written back.

## Writer ops (`docs apply`)

```json
[
  {"op": "set_title", "title": "Q3 Report"},
  {"op": "set_author", "author": "Ada"},
  {"op": "replace_paragraph", "index": 4, "text": "New paragraph text"},
  {"op": "set_style", "index": 4, "style": "Heading 1"},
  {"op": "insert_paragraph", "index": 5, "text": "Inserted", "style": "Normal"},
  {"op": "delete_paragraph", "index": 6},
  {"op": "replace_text", "find": "2025", "replace": "2026"},
  {"op": "set_table_cell", "table": 0, "row": 1, "col": 2, "text": "1,200"}
]
```

Styles: `Title`, `Subtitle`, `Heading 1`–`Heading 4`, `Quote`, `Normal`. Tables are indexed in document order; cell indexes are 0-based.


## Redline comparison (`docs compare`)

`blood-office docs compare <orig> <rev> --out <redline.docx>` aligns the two documents' paragraphs (LCS on text) and writes a Word redline: paragraphs only in `orig` become `<w:del>` revisions (`w:delText`), paragraphs only in `rev` become `<w:ins>` revisions, changed paragraphs appear as a deletion followed by an insertion. Tables pass through unmarked (Word table revision marks are out of scope). The CLI prints `{ok:true, ins:N, del:M, file:...}`; the MCP tool takes `arguments: {orig, rev, output}`.

## Calc ops (`sheet apply`)

```json
[
  {"op": "set_cell", "sheet": 0, "ref": "B2", "value": "1200", "fmt": "currency"},
  {"op": "set_cell", "sheet": 0, "ref": "C2", "value": "=SUM(B2:B2)"},
  {"op": "set_rule", "sheet": 0, "col": 1, "cmp": "gt", "value": 1000, "color": "D62839"},
  {"op": "clear_rules", "sheet": 0},
  {"op": "rename_sheet", "sheet": 0, "name": "Plan"}
]
```

`cmp` is `gt` | `lt` | `eq`; `color` is 6-digit hex. Values starting with `=` are formulas. Rules persist in `.bsheet` and round-trip through `.xlsx` (`conditionalFormatting` + dxf).

## Slides ops (`slides replace`)

```json
[
  {"op": "set_title", "slide": 0, "title": "Kickoff"},
  {"op": "set_body", "slide": 0, "body": "Point one\nPoint two"},
  {"op": "set_subtitle", "slide": 0, "subtitle": "2026"},
  {"op": "set_notes", "slide": 0, "notes": "Speaker notes"}
]
```

Speaker notes export to `ppt/notesSlides/notesSlideN.xml` and import back.

## MCP server

Run `blood-office mcp` and speak newline-delimited JSON-RPC 2.0:

- `initialize` → `{protocolVersion: "2024-11-05", capabilities: {tools: {}}, serverInfo: {name: "blood-office"}}`
- `tools/list` → `info`, `docs_read`, `docs_apply`, `docs_compare`, `sheet_read`, `sheet_apply`, `slides_read`, `slides_replace`, `convert`
- `tools/call` with `params: {name, arguments}`; `docs_apply`/`sheet_apply`/`slides_replace` take `arguments.ops` as the ops **array** (not a file). Results arrive as `{content: [{type: "text", text: "<json>"}]}`; op failures set `ok:false` inside that JSON.

### Example tools/call

```json
{"jsonrpc":"2.0","id":5,"method":"tools/call","params":{"name":"docs_apply","arguments":{"path":"C:/docs/report.docx","ops":[{"op":"replace_text","find":"2025","replace":"2026"}]}}}
```

## Conventions and gotchas

- `--range A-B` is inclusive and 0-based; `--range 0-7` shows the first eight paragraphs.
- Apply targets the SAME format as the input; ODF inputs are read-only by design.
- Calc columns in `set_rule` are 0-based numbers (A=0); `set_cell` uses A1 refs.
- `--info` is the cheapest way to discover document structure before writing ops.
- Verify generated OOXML with `python scripts/validate_samples.py <dir>` after batch writes.
