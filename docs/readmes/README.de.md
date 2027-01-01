<div align="center">

<img src="../../assets/icon/blood-office.png" width="120" height="120" alt="Blood Office-Symbol">

# Blood Office

[![CI](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml/badge.svg?branch=main)](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml)
[![Veröffentlichung](../assets/badges/release.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Windows](../assets/badges/windows.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Linux](../assets/badges/linux.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![macOS](../assets/badges/macos.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Downloads](../assets/badges/downloads.svg)](https://github.com/saboorsarem/Blood-Office/releases)
[![Sterne](../assets/badges/stars.svg)](https://github.com/saboorsarem/Blood-Office/stargazers)
[![Lizenz: MIT](../assets/badges/license.svg)](../../LICENSE)
[![Blood 0.0.30](../assets/badges/blood.svg)](https://github.com/anomalyco/blood)
[![Projektwebsite](../assets/badges/site.svg)](https://saboorsarem.com)
[![Featured on blood.so](../assets/badges/bloodso.svg)](https://blood.so/)

**Eine native Desktop-Office-Suite — Writer, Calc und Slides — geschrieben in der Programmiersprache [Blood](https://github.com/anomalyco/blood).**

</div>

## Sprachauswahl

<a href="../../README.md">English</a> · <a href="README.es.md">Español</a> · <a href="README.pt.md">Português</a> · <strong>Deutsch</strong> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a> · <a href="README.prs.md">دری</a>

<p align="center">
  <a href="https://x.com/saborsarem"><img src="../assets/badges/x-follow-us.svg" alt="Folge uns auf X"></a>
</p>

Blood Office betreibt drei vollwertige Dokumenten-Studios in einem einzigen GPU-beschleunigten Fenster auf Basis von Bloods eigenen Paketen `ui` / `ui.app` / `ui.desktop` (Win32 + Direct3D 12 + DirectWrite unter Windows). Dokumentenmodelle, die Formel-Engine der Tabellenkalkulation, OpenXML-Codecs, CSV/Markdown-Unterstützung und der PDF-1.4-Writer sind reine Blood-Quelldateien — kein Electron, keine Browser-Engine, keine C#- oder Python-Runtime in der App.

> **Sprachstatus:** Blood ist pre-alpha. Blood Office pinnt Compiler und Pakete auf **`0.0.30`** in `package.blood` und `package.lock`.


---

## Inhaltsverzeichnis

- [Screenshots](#screenshots)
- [Studios](#studios)
- [Download und Schnellstart](#download-und-schnellstart)
- [Kommandozeile](#kommandozeile)
- [Bauen aus dem Quellcode](#bauen-aus-dem-quellcode)
- [Testen und Verifizierung](#testen-und-verifizierung)
- [Architektur](#architektur)
- [Formatunterstützung](#formatunterstützung)
- [Dokumentation](#dokumentation)
- [Umfang und Einschränkungen](#umfang-und-einschränkungen)
- [Mitwirken](#mitwirken)
- [Star History](#star-history)
- [Lizenz und Danksagungen](#lizenz-und-danksagungen)

---

## Screenshots

Gerendert von der nativen Direct3D 12 + DirectWrite-Pipeline von Blood Office (1440×900-Fenster, 2×-Skalierung):

| Writer | Calc |
|---|---|
| ![Blood Office Writer](../screenshots/writer.png) | ![Blood Office Calc](../screenshots/calc.png) |

| Slides | Present-Modus |
|---|---|
| ![Blood Office Slides](../screenshots/slides.png) | ![Blood Office Present-Modus](../screenshots/present.png) |

---

## Studios

### Writer — `src/model.blood`, `src/docx.blood`, `src/pdfout.blood`

- Absatzstile (Normal, Title, Subtitle, Heading 1–3, Quote, Code), Ausrichtung (links, zentriert, rechts, Blocksatz), Fett, Kursiv, Unterstrichen, Schriftgröße, Textfarben sowie Aufzählungs- und nummerierte Listen.
- Direkte Bearbeitung auf der Seite, Gliederungsnavigator, Suchen und Ersetzen, Live-Statistiken für Wörter/Zeichen/Absätze/Seiten.
- Tabellen mit bearbeitbaren Zeilen und Spalten, einem Umschalter für die Kopfzeile, Fett und Ausrichtung pro Zelle sowie Zellenauswahl; sie werden als echte Word-Tabellen exportiert, im PDF als Raster gerendert und durchlaufen einen Roundtrip über Markdown-Pipe-Tabellen.
- Liest und schreibt **`.docx` (WordprocessingML)** mit benannten Stilen, Nummerierungsdefinitionen, Run-Eigenschaften und Dokumenteigenschaften; außerdem **Markdown**, reinen Text, natives **`.bdoc`** und mehrseitigen **PDF-1.4**-Export (Helvetica-/Courier-Type1-Schriften, WinAnsi-Kodierung, xref-Tabelle, Seitenzahlen).

### Calc — `src/calc_model.blood`, `src/formula.blood`, `src/xlsx.blood`, `src/csvcodec.blood`

- Arbeitsmappen mit mehreren Blättern und Blattregisterkarten (hinzufügen, umbenennen, entfernen, wechseln), Einfügen/Löschen von Zeilen, numerisch orientierter Sortierung, AutoSum, Fett, Füllungen, Ausrichtung und fünf Zahlenformaten.
- Formelleiste mit Live-Ergebnissen, Pfeiltasten-Navigation, Auswahl per Klick und einer Recursive-Descent-Formel-Engine, die Referenzen (`A1`, `$B$2`), Bereiche, Arithmetik, `%`, Vergleiche, `&`-Verkettung und über 30 Funktionen (`SUM`, `AVERAGE`, `IF`, `IFERROR`, `AND`, `OR`, `NOT`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `ROUND`, `MOD`, `POWER`, `SQRT`, `CONCAT`, `LEFT`, `RIGHT`, `MID`, `FIND`, `SEARCH`, `SUBSTITUTE`, `VALUE`, `ISNUMBER`, `ISTEXT`, …) abdeckt, mit Fehlerbehandlung für `#DIV/0!`, `#NAME?`, `#REF!`, `#CYCLE!`, `#NUM!` und `#VALUE!`.
- Bedingte Formatierungsregeln pro Spalte (größer als / kleiner als / gleich einer Zahl, mit Farbauswahl), die passende Zellen anhand ihres berechneten Werts hervorheben; die Regeln bleiben im nativen `.bsheet`-Format erhalten.
- Liest und schreibt **`.xlsx` (SpreadsheetML)** mit Shared Strings, Formelzellen samt zwischengespeicherter Ergebnisse, Mehrblatt-Parts und Stil-Roundtrip (`numFmt`, Ausrichtung, Fett); außerdem **CSV/TSV** (RFC-4180-Anführungszeichen, mehrzeilige Felder, BOM-Behandlung) und natives **`.bsheet`**.

### Slides — `src/slides_model.blood`, `src/pptx.blood`

- Sechs Layouts (Title Slide, Title + Content, Two Column, Section, Quote, Blank), fünf Designvorlagen, Notizen für die Vortragenden, Folienleiste mit Einfügen/Duplizieren/Löschen/Umordnen und Inline-Bearbeitung auf einer 16:9-Leinwand.
- Vollbild-**Present**-Modus mit Tastaturnavigation (`←` `→` `Enter` `PageUp` `PageDown` `Esc`).
- Liest und schreibt **`.pptx` (PresentationML)** mit Folienmaster, Layout, Design, 16:9-Foliengröße, DrawingML-Textformen und Aufzählungszeichen, kontrastbewussten Farben und Volltonhintergründen; außerdem natives **`.bslides`**.

### Gemeinsame Shell — `src/gui.blood`, `src/app_state.blood`, `src/app_files.blood`, `src/cli.blood`

- Alle drei Dokumente bleiben gleichzeitig geöffnet; der Wechsel zwischen Writer / Calc / Slides verwirft niemals Arbeit.
- Schaltflächen für Rückgängig / Wiederholen in der oberen Leiste, separate Rückgängig/Wiederholen-Historie pro Studio, native Win32-Öffnen/Speichern-Dialoge über `ui.desktop`, Tastenkürzel (`Ctrl+S`, `Ctrl+Shift+S`, `Ctrl+O`, `Ctrl+N`, `Ctrl+Z`, `Ctrl+Y`, `Esc`), Statusleiste, modale Dialoge, Startervorlagen und Batch-Konvertierung über die CLI.
- Natives Anwendungssymbol (das transparente, abgerundete quadratische Blood-Office-Logo), als Windows-Symbolressource eingebettet und zur Laufzeit auf Fenster, Taskleiste und Alt+Tab-Umschalter angewendet.

---

## Download und Schnellstart

### Vorgefertigter Windows-Build

1. Laden Sie **`blood-office-windows-x86_64.zip`** aus dem [neuesten Release](https://github.com/saboorsarem/Blood-Office/releases/latest) herunter.
2. Optional prüfen Sie es gegen `SHA256SUMS.txt` aus demselben Release:

   ```powershell
   certutil -hashfile blood-office-windows-x86_64.zip SHA256
   ```

3. Entpacken Sie das Archiv und starten Sie `blood-office.exe`. Das Paket bündelt `README.md`, `LICENSE`, `CHANGELOG.md` und Beispieldokumente.

**Voraussetzungen:** Windows 10/11 x86-64 mit Direct3D 12 — eine dedizierte GPU oder der integrierte WARP-Softwareadapter funktionieren gleichermaßen.

---

## Kommandozeile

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

| Studio | Konvertierungseingaben | Konvertierungsausgaben |
|---|---|---|
| Writer | `.docx`, `.md`, `.markdown`, `.txt`, `.bdoc` | `.docx`, `.pdf`, `.md`, `.txt`, `.bdoc` |
| Calc | `.xlsx`, `.csv`, `.tsv`, `.bsheet` | `.xlsx`, `.csv`, `.tsv`, `.bsheet` |
| Slides | `.pptx`, `.bslides` | `.pptx`, `.bslides` |

Exit-Codes: `0` Erfolg, `1` Konvertierungs- oder E/A-Fehler, `2` ungültige Verwendung. Siehe das [Benutzerhandbuch](../USER_GUIDE.md) für Beispiele und Workflows.

---

## Bauen aus dem Quellcode

Der Paketmanager von Blood lädt `ui`, `ui.app`, `ui.desktop`, `zip` und `xml` von `anomalyco/blood` am Tag `v0.0.30` (`source: .Blood`, in `package.lock` gesperrt). `pdf` ist eine reine Testabhängigkeit, mit der die exportierten PDFs gegengeprüft werden.

### Windows — Visual Studio C++ Build Tools (Standardablauf)

Öffnen Sie die **x64 Native Tools Command Prompt for VS 2022** mit Clang 16+ und `lld-link.exe` auf dem `PATH`:

```bat
blood pkg lock
blood check
blood lint src/
blood test --engine vm --all-reaching
blood build office.main -o blood-office.exe
blood-office.exe
```

### Windows — eigenständiges LLVM + Windows SDK (ohne Visual-Studio-CRT)

Wenn Ihr Rechner Clang/LLVM und das Windows 10/11 SDK besitzt, aber keine MSVC-CRT-Header oder Importbibliotheken, verwenden Sie den eigenständigen Bootstrap in `build-support/win/` und `scripts/windows_toolchain.py`:

```sh
python scripts/windows_toolchain.py setup     # build CRT import/startup libs into .blood-win/crt-libs
python scripts/windows_toolchain.py check     # blood check --all-errors
python scripts/windows_toolchain.py lint src/
python scripts/windows_toolchain.py test      # blood test --engine vm --all-reaching
python scripts/windows_toolchain.py build     # native office.main -> .blood-win/blood-office.exe (+ PE TLS fixup)
python scripts/windows_toolchain.py run -- --write-samples examples
```

Der Bootstrap stellt CRT-Header-Shims bereit (einschließlich eines `intrin.h`, das an Clangs eigenes `immintrin.h` weiterleitet, damit die `wchar.h` von SDK 26100 die AVX2-Typen ohne MSVCs Inline-Asm-Header sieht), ein `mainCRTStartup`, das die Initialisierer `.CRT$XCA`…`.CRT$XCZ` ausführt, ein echtes seitenprüfendes `__chkstk`, TLS-Anker, einen `wmemchr`-Stub für `dllimport`-Aufrufstellen des ucrt 26100, saubere aus den System-DLL-Exporten erzeugte Importbibliotheken und einen PE-Fixup nach dem Linken, der `_tls_used` auf die Grenzen des gelinkten `.tls` zeigt. Das Skript installiert die Header-Shims auch in Clangs Ressource-Include-Baum und baut einen kleinen CRT-freien Launcher (`scripts/cc_include_shim.c`), der sie per `-I` vor Bloods C-Scan der externen Pakete voranstellt. Die CI auf `windows-latest` verwendet exakt denselben Pfad `python scripts/windows_toolchain.py build -o blood-office.exe`. PowerShell-Wrapper sind als `scripts/build-windows.ps1` und `scripts/test-windows.ps1` verfügbar. Siehe [docs/ARCHITECTURE.md](../ARCHITECTURE.md#5-windows-native-bootstrap) für die technische Begründung.

Das Symbol der ausführbaren Datei und der Laufzeit-Helfer für das Fenstersymbol sind Teil des Pakets selbst: `package.blood` linkt `assets/icon/blood-office.res.lib` (kompiliert aus `blood-office.rc` + `blood-office.ico`) und kompiliert `build-support/icon/window_icon.c`. Nach einer Logo-Änderung regenerieren Sie ICO, Ressourcendatei und Web-Branding mit `python scripts/build_icon_res.py --web`.

### macOS und Linux

Verwenden Sie den Standardablauf von Blood (`blood pkg lock && blood test --engine vm --all-reaching && blood build office.main -o blood-office`) mit den Upstream-Anforderungen von `pkg/ui`:

- **macOS 15+ Apple Silicon:** Xcode Command Line Tools 16.3+.
- **Linux x86-64:** Clang 19+, ein Vulkan-Treiber, `wgpu-native` v29 und Entwicklungspakete für Wayland, XCB, xkbcommon, FreeType, HarfBuzz und Fontconfig.

Native Dateidialoge über `ui.desktop` sind unter Windows und macOS implementiert. Unter Linux gibt das Upstream-`ui.desktop` für Dialoge `Unsupported` zurück; verwenden Sie dort daher `--convert` und `--write-samples`.

---

## Testen und Verifizierung

```sh
blood test --engine vm --all-reaching     # 30 unit, roundtrip, formula, codec, and state tests
blood lint src/                           # static lint (exit 0, no warnings)
python scripts/validate_samples.py <dir>  # independent parser validation of generated files
```

Was bei jedem Push und Pull Request geprüft wird ([`.github/workflows/windows.yml`](../../.github/workflows/windows.yml)):

1. **Statische Analyse:** `blood pkg lock`, `blood check` und `blood lint src/`.
2. **Blood-VM-Testsuite (30 Tests):** Dokumentenmodelle, Markdown/CSV/JSON-Roundtrips, Rückgängig/Wiederholen- und reine GUI-Zustandsübergänge, Formel-Präzedenz/-Funktionen/-Zyklen/-Fehlerbehandlung sowie `.docx`/`.xlsx`/`.pptx`-Encode→Decode-Roundtrips. Die exportierten PDF-Bytes werden vom unabhängigen `pdf`-Paket von Blood geparst.
3. **Nativer Windows-Build:** kompiliert auf `windows-latest` über den echten `ui`-Stack von Blood, geprüft auf eine eingebettete Symbolressource und durch den CLI-Smoke-Test ausgeführt (`--version`, `--help`, `--write-samples`, Konvertierungen und Fehler-Exit-Codes).
4. **Unabhängige Interoperabilitätsprüfungen:** `scripts/validate_samples.py` öffnet die erzeugten und konvertierten `.docx`-, `.xlsx`-, `.pptx`-, `.pdf`-, `.csv`-, `.md`- und nativen JSON-Dateien mit `python-docx`, `openpyxl`, `python-pptx` und `pypdf` und prüft Stile, Nummerierung, Formeln, zwischengespeicherte Werte, Zahlenformate, Foliengeometrie und extrahierten Text.
5. **Visuelle und Fensterprüfungen:** Offscreen-`--headless-render`-Aufnahmen (die Screenshots oben) und ein Win32-Lebenszyklustest, der Fenstererstellung, `PrintWindow`-Aufnahme und ein sauberes Ende per `WM_CLOSE` abdeckt.

---

## Architektur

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

Reine Logik, Codecs und Zustandsübergänge deklarieren keine Host-`needs` und laufen daher auf der VM-Engine von Blood; Ein-/Ausgabe ist auf die Shell (`gui.blood`, `app_files.blood`) und die CLI beschränkt. Lesen Sie [docs/ARCHITECTURE.md](../ARCHITECTURE.md) für Schichtdiagramme, Details der OOXML-/PDF-Pipelines, den Windows-TLS-Bootstrap und die Design-Abwägungen.

---

## Formatunterstützung

| Format | Studio | Import | Export | Hinweise |
|---|---|---|---|---|
| `.docx` | Writer | Ja | Ja | Stile, Nummerierung, Ausrichtung, Run-Eigenschaften, Core-Eigenschaften, Tabellen |
| `.pdf` | Writer | — | Ja | PDF 1.4, A4, Helvetica-/Courier-Type1-Schriften, extrahierbarer Text, Tabellenraster |
| `.md`, `.txt` | Writer | Ja | Ja | Überschriften, Zitate, Codeblöcke, Listen, Hervorhebungszeichen, Pipe-Tabellen |
| `.html`, `.htm` | Writer | Ja | — | Überschriften, Absätze, Listen, Zitate, Entitäten und Tabellen werden zu Writer-Inhalten |
| `.bdoc` | Writer | Ja | Ja | Verlustfreies natives JSON |
| `.xlsx` | Calc | Ja | Ja | Shared Strings, Formeln mit zwischengespeicherten Werten, Stile, mehrere Blätter |
| `.csv`, `.tsv` | Calc | Ja | Ja | RFC-4180-Anführungszeichen; der Export schreibt die berechneten Werte des aktiven Blatts |
| `.bsheet` | Calc | Ja | Ja | Verlustfreies natives JSON |
| `.pptx` | Slides | Ja | Ja | Master, Layout, Design, 16:9, DrawingML-Textformen |
| `.bslides` | Slides | Ja | Ja | Verlustfreies natives JSON |

Ältere Binärformate (`.doc`, `.xls`, `.ppt`) und verschlüsselte Archive werden nicht unterstützt. Die vollständige Funktionsmatrix findet sich in [docs/COMPATIBILITY.md](../COMPATIBILITY.md).

---

## Dokumentation

| Dokument | Inhalt |
|---|---|
| [Benutzerhandbuch](../USER_GUIDE.md) | Studio-Rundgänge, Formelreferenz, Tastenkürzel, CLI-Beispiele, Fehlerbehebung |
| [Architektur](../ARCHITECTURE.md) | Schichten, Modulkarte, OOXML-/PDF-Pipelines, Windows-Bootstrap, Erweiterungspunkte |
| [Kompatibilitätsmatrix](../COMPATIBILITY.md) | Import-/Export-/Erhaltungsstatus für jedes Format und Feature |
| [Mitwirken](../../CONTRIBUTING.md) | Entwicklungsumgebung, Codekonventionen, Qualitäts-Gates, Release-Prozess |
| [Änderungsprotokoll](../../CHANGELOG.md) | Release-Historie im Keep-a-Changelog-Format |
| [Sicherheitsrichtlinie](../../SECURITY.md) | Unterstützte Versionen und private Meldung von Schwachstellen |
| [Support](../../SUPPORT.md) | Wo Sie Fragen stellen und Probleme melden |
| [Verhaltenskodex](../../CODE_OF_CONDUCT.md) | Erwartungen an die Community (Contributor Covenant 2.1) |

---

## Umfang und Einschränkungen

Blood Office ist eine umfangreiche native Anwendung, kein funktionsvollständiger Microsoft-Office-Klon. Bewusste Grenzen der aktuellen Modelle und Codecs:

- **Writer:** Formatierung wird pro Absatz gespeichert (ein Stil, Fett-/Kursiv-/Unterstrichen-Markierung, Größe und Farbe); Tabellen speichern eine Fett-/Ausrichtungsmarkierung pro Zelle. Schwebende Bilder, Kopf-/Fußzeilen, Fußnoten, Änderungsverfolgung und eingebettete Schriften überstehen keinen Roundtrip; Inline-Runs aus externen `.docx`-Dateien werden beim Import vereinheitlicht.
- **Calc:** Formeln werden bei Bedarf pro Zelle ausgewertet, mit einer Begrenzung der Zyklustiefe; bedingte Formatierungsregeln bleiben im nativen `.bsheet`-Format erhalten, jedoch noch nicht in `.xlsx`-Exporten. Blattübergreifende Referenzen, definierte Namen, Pivot-Tabellen, Diagramme und Makros sind nicht implementiert. Spaltenbreiten sind auf dem Bildschirm fest.
- **Slides:** Folien sind um Textplatzhalter, Notizen für die Vortragenden, Hintergründe und Akzente herum strukturiert; freie Formen, eingebettete Medien und Animationen sind außerhalb des Umfangs, und Notizen für die Vortragenden werden nicht in `.pptx` geschrieben.
- **Plattform:** Blood selbst ist pre-alpha, und `ui` unter Windows ist upstream-seitig experimentell (D3D12 + DirectWrite).

---

## Mitwirken

Issues und Pull Requests sind willkommen. Beginnen Sie mit [CONTRIBUTING.md](../../CONTRIBUTING.md), verwenden Sie die Issue-Formulare für Fehlerberichte und Funktionswünsche und führen Sie die dort aufgeführten Qualitäts-Gates aus, bevor Sie einen Pull Request öffnen. Sicherheitsprobleme sollten [SECURITY.md](../../SECURITY.md) folgen.

## Star History

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="../assets/star-history-dark.png">
    <source media="(prefers-color-scheme: light)" srcset="../assets/star-history-light.png">
    <img src="../assets/star-history-dark.png" width="1200" alt="Blood Office GitHub star history">
  </picture>
</p>

---

## Lizenz und Danksagungen

[MIT-Lizenz](../../LICENSE).

Gebaut für das Sprachökosystem von [Blood](https://github.com/anomalyco/blood) (Blood ist MIT-lizenziert, `anomalyco/blood`, Compiler und Pakete `v0.0.30`). Verwendet die offiziellen `ui`-, `ui.app`-, `ui.desktop`-, `zip`- und `xml`-Runtime-Pakete von Blood sowie das `pdf`-Paket zur Testverifizierung.
