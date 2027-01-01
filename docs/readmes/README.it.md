<div align="center">

<img src="../../assets/icon/blood-office.png" width="120" height="120" alt="Icona di Blood Office">

# Blood Office

[![CI](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml/badge.svg?branch=main)](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml)
[![Rilascio](../assets/badges/release.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Windows](../assets/badges/windows.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Linux](../assets/badges/linux.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![macOS](../assets/badges/macos.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Download](../assets/badges/downloads.svg)](https://github.com/saboorsarem/Blood-Office/releases)
[![stelle](../assets/badges/stars.svg)](https://github.com/saboorsarem/Blood-Office/stargazers)
[![Licenza: MIT](../assets/badges/license.svg)](../../LICENSE)
[![Blood 0.0.30](../assets/badges/blood.svg)](https://github.com/anomalyco/blood)
[![Sito del progetto](../assets/badges/site.svg)](https://saboorsarem.com)
[![Featured on blood.so](../assets/badges/bloodso.svg)](https://blood.so/)

**Una suite per ufficio nativa per desktop — Writer, Calc e Slides — scritta nel linguaggio di programmazione [Blood](https://github.com/anomalyco/blood).**

</div>

## Selettore di lingua

<a href="../../README.md">English</a> · <a href="README.es.md">Español</a> · <a href="README.pt.md">Português</a> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <strong>Italiano</strong> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a> · <a href="README.prs.md">دری</a>

<p align="center">
  <a href="https://x.com/saborsarem"><img src="../assets/badges/x-follow-us.svg" alt="Seguici su X"></a>
</p>

Blood Office esegue tre studi completi per la creazione di documenti all'interno di un'unica finestra con accelerazione GPU, sui pacchetti `ui` / `ui.app` / `ui.desktop` dello stesso Blood (Win32 + Direct3D 12 + DirectWrite su Windows). I modelli dei documenti, il motore di formule del foglio di calcolo, i codec OpenXML, il supporto di CSV/Markdown e il generatore di PDF 1.4 sono file sorgente Blood puri — niente Electron, nessun motore di browser, nessun runtime C# o Python nell'app.

> **Stato del linguaggio:** Blood è in pre-alpha. Blood Office blocca il compilatore e i pacchetti alla **`0.0.30`** in `package.blood` e `package.lock`.


---

## Indice

- [Screenshot](#screenshot)
- [Studi](#studi)
- [Download e avvio rapido](#download-e-avvio-rapido)
- [Interfaccia a riga di comando](#interfaccia-a-riga-di-comando)
- [Compilazione dai sorgenti](#compilazione-dai-sorgenti)
- [Test e verifica](#test-e-verifica)
- [Architettura](#architettura)
- [Supporto dei formati](#supporto-dei-formati)
- [Documentazione](#documentazione)
- [Ambito e limitazioni](#ambito-e-limitazioni)
- [Contribuire](#contribuire)
- [Star History](#star-history)
- [Licenza e crediti](#licenza-e-crediti)

---

## Screenshot

Renderizzato dalla pipeline nativa Direct3D 12 + DirectWrite di Blood Office (finestra 1440×900, scala 2×):

| Writer | Calc |
|---|---|
| ![Blood Office Writer](../screenshots/writer.png) | ![Blood Office Calc](../screenshots/calc.png) |

| Slides | Modalità Present |
|---|---|
| ![Blood Office Slides](../screenshots/slides.png) | ![Blood Office in modalità Present](../screenshots/present.png) |

---

## Studi

### Writer — `src/model.blood`, `src/docx.blood`, `src/pdfout.blood`

- Stili di paragrafo (Normal, Title, Subtitle, Heading 1–3, Quote, Code), allineamento (sinistra, centro, destra, giustificato), grassetto, corsivo, sottolineato, dimensione del carattere, colori del testo, elenchi puntati e numerati.
- Modifica diretta sulla pagina, navigatore della struttura del documento, trova e sostituisci, statistiche in tempo reale su parole/caratteri/paragrafi/pagine.
- Tabelle con righe e colonne modificabili, un interruttore per la riga di intestazione, grassetto e allineamento per cella e selezione delle celle; vengono esportate come vere tabelle di Word, renderizzate come griglie nel PDF e fanno un roundtrip attraverso le tabelle pipe di Markdown.
- Legge e scrive **`.docx` (WordprocessingML)** con stili denominati, definizioni di numerazione, proprietà di run e proprietà del documento; inoltre **Markdown**, testo semplice, **`.bdoc`** nativo ed esportazione **PDF 1.4** multipagina (caratteri Type1 Helvetica/Courier, codifica WinAnsi, tabella xref, numeri di pagina).

### Calc — `src/calc_model.blood`, `src/formula.blood`, `src/xlsx.blood`, `src/csvcodec.blood`

- Cartelle di lavoro multi-foglio con schede dei fogli (aggiungere, rinominare, rimuovere, cambiare), inserimento/eliminazione di righe, ordinamento consapevole dei numeri, AutoSum, grassetto, riempimenti, allineamento e cinque formati numerici.
- Barra delle formule con risultati in tempo reale, navigazione con i tasti freccia, selezione al clic e un motore di formule a discesa ricorsiva che copre riferimenti (`A1`, `$B$2`), intervalli, aritmetica, `%`, confronti, concatenazione con `&` e oltre 30 funzioni (`SUM`, `AVERAGE`, `IF`, `IFERROR`, `AND`, `OR`, `NOT`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `ROUND`, `MOD`, `POWER`, `SQRT`, `CONCAT`, `LEFT`, `RIGHT`, `MID`, `FIND`, `SEARCH`, `SUBSTITUTE`, `VALUE`, `ISNUMBER`, `ISTEXT`, …) con gestione degli errori `#DIV/0!`, `#NAME?`, `#REF!`, `#CYCLE!`, `#NUM!` e `#VALUE!`.
- Regole di formattazione condizionale per colonna (maggiore / minore / uguale a un numero, con selettore colore) che evidenziano le celle corrispondenti in base al loro valore valutato; le regole persistono nel formato nativo `.bsheet`.
- Legge e scrive **`.xlsx` (SpreadsheetML)** con stringhe condivise, celle di formula con risultati in cache, parti multi-foglio e roundtrip degli stili (`numFmt`, allineamento, grassetto); inoltre **CSV/TSV** (virgolette RFC 4180, campi multilinea, gestione del BOM) e **`.bsheet`** nativo.

### Slides — `src/slides_model.blood`, `src/pptx.blood`

- Sei layout (Title Slide, Title + Content, Two Column, Section, Quote, Blank), cinque temi predefiniti, note del relatore, barra delle diapositive con inserimento/duplicazione/eliminazione/riordino e modifica in linea su una tela 16:9.
- Modalità **Present** a schermo intero con navigazione da tastiera (`←` `→` `Enter` `PageUp` `PageDown` `Esc`).
- Legge e scrive **`.pptx` (PresentationML)** con master di diapositive, layout, tema, dimensione diapositiva 16:9, forme di testo ed elenchi puntati DrawingML, colori consapevoli del contrasto e sfondi uniformi; inoltre **`.bslides`** nativo.

### Shell condivisa — `src/gui.blood`, `src/app_state.blood`, `src/app_files.blood`, `src/cli.blood`

- Tutti e tre i documenti restano aperti contemporaneamente; passare da Writer / Calc / Slides non scarta mai il lavoro.
- Pulsanti Annulla / Ripristina nella barra superiore, cronologia separata di annulla/ripristina per studio, finestre di dialogo native di apertura/salvataggio Win32 tramite `ui.desktop`, scorciatoie (`Ctrl+S`, `Ctrl+Shift+S`, `Ctrl+O`, `Ctrl+N`, `Ctrl+Z`, `Ctrl+Y`, `Esc`), barra di stato, finestre di dialogo modali, modelli iniziali e conversione in batch tramite CLI.
- Icona nativa dell'applicazione (il logo quadrato arrotondato trasparente di Blood Office) incorporata come risorsa icona di Windows e applicata alla finestra, alla barra delle applicazioni e al selettore Alt+Tab in fase di esecuzione.

---

## Download e avvio rapido

### Build Windows precompilata

1. Scarica **`blood-office-windows-x86_64.zip`** dall'[ultima release](https://github.com/saboorsarem/Blood-Office/releases/latest).
2. Facoltativamente, verificalo confrontandolo con `SHA256SUMS.txt` della stessa release:

   ```powershell
   certutil -hashfile blood-office-windows-x86_64.zip SHA256
   ```

3. Estrai l'archivio ed esegui `blood-office.exe`. Il pacchetto include `README.md`, `LICENSE`, `CHANGELOG.md` e documenti di esempio.

**Requisiti:** Windows 10/11 x86-64 con Direct3D 12 — va bene sia una GPU hardware sia l'adattatore software WARP integrato.

---

## Interfaccia a riga di comando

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

| Studio | Input di conversione | Output di conversione |
|---|---|---|
| Writer | `.docx`, `.md`, `.markdown`, `.txt`, `.bdoc` | `.docx`, `.pdf`, `.md`, `.txt`, `.bdoc` |
| Calc | `.xlsx`, `.csv`, `.tsv`, `.bsheet` | `.xlsx`, `.csv`, `.tsv`, `.bsheet` |
| Slides | `.pptx`, `.bslides` | `.pptx`, `.bslides` |

Codici di uscita: `0` successo, `1` errore di conversione o di I/O, `2` utilizzo non valido. Vedi la [Guida utente](../USER_GUIDE.md) per esempi e flussi di lavoro.

---

## Compilazione dai sorgenti

Il gestore di pacchetti di Blood scarica `ui`, `ui.app`, `ui.desktop`, `zip` e `xml` da `anomalyco/blood` al tag `v0.0.30` (`source: .Blood`, bloccato in `package.lock`). `pdf` è una dipendenza solo per i test, usata per verificare in modo incrociato i PDF esportati.

### Windows — Visual Studio C++ Build Tools (flusso standard)

Apri un **x64 Native Tools Command Prompt for VS 2022** con Clang 16+ e `lld-link.exe` nel `PATH`:

```bat
blood pkg lock
blood check
blood lint src/
blood test --engine vm --all-reaching
blood build office.main -o blood-office.exe
blood-office.exe
```

### Windows — LLVM autonomo + Windows SDK (senza il CRT di Visual Studio)

Se la tua macchina dispone di Clang/LLVM e del Windows 10/11 SDK ma non delle intestazioni CRT né delle librerie di importazione MSVC, usa il bootstrap autonomo in `build-support/win/` e `scripts/windows_toolchain.py`:

```sh
python scripts/windows_toolchain.py setup     # build CRT import/startup libs into .blood-win/crt-libs
python scripts/windows_toolchain.py check     # blood check --all-errors
python scripts/windows_toolchain.py lint src/
python scripts/windows_toolchain.py test      # blood test --engine vm --all-reaching
python scripts/windows_toolchain.py build     # native office.main -> .blood-win/blood-office.exe (+ PE TLS fixup)
python scripts/windows_toolchain.py run -- --write-samples examples
```

Il bootstrap fornisce shim delle intestazioni CRT (incluso un `intrin.h` che inoltra al `immintrin.h` di Clang stesso, così che il `wchar.h` dell'SDK 26100 veda i tipi AVX2 senza le intestazioni di asm in linea di MSVC), un `mainCRTStartup` che esegue gli inizializzatori `.CRT$XCA`…`.CRT$XCZ`, un vero `__chkstk` che sonda le pagine, ancoraggi TLS, uno stub `wmemchr` per i punti di chiamata `dllimport` dell'ucrt 26100, librerie di importazione pulite generate dalle esportazioni delle DLL di sistema e una correzione PE post-link che punta `_tls_used` ai limiti del `.tls` collegato. Lo script installa anche gli shim delle intestazioni nell'albero di inclusione delle risorse di Clang e compila un piccolo launcher privo di CRT (`scripts/cc_include_shim.c`) che li antepone tramite `-I` prima della scansione C dei pacchetti esterni di Blood. La CI su `windows-latest` usa esattamente questo stesso percorso `python scripts/windows_toolchain.py build -o blood-office.exe`. Sono disponibili wrapper PowerShell come `scripts/build-windows.ps1` e `scripts/test-windows.ps1`. Vedi [docs/ARCHITECTURE.md](../ARCHITECTURE.md#5-windows-native-bootstrap) per la motivazione tecnica.

L'icona dell'eseguibile e l'helper per l'icona della finestra a runtime fanno parte del pacchetto stesso: `package.blood` collega `assets/icon/blood-office.res.lib` (compilato da `blood-office.rc` + `blood-office.ico`) e compila `build-support/icon/window_icon.c`. Dopo aver modificato il logo, rigenera l'ICO, il file di risorse e il branding web con `python scripts/build_icon_res.py --web`.

### macOS e Linux

Usa il flusso standard di Blood (`blood pkg lock && blood test --engine vm --all-reaching && blood build office.main -o blood-office`) con i requisiti upstream di `pkg/ui`:

- **macOS 15+ Apple Silicon:** Xcode Command Line Tools 16.3+.
- **Linux x86-64:** Clang 19+, un driver Vulkan, `wgpu-native` v29 e i pacchetti di sviluppo per Wayland, XCB, xkbcommon, FreeType, HarfBuzz e Fontconfig.

Le finestre di dialogo native per i file tramite `ui.desktop` sono implementate su Windows e macOS. Su Linux, l'`ui.desktop` upstream restituisce `Unsupported` per le finestre di dialogo, quindi usa lì `--convert` e `--write-samples`.

---

## Test e verifica

```sh
blood test --engine vm --all-reaching     # 30 unit, roundtrip, formula, codec, and state tests
blood lint src/                           # static lint (exit 0, no warnings)
python scripts/validate_samples.py <dir>  # independent parser validation of generated files
```

Ciò che viene verificato a ogni push e pull request ([`.github/workflows/windows.yml`](../../.github/workflows/windows.yml)):

1. **Analisi statica:** `blood pkg lock`, `blood check` e `blood lint src/`.
2. **Suite di test della VM di Blood (30 test):** modelli dei documenti, roundtrip di Markdown/CSV/JSON, transizioni di stato pure di annullamento/ripristino e della GUI, precedenza/funzioni/cicli/gestione degli errori delle formule e roundtrip di codifica→decodifica di `.docx`/`.xlsx`/`.pptx`. I byte dei PDF esportati vengono analizzati dal pacchetto `pdf` indipendente di Blood.
3. **Build Windows nativa:** compilata su `windows-latest` attraverso il vero stack `ui` di Blood, verificata per la risorsa icona incorporata ed esercitata dal test di fumo della CLI (`--version`, `--help`, `--write-samples`, conversioni e codici di uscita in caso di errore).
4. **Verifiche di interoperabilità indipendenti:** `scripts/validate_samples.py` apre i file `.docx`, `.xlsx`, `.pptx`, `.pdf`, `.csv`, `.md` e JSON nativi generati e convertiti con `python-docx`, `openpyxl`, `python-pptx` e `pypdf`, verificando stili, numerazione, formule, valori in cache, formati numerici, geometria delle diapositive e testo estratto.
5. **Verifiche visive e della finestra:** acquisizioni offscreen con `--headless-render` (gli screenshot sopra) e un test del ciclo di vita Win32 che copre la creazione della finestra, l'acquisizione tramite `PrintWindow` e l'uscita pulita con `WM_CLOSE`.

---

## Architettura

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

Logica pura, codec e transizioni di stato non dichiarano `needs` dell'host, quindi girano sul motore VM di Blood; l'I/O è confinato alla shell (`gui.blood`, `app_files.blood`) e alla CLI. Vedi [docs/ARCHITECTURE.md](../ARCHITECTURE.md) per i diagrammi dei livelli, i dettagli delle pipeline OOXML/PDF, il bootstrap TLS di Windows e le scelte progettuali.

---

## Supporto dei formati

| Formato | Studio | Importazione | Esportazione | Note |
|---|---|---|---|---|
| `.docx` | Writer | Sì | Sì | Stili, numerazione, allineamento, proprietà di run, proprietà principali, tabelle |
| `.pdf` | Writer | — | Sì | PDF 1.4, A4, caratteri Type1 Helvetica/Courier, testo estraibile, griglie di tabelle |
| `.md`, `.txt` | Writer | Sì | Sì | Titoli, citazioni, blocchi di codice, elenchi, marcatori di enfasi, tabelle pipe |
| `.html`, `.htm` | Writer | Sì | — | Titoli, paragrafi, elenchi, citazioni, entità e tabelle diventano contenuto Writer |
| `.bdoc` | Writer | Sì | Sì | JSON nativo senza perdita di dati |
| `.xlsx` | Calc | Sì | Sì | Stringhe condivise, formule con valori in cache, stili, più fogli |
| `.csv`, `.tsv` | Calc | Sì | Sì | Virgolette RFC 4180; l'esportazione scrive i valori calcolati del foglio attivo |
| `.bsheet` | Calc | Sì | Sì | JSON nativo senza perdita di dati |
| `.pptx` | Slides | Sì | Sì | Master, layout, tema, 16:9, forme di testo DrawingML |
| `.bslides` | Slides | Sì | Sì | JSON nativo senza perdita di dati |

I formati binari legacy (`.doc`, `.xls`, `.ppt`) e gli archivi crittografati non sono supportati. La matrice completa funzionalità per funzionalità si trova in [docs/COMPATIBILITY.md](../COMPATIBILITY.md).

---

## Documentazione

| Documento | Contenuti |
|---|---|
| [Guida utente](../USER_GUIDE.md) | Tour degli studi, riferimento delle formule, scorciatoie, esempi di CLI, risoluzione dei problemi |
| [Architettura](../ARCHITECTURE.md) | Livelli, mappa dei moduli, pipeline OOXML/PDF, bootstrap di Windows, punti di estensione |
| [Matrice di compatibilità](../COMPATIBILITY.md) | Stato di importazione/esportazione/preservazione per ogni formato e funzionalità |
| [Contribuire](../../CONTRIBUTING.md) | Configurazione dello sviluppo, convenzioni di codice, gate di qualità, processo di rilascio |
| [Changelog](../../CHANGELOG.md) | Cronologia delle release nel formato Keep a Changelog |
| [Politica di sicurezza](../../SECURITY.md) | Versioni supportate e segnalazione privata delle vulnerabilità |
| [Assistenza](../../SUPPORT.md) | Dove porre domande e segnalare problemi |
| [Codice di condotta](../../CODE_OF_CONDUCT.md) | Attese della comunità (Contributor Covenant 2.1) |

---

## Ambito e limitazioni

Blood Office è un'applicazione nativa consistente, non un clone di Microsoft Office completo in tutte le funzionalità. Confini intenzionali dei modelli e dei codec attuali:

- **Writer:** la formattazione è memorizzata per paragrafo (uno stile, flag grassetto/corsivo/sottolineato, dimensione e colore); le tabelle memorizzano un flag grassetto/allineamento per cella. Immagini mobili, intestazioni/piè di pagina, note a piè di pagina, modifiche tracciate e caratteri incorporati non sopravvivono ai roundtrip; i run in linea dei file `.docx` esterni vengono appiattiti all'importazione.
- **Calc:** le formule vengono valutate per cella su richiesta, con una protezione sulla profondità dei cicli; le regole di formattazione condizionale persistono nel formato nativo `.bsheet`, ma non ancora nelle esportazioni `.xlsx`. I riferimenti tra fogli, i nomi definiti, le tabelle pivot, i grafici e le macro non sono implementati. La larghezza delle colonne è fissa sullo schermo.
- **Slides:** le diapositive sono strutturate attorno a segnaposto di testo, note del relatore, sfondi ed evidenziazioni; forme libere, contenuti multimediali incorporati e animazioni sono fuori ambito, e le note del relatore non vengono scritte nel `.pptx`.
- **Piattaforma:** Blood stesso è in pre-alpha e `ui` su Windows è sperimentale upstream (D3D12 + DirectWrite).

---

## Contribuire

Issue e pull request sono benvenute. Inizia da [CONTRIBUTING.md](../../CONTRIBUTING.md), usa i moduli delle issue per le segnalazioni di bug e le richieste di funzionalità ed esegui i gate di qualità elencati prima di aprire una pull request. I problemi di sicurezza devono seguire [SECURITY.md](../../SECURITY.md).

## Star History

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="../assets/star-history-dark.png">
    <source media="(prefers-color-scheme: light)" srcset="../assets/star-history-light.png">
    <img src="../assets/star-history-dark.png" width="1200" alt="Blood Office GitHub star history">
  </picture>
</p>

---

## Licenza e crediti

[Licenza MIT](../../LICENSE).

Realizzato per l'ecosistema del linguaggio [Blood](https://github.com/anomalyco/blood) (Blood è distribuito con licenza MIT, `anomalyco/blood`, compilatore e pacchetti `v0.0.30`). Usa i pacchetti runtime ufficiali di Blood `ui`, `ui.app`, `ui.desktop`, `zip` e `xml`, oltre al pacchetto `pdf` per la verifica nei test.
