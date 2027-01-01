<div align="center">

<img src="../../assets/icon/blood-office.png" width="120" height="120" alt="Ikona Blood Office">

# Blood Office

[![CI](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml/badge.svg?branch=main)](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml)
[![Vydání](../assets/badges/release.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Windows](../assets/badges/windows.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Linux](../assets/badges/linux.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![macOS](../assets/badges/macos.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Stažení](../assets/badges/downloads.svg)](https://github.com/saboorsarem/Blood-Office/releases)
[![hvězdy](../assets/badges/stars.svg)](https://github.com/saboorsarem/Blood-Office/stargazers)
[![Licence: MIT](../assets/badges/license.svg)](../../LICENSE)
[![Blood 0.0.30](../assets/badges/blood.svg)](https://github.com/anomalyco/blood)
[![Stránka projektu](../assets/badges/site.svg)](https://saboorsarem.com)
[![Featured on blood.so](../assets/badges/bloodso.svg)](https://blood.so/)

**Nativní kancelářský balík pro desktop — Writer, Calc a Slides — napsaný v programovacím jazyce [Blood](https://github.com/anomalyco/blood).**

</div>

## Přepínač jazyků

<a href="../../README.md">English</a> · <a href="README.es.md">Español</a> · <a href="README.pt.md">Português</a> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <strong>Čeština</strong> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a> · <a href="README.prs.md">دری</a>

<p align="center">
  <a href="https://x.com/saborsarem"><img src="../assets/badges/x-follow-us.svg" alt="Sledujte nás na X"></a>
</p>

Blood Office provozuje tři plná studia dokumentů v jednom okně s akcelerací GPU, postavená na vlastních balíčcích Blood `ui` / `ui.app` / `ui.desktop` (Win32 + Direct3D 12 + DirectWrite ve Windows). Modely dokumentů, formulový engine tabulkového kalkulátoru, kodeky OpenXML, podpora CSV/Markdown i zapisovač PDF 1.4 jsou čisté zdrojové soubory Blood — žádný Electron, žádný prohlížečový engine, žádné prostředí C# ani Python v aplikaci.

> **Stav jazyka:** Blood je ve fázi pre-alpha. Blood Office pinnuje kompilátor i balíčky na verzi **`0.0.30`** v `package.blood` a `package.lock`.


---

## Obsah

- [Snímky obrazovky](#snímky-obrazovky)
- [Studia](#studia)
- [Stažení a rychlý start](#stažení-a-rychlý-start)
- [Rozhraní příkazové řádky](#rozhraní-příkazové-řádky)
- [Sestavení ze zdrojů](#sestavení-ze-zdrojů)
- [Testování a ověření](#testování-a-ověření)
- [Architektura](#architektura)
- [Podpora formátů](#podpora-formátů)
- [Dokumentace](#dokumentace)
- [Rozsah a omezení](#rozsah-a-omezení)
- [Jak přispět](#jak-přispět)
- [Star History](#star-history)
- [Licence a zásluhy](#licence-a-zásluhy)

---

## Snímky obrazovky

Vykresleno nativním pipeline Blood Office na Direct3D 12 + DirectWrite (okno 1440×900, měřítko 2×):

| Writer | Calc |
|---|---|
| ![Blood Office Writer](../screenshots/writer.png) | ![Blood Office Calc](../screenshots/calc.png) |

| Slides | Režim Present |
|---|---|
| ![Blood Office Slides](../screenshots/slides.png) | ![Blood Office, režim Present](../screenshots/present.png) |

---

## Studia

### Writer — `src/model.blood`, `src/docx.blood`, `src/pdfout.blood`

- Styly odstavců (Normal, Title, Subtitle, Heading 1–3, Quote, Code), zarovnání (vlevo, na střed, vpravo, do bloku), tučné, kurzíva, podtržení, velikost písma, barvy textu, odrážky a číslované seznamy.
- Přímá úprava na stránce, navigátor osnovy dokumentu, hledání a nahrazení, živé statistiky slov/znaků/odstavců/stran.
- Tabulky s upravitelnými řádky a sloupci, přepínačem řádku záhlaví, tučným písmem a zarovnáním pro jednotlivé buňky a výběrem buněk; exportují se jako skutečné tabule Word, vykreslují se jako mřížky v PDF a přenášejí se obousměrně přes pipe tabulky Markdown.
- Čte a zapisuje **`.docx` (WordprocessingML)** s pojmenovanými styly, definicemi číslování, vlastnostmi run a vlastnostmi dokumentu; dále **Markdown**, prostý text, nativní **`.bdoc`** a export vícestránkového **PDF 1.4** (fonty Type1 Helvetica/Courier, kódování WinAnsi, tabulka xref, čísla stránek).

### Calc — `src/calc_model.blood`, `src/formula.blood`, `src/xlsx.blood`, `src/csvcodec.blood`

- Sešity s více listy a kartami listů (přidání, přejmenování, odebrání, přepnutí), vkládání/mazání řádků, řazení s ohledem na čísla, AutoSum, tučné, výplně, zarovnání a pět číselných formátů.
- Lišta vzorců s výsledky v reálném čase, navigace šipkami, výběr kliknutím a rekurzivní sestupný engine vzorců pokrývající odkazy (`A1`, `$B$2`), rozsahy, aritmetiku, `%`, porovnání, řetězení `&` a více než 30 funkcí (`SUM`, `AVERAGE`, `IF`, `IFERROR`, `AND`, `OR`, `NOT`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `ROUND`, `MOD`, `POWER`, `SQRT`, `CONCAT`, `LEFT`, `RIGHT`, `MID`, `FIND`, `SEARCH`, `SUBSTITUTE`, `VALUE`, `ISNUMBER`, `ISTEXT`, …) s ošetřením chyb `#DIV/0!`, `#NAME?`, `#REF!`, `#CYCLE!`, `#NUM!` a `#VALUE!`.
- Pravidla podmíněného formátování pro každý sloupec (větší / menší / rovno číslu, s výběrem barvy), která zvýrazňují odpovídající buňky podle jejich vyhodnocené hodnoty; pravidla se ukládají v nativním formátu `.bsheet`.
- Čte a zapisuje **`.xlsx` (SpreadsheetML)** se sdílenými řetězci, buňkami vzorců včetně uložených výsledků, částmi více listů a obousměrným přenosem stylů (`numFmt`, zarovnání, tučné); dále **CSV/TSV** (uvozovky dle RFC 4180, víceřádková pole, zacházení s BOM) a nativní **`.bsheet`**.

### Slides — `src/slides_model.blood`, `src/pptx.blood`

- Šest rozložení (Title Slide, Title + Content, Two Column, Section, Quote, Blank), pět přednastavených motivů, poznámky řečníka, kolej slajdů s vkládáním/duplikováním/mazáním/přesunem a úprava přímo na plátně 16:9.
- Režim **Present** na celou obrazovku s navigací klávesnicí (`←` `→` `Enter` `PageUp` `PageDown` `Esc`).
- Čte a zapisuje **`.pptx` (PresentationML)** s předlohou slajdů, rozložením, motivem, velikostí slajdu 16:9, textovými tvary a odrážkami DrawingML, barvami citlivými na kontrast a plnými pozadími; dále nativní **`.bslides`**.

### Sdílený shell — `src/gui.blood`, `src/app_state.blood`, `src/app_files.blood`, `src/cli.blood`

- Všechny tři dokumenty zůstávají otevřené současně; přepínání Writer / Calc / Slides nikdy nevyhodí rozpracovanou práci.
- Tlačítka Undo / Redo v horní liště, samostatná historie undo/redo pro každé studio, nativní dialogy Win32 Open/Save přes `ui.desktop`, zkratky (`Ctrl+S`, `Ctrl+Shift+S`, `Ctrl+O`, `Ctrl+N`, `Ctrl+Z`, `Ctrl+Y`, `Esc`), stavový řádek, modální dialogy, úvodní šablony a dávková konverze přes CLI.
- Nativní ikona aplikace (průhledný zaoblený čtverec — logo Blood Office) vestavěná jako prostředek ikon Windows a aplikovaná za běhu na okno, hlavní panel a přepínač Alt+Tab.

---

## Stažení a rychlý start

### Předpřipravené sestavení pro Windows

1. Stáhněte si **`blood-office-windows-x86_64.zip`** z [nejnovějšího vydání](https://github.com/saboorsarem/Blood-Office/releases/latest).
2. Volitelně jej ověřte proti `SHA256SUMS.txt` ze stejného vydání:

   ```powershell
   certutil -hashfile blood-office-windows-x86_64.zip SHA256
   ```

3. Rozbalte archiv a spusťte `blood-office.exe`. Balíček obsahuje `README.md`, `LICENSE`, `CHANGELOG.md` a vzorové dokumenty.

**Požadavky:** Windows 10/11 x86-64 s Direct3D 12 — stačí hardwarová GPU i zabudovaný softwarový adaptér WARP.

---

## Rozhraní příkazové řádky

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

| Studio | Vstupní formáty konverze | Výstupní formáty konverze |
|---|---|---|
| Writer | `.docx`, `.md`, `.markdown`, `.txt`, `.bdoc` | `.docx`, `.pdf`, `.md`, `.txt`, `.bdoc` |
| Calc | `.xlsx`, `.csv`, `.tsv`, `.bsheet` | `.xlsx`, `.csv`, `.tsv`, `.bsheet` |
| Slides | `.pptx`, `.bslides` | `.pptx`, `.bslides` |

Návratové kódy: `0` úspěch, `1` chyba konverze nebo vstupu/výstupu, `2` neplatné použití. Příklady a pracovní postupy najdete v [Uživatelské příručce](../USER_GUIDE.md).

---

## Sestavení ze zdrojů

Správce balíčků Blood stahuje `ui`, `ui.app`, `ui.desktop`, `zip` a `xml` z `anomalyco/blood` ve značce `v0.0.30` (`source: .Blood`, uzamčeno v `package.lock`). `pdf` je závislost jen pro testy, používaná ke zkřížové kontrole exportovaných PDF.

### Windows — Visual Studio C++ Build Tools (standardní postup)

Otevřete **x64 Native Tools Command Prompt for VS 2022** s Clang 16+ a `lld-link.exe` v `PATH`:

```bat
blood pkg lock
blood check
blood lint src/
blood test --engine vm --all-reaching
blood build office.main -o blood-office.exe
blood-office.exe
```

### Windows — samostatné LLVM + Windows SDK (bez CRT z Visual Studio)

Pokud má vaše stroje Clang/LLVM a Windows 10/11 SDK, ale nemá hlavičky CRT MSVC ani importní knihovny, použijte samostatný bootstrap v `build-support/win/` a `scripts/windows_toolchain.py`:

```sh
python scripts/windows_toolchain.py setup     # build CRT import/startup libs into .blood-win/crt-libs
python scripts/windows_toolchain.py check     # blood check --all-errors
python scripts/windows_toolchain.py lint src/
python scripts/windows_toolchain.py test      # blood test --engine vm --all-reaching
python scripts/windows_toolchain.py build     # native office.main -> .blood-win/blood-office.exe (+ PE TLS fixup)
python scripts/windows_toolchain.py run -- --write-samples examples
```

Bootstrap poskytuje shims hlaviček CRT (včetně `intrin.h`, který přeposílá na vlastní `immintrin.h` od Clang, aby `wchar.h` ze SDK 26100 viděl typy AVX2 bez hlaviček inline assembleru MSVC), `mainCRTStartup`, který spouští inicializátory `.CRT$XCA`…`.CRT$XCZ`, skutečný stránky kontrolující `__chkstk`, kotvy TLS, stub `wmemchr` pro volací místa `dllimport` ucrt 26100, čisté importní knihovny generované z exportů systémových DLL a PE opravu po linkování, která míří `_tls_used` na hranice slinkovaného `.tls`. Skript také instaluje shims hlaviček uvnitř stromu resource hlaviček Clang a sestaví malý spouštěč bez CRT (`scripts/cc_include_shim.c`), který je vkládá přes `-I` před skenování C externích balíčků Blood. CI na `windows-latest` používá tentýž postup `python scripts/windows_toolchain.py build -o blood-office.exe`. Obálky PowerShell jsou k dispozici jako `scripts/build-windows.ps1` a `scripts/test-windows.ps1`. Technické odůvodnění najdete v [docs/ARCHITECTURE.md](../ARCHITECTURE.md#5-windows-native-bootstrap).

Ikona spustitelného souboru a runtime pomocník ikony okna jsou součástí samotného balíčku: `package.blood` linkuje `assets/icon/blood-office.res.lib` (kompilovaný z `blood-office.rc` + `blood-office.ico`) a kompiluje `build-support/icon/window_icon.c`. Po změně loga regenerujte ICO, resource soubor a webové brandování přes `python scripts/build_icon_res.py --web`.

### macOS a Linux

Použijte standardní postup Blood (`blood pkg lock && blood test --engine vm --all-reaching && blood build office.main -o blood-office`) s požadavky upstream `pkg/ui`:

- **macOS 15+ Apple Silicon:** Xcode Command Line Tools 16.3+.
- **Linux x86-64:** Clang 19+, ovladač Vulkan, `wgpu-native` v29 a vývojářské balíčky pro Wayland, XCB, xkbcommon, FreeType, HarfBuzz a Fontconfig.

Nativní dialogy souborů přes `ui.desktop` jsou implementovány ve Windows a macOS. V Linuxu vrací upstream `ui.desktop` pro dialogy `Unsupported`, takže tam použijte `--convert` a `--write-samples`.

---

## Testování a ověření

```sh
blood test --engine vm --all-reaching     # 30 unit, roundtrip, formula, codec, and state tests
blood lint src/                           # static lint (exit 0, no warnings)
python scripts/validate_samples.py <dir>  # independent parser validation of generated files
```

Co je ověřováno při každém pushi a pull requestu ([`.github/workflows/windows.yml`](../../.github/workflows/windows.yml)):

1. **Statická analýza:** `blood pkg lock`, `blood check` a `blood lint src/`.
2. **Testovací sada VM Blood (30 testů):** modely dokumentů, roundtripy Markdown/CSV/JSON, přechody stavů undo/redo a čistého GUI, precedence operací/funkce/cykly/ošetření chyb ve vzorcích a roundtripy encode→decode `.docx`/`.xlsx`/`.pptx`. Bajty exportovaných PDF jsou parsovány nezávislým balíčkem `pdf` od Blood.
3. **Nativní sestavení Windows:** kompilováno na `windows-latest` přes skutečný stack `ui` Blood, kontrolováno na vestavěnou ikonovou resource a vyzkoušeno kouřovým testem CLI (`--version`, `--help`, `--write-samples`, konverze a chybové návratové kódy).
4. **Nezávislé kontroly interoperability:** `scripts/validate_samples.py` otevírá vygenerované a zkonvertované soubory `.docx`, `.xlsx`, `.pptx`, `.pdf`, `.csv`, `.md` a nativní JSON pomocí `python-docx`, `openpyxl`, `python-pptx` a `pypdf` a ověřuje styly, číslování, vzorce, uložené hodnoty, číselné formáty, geometrii slajdů a extrahovaný text.
5. **Vizuální a okenní kontroly:** offscreen záznamy `--headless-render` (snímky obrazovky výše) a test životního cyklu Win32 pokrývající vytvoření okna, zachycení `PrintWindow` a čisté ukončení `WM_CLOSE`.

---

## Architektura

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

Čistá logika, kodeky a přechody stavů nedeklarují hostitelské `needs`, takže běží na engine VM Blood; I/O je omezen na shell (`gui.blood`, `app_files.blood`) a CLI. Diagramy vrstev, detaily pipeline OOXML/PDF, bootstrap TLS ve Windows a návrhové kompromisy popisuje [docs/ARCHITECTURE.md](../ARCHITECTURE.md).

---

## Podpora formátů

| Formát | Studio | Import | Export | Poznámky |
|---|---|---|---|---|
| `.docx` | Writer | Ano | Ano | Styly, číslování, zarovnání, vlastnosti run, základní vlastnosti, tabulky |
| `.pdf` | Writer | — | Ano | PDF 1.4, A4, fonty Type1 Helvetica/Courier, extrahovatelný text, mřížky tabulek |
| `.md`, `.txt` | Writer | Ano | Ano | Nadpisy, citáty, kódové bloky, seznamy, značky zvýraznění, pipe tabulky |
| `.html`, `.htm` | Writer | Ano | — | Nadpisy, odstavce, seznamy, citáty, entity a tabulky se stanou obsahem Writer |
| `.bdoc` | Writer | Ano | Ano | Nativní JSON bez ztrát |
| `.xlsx` | Calc | Ano | Ano | Sdílené řetězce, vzorce s uloženými hodnotami, styly, více listů |
| `.csv`, `.tsv` | Calc | Ano | Ano | Uvozování dle RFC 4180; export zapíše vyhodnocené hodnoty aktivního listu |
| `.bsheet` | Calc | Ano | Ano | Nativní JSON bez ztrát |
| `.pptx` | Slides | Ano | Ano | Předloha, rozložení, motiv, 16:9, textové tvary DrawingML |
| `.bslides` | Slides | Ano | Ano | Nativní JSON bez ztrát |

Starší binární formáty (`.doc`, `.xls`, `.ppt`) a šifrované archivy nejsou podporovány. Úplná matice po jednotlivých funkcích je v [docs/COMPATIBILITY.md](../COMPATIBILITY.md).

---

## Dokumentace

| Dokument | Obsah |
|---|---|
| [Uživatelská příručka](../USER_GUIDE.md) | Prohlídky studií, přehled vzorců, zkratky, příklady CLI, řešení problémů |
| [Architektura](../ARCHITECTURE.md) | Vrstvy, mapa modulů, pipeline OOXML/PDF, Windows bootstrap, rozšiřovací body |
| [Matice kompatibility](../COMPATIBILITY.md) | Stav importu/exportu/zachování pro každý formát a funkci |
| [Jak přispět](../../CONTRIBUTING.md) | Nastavení vývoje, konvence kódu, brány kvality, proces vydání |
| [Changelog](../../CHANGELOG.md) | Historie vydání ve formátu Keep a Changelog |
| [Bezpečnostní politika](../../SECURITY.md) | Podporované verze a soukromé hlášení zranitelností |
| [Podpora](../../SUPPORT.md) | Kde pokládat dotazy a hlásit problémy |
| [Kodex chování](../../CODE_OF_CONDUCT.md) | Očekávání komunity (Contributor Covenant 2.1) |

---

## Rozsah a omezení

Blood Office je značná nativní aplikace, nikoli funkčně kompletní klon Microsoft Office. Záměrné hranice současných modelů a kodeků:

- **Writer:** formátování je ukládáno po odstavci (jeden styl, příznak tučné/kurzíva/podtržení, velikost a barva); tabulky ukládají jeden příznak tučného písma/zarovnání na buňku. Plovoucí obrázky, záhlaví/zápatí, poznámky pod čarou, sledování změn a vložená písma se nepřenášejí obousměrně; inline runy z externích souborů `.docx` se při importu zplošťují.
- **Calc:** vzorce se vyhodnocují po buňce na vyžádání s hlídáním hloubky cyklů; pravidla podmíněného formátování se ukládají v nativním formátu `.bsheet`, zatím ne při exportu do `.xlsx`. Odkazy mezi listy, definované názvy, pivotní tabulky, grafy a makra nejsou implementovány. Šířky sloupců jsou na obrazovce pevné.
- **Slides:** slajdy jsou postaveny kolem textových zástupných polí, poznámek řečníka, pozadí a akcentů; volné tvary, vložená média a animace jsou mimo rozsah a poznámky řečníka se nezapisují do `.pptx`.
- **Platforma:** samotný Blood je pre-alpha a `ui` ve Windows je experimentální upstream (D3D12 + DirectWrite).

---

## Jak přispět

Issues a pull requesty jsou vítány. Začněte u [CONTRIBUTING.md](../../CONTRIBUTING.md), používejte issue formuláře pro hlášení chyb a žádosti o funkce a pusťte kód skrze tam uvedené brány kvality, než otevřete pull request. Bezpečnostní problémy řešte dle [SECURITY.md](../../SECURITY.md).

## Star History

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="../assets/star-history-dark.png">
    <source media="(prefers-color-scheme: light)" srcset="../assets/star-history-light.png">
    <img src="../assets/star-history-dark.png" width="1200" alt="Blood Office GitHub star history">
  </picture>
</p>

---

## Licence a zásluhy

[Licence MIT](../../LICENSE).

Vytvořeno pro ekosystém jazyka [Blood](https://github.com/anomalyco/blood) (Blood je licencován pod MIT, `anomalyco/blood`, kompilátor a balíčky `v0.0.30`). Používá oficiální runtime balíčky Blood `ui`, `ui.app`, `ui.desktop`, `zip` a `xml` a balíček `pdf` pro testovací ověření.
