<div align="center">

<img src="../../assets/icon/blood-office.png" width="120" height="120" alt="Blood Office-pictogram">

# Blood Office

[![CI](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml/badge.svg?branch=main)](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml)
[![Release](../assets/badges/release.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Windows](../assets/badges/windows.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Linux](../assets/badges/linux.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![macOS](../assets/badges/macos.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Downloads](../assets/badges/downloads.svg)](https://github.com/saboorsarem/Blood-Office/releases)
[![sterren](../assets/badges/stars.svg)](https://github.com/saboorsarem/Blood-Office/stargazers)
[![Licentie: MIT](../assets/badges/license.svg)](../../LICENSE)
[![Blood 0.0.30](../assets/badges/blood.svg)](https://github.com/anomalyco/blood)
[![Projectsite](../assets/badges/site.svg)](https://saboorsarem.com)
[![Featured on blood.so](../assets/badges/bloodso.svg)](https://blood.so/)

**Een native office-suite voor de desktop — Writer, Calc en Slides — geschreven in de programmeertaal [Blood](https://github.com/anomalyco/blood).**

</div>

## Taal

<strong>English</strong> · <a href="README.es.md">Español</a> · <a href="README.pt.md">Português</a> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <strong>Nederlands</strong> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a> · <a href="README.prs.md">دری</a>

<p align="center">
  <a href="https://x.com/saborsarem"><img src="../assets/badges/x-follow-us.svg" alt="Volg ons op X"></a>
</p>

Blood Office draait drie volledige documentstudio's binnen één GPU-versneld venster, bovenop de eigen `ui` / `ui.app` / `ui.desktop`-pakketten van Blood (Win32 + Direct3D 12 + DirectWrite op Windows). De documentmodellen, de formule-engine voor spreadsheets, de OpenXML-codecs, de CSV/Markdown-ondersteuning en de PDF 1.4-schrijver zijn pure Blood-bronbestanden — geen Electron, geen browserengine, geen C#- of Python-runtime in de app.

> **Status van de taal:** Blood is pre-alfa. Blood Office zet de compiler en de pakketten vast op **`0.0.30`** in `package.blood` en `package.lock`.


---

## Inhoudsopgave

- [Schermafbeeldingen](#schermafbeeldingen)
- [Studio's](#studios)
- [Download en snelstart](#download-en-snelstart)
- [Opdrachtregelinterface](#opdrachtregelinterface)
- [Bouwen vanuit de broncode](#bouwen-vanuit-de-broncode)
- [Testen en verificatie](#testen-en-verificatie)
- [Architectuur](#architectuur)
- [Ondersteunde formaten](#ondersteunde-formaten)
- [Documentatie](#documentatie)
- [Reikwijdte en beperkingen](#reikwijdte-en-beperkingen)
- [Bijdragen](#bijdragen)
- [Star History](#star-history)
- [Licentie en credits](#licentie-en-credits)

---

## Schermafbeeldingen

Gerenderd door de native Direct3D 12 + DirectWrite-pipeline van Blood Office (venster van 1440×900, schaal 2×):

| Writer | Calc |
|---|---|
| ![Blood Office Writer](../screenshots/writer.png) | ![Blood Office Calc](../screenshots/calc.png) |

| Slides | Present-modus |
|---|---|
| ![Blood Office Slides](../screenshots/slides.png) | ![Blood Office Present mode](../screenshots/present.png) |

---

## Studio's

### Writer — `src/model.blood`, `src/docx.blood`, `src/pdfout.blood`

- Alineastijlen (Normaal, Titel, Ondertitel, Kop 1–3, Citaat, Code), uitlijning (links, midden, rechts, uitgevuld), vet, cursief, onderstrepen, tekengrootte, tekstkleuren en lijsten met opsommingstekens en nummering.
- Direct bewerken op de pagina, een overzichtenavigator voor het document, zoeken en vervangen, en live statistieken van woorden/tekens/alinea's/pagina's.
- Tabellen met bewerkbare rijen en kolommen, een schakelaar voor een koprij, vet en uitlijning per cel en celselectie; ze worden geëxporteerd als echte Word-tabellen, verschijnen als rasters in de PDF en maken een roundtrip via Markdown-pijptabellen.
- Leest en schrijft **`.docx` (WordprocessingML)** met benoemde stijlen, nummeringsdefinities, runeigenschappen en documenteigenschappen; tevens **Markdown**, platte tekst, de native **`.bdoc`** en export naar **PDF 1.4** met meerdere pagina's (Helvetica/Courier Type1-lettertypen, WinAnsi-codering, xref-tabel, paginanummers).

### Calc — `src/calc_model.blood`, `src/formula.blood`, `src/xlsx.blood`, `src/csvcodec.blood`

- Werkboeken met meerdere werkbladen en bladtabbladen (toevoegen, hernoemen, verwijderen, wisselen), rijen invoegen/verwijderen, sorteren met nummerherkenning, AutoSom, vet, opvullingen, uitlijning en vijf getalnotaties.
- Formulebalk met live resultaten, navigatie met de pijltjestoetsen, selectie door te klikken, en een recursive-descent-formule-engine die verwijzingen (`A1`, `$B$2`), bereiken, rekenkunde, `%`, vergelijkingen en `&`-samenvoeging dekt, plus 30+ functies (`SUM`, `AVERAGE`, `IF`, `IFERROR`, `AND`, `OR`, `NOT`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `ROUND`, `MOD`, `POWER`, `SQRT`, `CONCAT`, `LEFT`, `RIGHT`, `MID`, `FIND`, `SEARCH`, `SUBSTITUTE`, `VALUE`, `ISNUMBER`, `ISTEXT`, …) met foutafhandeling van `#DIV/0!`, `#NAME?`, `#REF!`, `#CYCLE!`, `#NUM!` en `#VALUE!`.
- Regels voor voorwaardelijke opmaak per kolom (groter dan / kleiner dan / gelijk aan een getal, met een kleurenkiezer) die overeenkomende cellen markeren op basis van hun geëvalueerde waarde; regels blijven bewaard in het native `.bsheet`-formaat.
- Leest en schrijft **`.xlsx` (SpreadsheetML)** met gedeelde tekenreeksen, formulecellen plus gecachte resultaten, onderdelen voor meerdere werkbladen en stijl-roundtrip (`numFmt`, uitlijning, vet); tevens **CSV/TSV** (RFC 4180-quoting, velden over meerdere regels, BOM-afhandeling) en de native **`.bsheet`**.

### Slides — `src/slides_model.blood`, `src/pptx.blood`

- Zes lay-outs (Titeldia, Titel + Inhoud, Twee kolommen, Sectie, Citaat, Leeg), vijf themavoorinstellingen, sprekersnotities, een diarail met invoegen/dupliceren/verwijderen/herordenen en inline bewerken op een 16:9-canvas.
- **Present**-modus op volledig scherm met navigatie via het toetsenbord (`←` `→` `Enter` `PageUp` `PageDown` `Esc`).
- Leest en schrijft **`.pptx` (PresentationML)** met slide master, lay-out, thema, 16:9-diaformaat, DrawingML-tekstvormen en opsommingstekens, contrastbewuste kleuren en effen achtergronden; tevens de native **`.bslides`**.

### Gedeelde shell — `src/gui.blood`, `src/app_state.blood`, `src/app_files.blood`, `src/cli.blood`

- Alle drie de documenten blijven tegelijk open; schakelen tussen Writer / Calc / Slides gooit nooit werk weg.
- Knoppen voor ongedaan maken/opnieuw in de bovenbalk, een aparte undo/redo-geschiedenis per studio, native Win32-dialogen voor Openen/Opslaan via `ui.desktop`, sneltoetsen (`Ctrl+S`, `Ctrl+Shift+S`, `Ctrl+O`, `Ctrl+N`, `Ctrl+Z`, `Ctrl+Y`, `Esc`), een statusbalk, modale dialogen, startsjablonen en batchconversie via de CLI.
- Native applicatiepictogram (het transparante, afgeronde vierkante Blood Office-logo) ingebed als Windows-pictogramresource en tijdens runtime toegepast op het venster, de taakbalk en de Alt+Tab-switcher.

---

## Download en snelstart

### Voorgebouwde Windows-build

1. Download **`blood-office-windows-x86_64.zip`** via de [nieuwste release](https://github.com/saboorsarem/Blood-Office/releases/latest).
2. Verifieer het optioneel tegen `SHA256SUMS.txt` uit dezelfde release:

   ```powershell
   certutil -hashfile blood-office-windows-x86_64.zip SHA256
   ```

3. Pak het archief uit en start `blood-office.exe`. Het pakket bundelt `README.md`, `LICENSE`, `CHANGELOG.md` en voorbeelddocumenten.

**Vereisten:** Windows 10/11 x86-64 met Direct3D 12 — zowel een hardware-GPU als de ingebouwde WARP-softwareadapter werken.

---

## Opdrachtregelinterface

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

| Studio | Conversie-invoer | Conversie-uitvoer |
|---|---|---|
| Writer | `.docx`, `.md`, `.markdown`, `.txt`, `.bdoc` | `.docx`, `.pdf`, `.md`, `.txt`, `.bdoc` |
| Calc | `.xlsx`, `.csv`, `.tsv`, `.bsheet` | `.xlsx`, `.csv`, `.tsv`, `.bsheet` |
| Slides | `.pptx`, `.bslides` | `.pptx`, `.bslides` |

Exitcodes: `0` gelukt, `1` conversie- of I/O-fout, `2` onjuist gebruik. Zie de [Gebruikershandleiding](../USER_GUIDE.md) voor voorbeelden en werkwijzen.

---

## Bouwen vanuit de broncode

De pakketbeheerder van Blood haalt `ui`, `ui.app`, `ui.desktop`, `zip` en `xml` op van `anomalyco/blood` op tag `v0.0.30` (`source: .Blood`, vastgelegd in `package.lock`). `pdf` is een dependency die alleen voor tests dient en wordt gebruikt om geëxporteerde PDF's te controleren.

### Windows — Visual Studio C++ Build Tools (standaardproces)

Open een **x64 Native Tools Command Prompt voor VS 2022** met Clang 16+ en `lld-link.exe` op `PATH`:

```bat
blood pkg lock
blood check
blood lint src/
blood test --engine vm --all-reaching
blood build office.main -o blood-office.exe
blood-office.exe
```

### Windows — zelfstandige LLVM + Windows SDK (zonder Visual Studio CRT)

Als je machine Clang/LLVM en de Windows 10/11 SDK heeft, maar geen MSVC CRT-headers of importbibliotheken, gebruik dan de zelfvoorzienende bootstrap in `build-support/win/` en `scripts/windows_toolchain.py`:

```sh
python scripts/windows_toolchain.py setup     # build CRT import/startup libs into .blood-win/crt-libs
python scripts/windows_toolchain.py check     # blood check --all-errors
python scripts/windows_toolchain.py lint src/
python scripts/windows_toolchain.py test      # blood test --engine vm --all-reaching
python scripts/windows_toolchain.py build     # native office.main -> .blood-win/blood-office.exe (+ PE TLS fixup)
python scripts/windows_toolchain.py run -- --write-samples examples
```

De bootstrap levert CRT-header-shims (waaronder een `intrin.h` die doorstuurt naar Clangs eigen `immintrin.h`, zodat de `wchar.h` van SDK 26100 de AVX2-typen ziet zonder MSVC's inline-asm-headers), een `mainCRTStartup` die de initialisatoren `.CRT$XCA`…`.CRT$XCZ` uitvoert, een echte pagina-proberende `__chkstk`, TLS-ankers, een `wmemchr`-stub voor de ucrt 26100 `dllimport`-callsites, schone importbibliotheken gegenereerd uit de exports van systeem-DLL's, en een PE-fixup na het linken die `_tls_used` naar de grenzen van de gelinkte `.tls` wijst. Het script installeert de header-shims ook in de resource-include-boom van Clang en bouwt een kleine CRT-vrije launcher (`scripts/cc_include_shim.c`) die ze via `-I` vooraan plaatst vóór de C-scan van externe pakketten door Blood. CI op `windows-latest` gebruikt dezezelfde route `python scripts/windows_toolchain.py build -o blood-office.exe`. PowerShell-wrappers zijn beschikbaar als `scripts/build-windows.ps1` en `scripts/test-windows.ps1`. Zie [docs/ARCHITECTURE.md](../ARCHITECTURE.md#5-windows-native-bootstrap) voor de technische onderbouwing.

Het pictogram van het uitvoerbare bestand en de runtime-helper voor het vensterpictogram maken deel uit van het pakket zelf: `package.blood` linkt `assets/icon/blood-office.res.lib` (gecompileerd uit `blood-office.rc` + `blood-office.ico`) en compileert `build-support/icon/window_icon.c`. Na een logo-aanpassing genereer je de ICO, het resourcebestand en de webbranding opnieuw met `python scripts/build_icon_res.py --web`.

### macOS en Linux

Gebruik de standaard Blood-aanpak (`blood pkg lock && blood test --engine vm --all-reaching && blood build office.main -o blood-office`) met de vereisten van upstream `pkg/ui`:

- **macOS 15+ Apple Silicon:** Xcode Command Line Tools 16.3+.
- **Linux x86-64:** Clang 19+, een Vulkan-stuurprogramma, `wgpu-native` v29 en ontwikkelingspakketten voor Wayland, XCB, xkbcommon, FreeType, HarfBuzz en Fontconfig.

Native bestandsdialogen via `ui.desktop` zijn geïmplementeerd op Windows en macOS. Op Linux geeft upstream `ui.desktop` `Unsupported` terug voor dialogen; gebruik daar `--convert` en `--write-samples`.

---

## Testen en verificatie

```sh
blood test --engine vm --all-reaching     # 30 unit, roundtrip, formula, codec, and state tests
blood lint src/                           # static lint (exit 0, no warnings)
python scripts/validate_samples.py <dir>  # independent parser validation of generated files
```

Wat wordt er bij elke push en pull request geverifieerd ([`.github/workflows/windows.yml`](../../.github/workflows/windows.yml)):

1. **Statische analyse:** `blood pkg lock`, `blood check` en `blood lint src/`.
2. **Blood VM-testsuite (30 tests):** documentmodellen, Markdown/CSV/JSON-roundtrips, ongedaan maken/opnieuw en pure GUI-statetransities, formuleprecedentie/functies/kringverwijzingen/foutafhandeling, en `.docx`/`.xlsx`/`.pptx`-encode→decode-roundtrips. De bytes van geëxporteerde PDF's worden geparseerd door Bloods onafhankelijke `pdf`-pakket.
3. **Native Windows-build:** gecompileerd op `windows-latest` via de echte `ui`-stack van Blood, gecontroleerd op een ingebed pictogramresource en uitgeoefend door de CLI-rooktest (`--version`, `--help`, `--write-samples`, conversies en foutexitcodes).
4. **Onafhankelijke interoperabiliteitscontroles:** `scripts/validate_samples.py` opent de gegenereerde en geconverteerde `.docx`-, `.xlsx`-, `.pptx`-, `.pdf`-, `.csv`-, `.md`- en native JSON-bestanden met `python-docx`, `openpyxl`, `python-pptx` en `pypdf` en controleert stijlen, nummering, formules, gecachte waarden, getalnotaties, diageometrie en geëxtraheerde tekst.
5. **Visuele en venstercontroles:** offscreen `--headless-render`-captures (de schermafbeeldingen hierboven) en een Win32-levenscyclustest die venstercreatie, `PrintWindow`-capture en een nette `WM_CLOSE`-afsluiting dekt.

---

## Architectuur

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

Pure logica, codecs en statetransities declareren geen host-`needs`, dus ze draaien op de VM-engine van Blood; I/O is beperkt tot de shell (`gui.blood`, `app_files.blood`) en de CLI. Lees [docs/ARCHITECTURE.md](../ARCHITECTURE.md) voor laagdiagrammen, details van de OOXML/PDF-pipelines, de Windows-TLS-bootstrap en ontwerpafwegingen.

---

## Ondersteunde formaten

| Formaat | Studio | Importeren | Exporteren | Opmerkingen |
|---|---|---|---|---|
| `.docx` | Writer | Ja | Ja | Stijlen, nummering, uitlijning, runeigenschappen, basiseigenschappen, tabellen |
| `.pdf` | Writer | — | Ja | PDF 1.4, A4, Helvetica/Courier Type1-lettertypen, extraheerbare tekst, tabelrasters |
| `.md`, `.txt` | Writer | Ja | Ja | Koppen, citaten, codeblokken, lijsten, nadruktekens, pijptabellen |
| `.html`, `.htm` | Writer | Ja | — | Koppen, alinea's, lijsten, citaten, entiteiten en tabellen worden Writer-inhoud |
| `.bdoc` | Writer | Ja | Ja | Verliesvrij native JSON |
| `.xlsx` | Calc | Ja | Ja | Gedeelde tekenreeksen, formules met gecachte waarden, stijlen, meerdere werkbladen |
| `.csv`, `.tsv` | Calc | Ja | Ja | RFC 4180-quoting; de export schrijft de geëvalueerde waarden van het actieve werkblad |
| `.bsheet` | Calc | Ja | Ja | Verliesvrij native JSON |
| `.pptx` | Slides | Ja | Ja | Master, lay-out, thema, 16:9, DrawingML-tekstvormen |
| `.bslides` | Slides | Ja | Ja | Verliesvrij native JSON |

Oudere binaire formaten (`.doc`, `.xls`, `.ppt`) en versleutelde archieven worden niet ondersteund. De volledige matrix per functie staat in [docs/COMPATIBILITY.md](../COMPATIBILITY.md).

---

## Documentatie

| Document | Inhoud |
|---|---|
| [Gebruikershandleiding](../USER_GUIDE.md) | Rondleidingen door de studio's, formuleverwijzing, sneltoetsen, CLI-voorbeelden, probleemoplossing |
| [Architectuur](../ARCHITECTURE.md) | Lagen, moduleoverzicht, OOXML/PDF-pipelines, Windows-bootstrap, uitbreidingspunten |
| [Compatibiliteitsmatrix](../COMPATIBILITY.md) | Status van import/export/bewaring voor elk formaat en elke functie |
| [Bijdragen](../../CONTRIBUTING.md) | Ontwikkelopzet, codeconventies, kwaliteitspoorten, releaseproces |
| [Wijzigingslogboek](../../CHANGELOG.md) | Releasegeschiedenis in Keep a Changelog-formaat |
| [Beveiligingsbeleid](../../SECURITY.md) | Ondersteunde versies en vertrouwelijke melding van kwetsbaarheden |
| [Ondersteuning](../../SUPPORT.md) | Waar je vragen kunt stellen en problemen kunt melden |
| [Gedragscode](../../CODE_OF_CONDUCT.md) | Verwachtingen voor de community (Contributor Covenant 2.1) |

---

## Reikwijdte en beperkingen

Blood Office is een omvangrijke native applicatie, geen kloon van Microsoft Office met volledige functionaliteit. Bewuste begrenzing van de huidige modellen en codecs:

- **Writer:** opmaak wordt per alinea opgeslagen (één stijl, vlaggen voor vet/cursief/onderstrepen, grootte en kleur); tabellen slaan per cel één vlag voor vet/uitlijning op. Zwevende afbeeldingen, kop- en voetteksten, voetnoten, bijgehouden wijzigingen en ingebedde lettertypen worden niet heen-en-weer geconverteerd; inline runs uit externe `.docx`-bestanden worden bij het importeren afgevlakt.
- **Calc:** formules worden per cel op verzoek geëvalueerd, met een beveiliging tegen te diepe kringverwijzingen; regels voor voorwaardelijke opmaak blijven bewaard in het native `.bsheet`-formaat, maar nog niet in `.xlsx`-exports. Verwijzingen tussen werkbladen, gedefinieerde namen, draaitabellen, grafieken en macro's zijn niet geïmplementeerd. Kolombreedtes zijn op het scherm vast.
- **Slides:** dia's zijn opgebouwd rond tekst-placeholders, sprekersnotities, achtergronden en accenten; vrij vormgegeven vormen, ingebedde media en animaties vallen buiten het bereik, en sprekersnotities worden niet in `.pptx` weggeschreven.
- **Platform:** Blood zelf is pre-alfa, en `ui` op Windows is upstream experimenteel (D3D12 + DirectWrite).

---

## Bijdragen

Issues en pull requests zijn welkom. Begin bij [CONTRIBUTING.md](../../CONTRIBUTING.md), gebruik de issueformulieren voor bugrapporten en functieverzoeken, en draai de kwaliteitspoorten die daar staan voordat je een pull request opent. Beveiligingsissues volgen [SECURITY.md](../../SECURITY.md).

## Star History

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="../assets/star-history-dark.png">
    <source media="(prefers-color-scheme: light)" srcset="../assets/star-history-light.png">
    <img src="../assets/star-history-dark.png" width="1200" alt="Blood Office GitHub star history">
  </picture>
</p>

---

## Licentie en credits

[MIT-licentie](../../LICENSE).

Gebouwd voor het ecosysteem van de programmeertaal [Blood](https://github.com/anomalyco/blood) (Blood valt onder de MIT-licentie, `anomalyco/blood`, compiler en pakketten `v0.0.30`). Maakt gebruik van Bloods officiële runtimepakketten `ui`, `ui.app`, `ui.desktop`, `zip` en `xml`, en van het `pdf`-pakket voor testverificatie.
