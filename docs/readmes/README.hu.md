<div align="center">

<img src="../../assets/icon/blood-office.png" width="120" height="120" alt="Blood Office ikon">

# Blood Office

[![CI](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml/badge.svg?branch=main)](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml)
[![Kiadás](../assets/badges/release.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Windows](../assets/badges/windows.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Linux](../assets/badges/linux.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![macOS](../assets/badges/macos.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Letöltések](../assets/badges/downloads.svg)](https://github.com/saboorsarem/Blood-Office/releases)
[![csillagok](../assets/badges/stars.svg)](https://github.com/saboorsarem/Blood-Office/stargazers)
[![Licenc: MIT](../assets/badges/license.svg)](../../LICENSE)
[![Blood 0.0.30](../assets/badges/blood.svg)](https://github.com/anomalyco/blood)
[![Projektoldal](../assets/badges/site.svg)](https://saboorsarem.com)
[![Featured on blood.so](../assets/badges/bloodso.svg)](https://blood.so/)

**Natív asztali irodai csomag — Writer, Calc és Slides —, amely a [Blood](https://github.com/anomalyco/blood) programozási nyelven készült.**

</div>

## Nyelvválasztó

<a href="../../README.md">English</a> · <a href="README.es.md">Español</a> · <a href="README.pt.md">Português</a> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <strong>Magyar</strong> · <a href="README.prs.md">دری</a>

<p align="center">
  <a href="https://x.com/saborsarem"><img src="../assets/badges/x-follow-us.svg" alt="Kövess minket az X-en"></a>
</p>

A Blood Office három teljes dokumentumstúdiót futtat egy GPU-gyorsított ablakban, a Blood saját `ui` / `ui.app` / `ui.desktop` csomagjaira építve (Win32 + Direct3D 12 + DirectWrite Windowson). A dokumentummodellek, a táblázat képletmotorja, az OpenXML kodekek, a CSV/Markdown támogatás és a PDF 1.4 író tisztán Blood forrásfájlok — nincs Electron, nincs böngészőmotor, nincs C# vagy Python futtatókörnyezet az alkalmazásban.

> **A nyelv állapota:** a Blood pre-alpha. A Blood Office a fordítót és a csomagokat **`0.0.30`** verzióra rögzíti a `package.blood`-ban és a `package.lock`-ban.


---

## Tartalomjegyzék

- [Képernyőképek](#képernyőképek)
- [Stúdiók](#stúdiók)
- [Letöltés és gyors kezdés](#letöltés-és-gyors-kezdés)
- [Parancssori felület](#parancssori-felület)
- [Fordítás forráskódból](#fordítás-forráskódból)
- [Tesztelés és ellenőrzés](#tesztelés-és-ellenőrzés)
- [Architektúra](#architektúra)
- [Formátumtámogatás](#formátumtámogatás)
- [Dokumentáció](#dokumentáció)
- [Hatókör és korlátok](#hatókör-és-korlátok)
- [Közreműködés](#közreműködés)
- [Star History](#star-history)
- [Licenc és köszönet](#licenc-és-köszönet)

---

## Képernyőképek

A Blood Office natív Direct3D 12 + DirectWrite láncán renderelve (1440×900-as ablak, 2× skála):

| Writer | Calc |
|---|---|
| ![Blood Office Writer](../screenshots/writer.png) | ![Blood Office Calc](../screenshots/calc.png) |

| Slides | Present mód |
|---|---|
| ![Blood Office Slides](../screenshots/slides.png) | ![Blood Office Present mód](../screenshots/present.png) |

---

## Stúdiók

### Writer — `src/model.blood`, `src/docx.blood`, `src/pdfout.blood`

- Bekezdésstílusok (Normal, Title, Subtitle, Heading 1–3, Quote, Code), igazítás (balra, középre, jobbra, sorkizárt), félkövér, dőlt, aláhúzott, betűméret, színek, felsorolásos és számozott listák.
- Közvetlen szerkesztés az oldalon, dokumentumvázlat-navigátor, keresés és csere, élő szó/karakter/bekezdés/oldal statisztika.
- Szerkeszthető sorokkal és oszlopokkal rendelkező táblázatok, fejlécsor-kapcsoló, cellánkénti félkövér és igazítás, valamint cellakijelölés; valódi Word-táblázatokként exportálódnak, rácsokként jelennek meg a PDF-ben, és Markdown pipe-táblázatokon keresztül mennek át oda-vissza.
- Olvassa és írja a **`.docx` (WordprocessingML)** formátumot nevesített stílusokkal, számozási definíciókkal, run tulajdonságokkal és dokumentumtulajdonságokkal; emellett **Markdown**, egyszerű szöveg, natív **`.bdoc`** és többoldalas **PDF 1.4** export (Helvetica/Courier Type1 betűtípusok, WinAnsi kódolás, xref tábla, oldalszámok).

### Calc — `src/calc_model.blood`, `src/formula.blood`, `src/xlsx.blood`, `src/csvcodec.blood`

- Több munkalapos munkafüzetek munkalap-fülekkel (hozzáadás, átnevezés, eltávolítás, váltás), sor beszúrás/törlés, számközpontú rendezés, AutoSum, félkövér, kitöltések, igazítás és öt számformátum.
- Képletsáv élő eredményekkel, nyilakkal történő navigálás, kattintásos kijelölés és rekurzív lemenő képletmotor, amely referenciákat (`A1`, `$B$2`), tartományokat, aritmetikát, `%`-ot, összehasonlításokat, `&` összefűzést és 30+ függvényt fed le (`SUM`, `AVERAGE`, `IF`, `IFERROR`, `AND`, `OR`, `NOT`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `ROUND`, `MOD`, `POWER`, `SQRT`, `CONCAT`, `LEFT`, `RIGHT`, `MID`, `FIND`, `SEARCH`, `SUBSTITUTE`, `VALUE`, `ISNUMBER`, `ISTEXT`, …), a `#DIV/0!`, `#NAME?`, `#REF!`, `#CYCLE!`, `#NUM!` és `#VALUE!` hibakezeléssel.
- Oszloponkénti feltételes formázási szabályok (nagyobb / kisebb / egyenlő egy számmal, színválasztóval), amelyek a kiértékelt értékük alapján emelik ki a megfelelő cellákat; a szabályok a natív `.bsheet` formátumban tárolódnak.
- Olvassa és írja a **`.xlsx` (SpreadsheetML)** formátumot megosztott szövegekkel, gyorsítótárazott eredményű képletcellákkal, több munkalapos részekkel és stílus oda-vissza átvitelével (`numFmt`, igazítás, félkövér); emellett **CSV/TSV** (RFC 4180 idézés, több soros mezők, BOM kezelés) és natív **`.bsheet`**.

### Slides — `src/slides_model.blood`, `src/pptx.blood`

- Hat elrendezés (Title Slide, Title + Content, Two Column, Section, Quote, Blank), öt témapreset, előadói jegyzetek, diasín beszúrással/duplikálással/törléssel/átrendezéssel és inline szerkesztés egy 16:9 vászonon.
- Teljes képernyős **Present** mód billentyűs navigációval (`←` `→` `Enter` `PageUp` `PageDown` `Esc`).
- Olvassa és írja a **`.pptx` (PresentationML)** formátumot diamesterrel, elrendezéssel, témával, 16:9 diamérettel, DrawingML szövegalakzatokkal és felsorolásokkal, kontraszttudatos színekkel és egyszínű háttérrel; emellett natív **`.bslides`**.

### Közös héj — `src/gui.blood`, `src/app_state.blood`, `src/app_files.blood`, `src/cli.blood`

- Mindhárom dokumentum egyszerre marad nyitva; a Writer / Calc / Slides váltás sosem dobja el a munkát.
- Undo / Redo gombok a felső keretben, külön undo/redo előzmény stúdiónként, natív Win32 Open/Save párbeszédpanelek a `ui.desktop`-on keresztül, gyorsbillentyűk (`Ctrl+S`, `Ctrl+Shift+S`, `Ctrl+O`, `Ctrl+N`, `Ctrl+Z`, `Ctrl+Y`, `Esc`), állapotsáv, modális párbeszédpanelek, kezdősablonok és kötegelt CLI-konverzió.
- Natív alkalmazásikon (az átlátszó, lekerekített sarkú négyzetes Blood Office logó), amelyet Windows ikonerőforrásként ágyaznak be, és futásidőben az ablakra, a tálcára és az Alt+Tab váltóra alkalmaznak.

---

## Letöltés és gyors kezdés

### Előre elkészített Windows-verzió

1. Töltse le a **`blood-office-windows-x86_64.zip`** fájlt a [legfrissebb kiadásból](https://github.com/saboorsarem/Blood-Office/releases/latest).
2. Opcionálisan ellenőrizze a `SHA256SUMS.txt` fájllal ugyanabból a kiadásból:

   ```powershell
   certutil -hashfile blood-office-windows-x86_64.zip SHA256
   ```

3. Csomagolja ki az archívumot, és futtassa a `blood-office.exe` fájlt. A csomag tartalmazza a `README.md`, `LICENSE`, `CHANGELOG.md` fájlokat és mintadokumentumokat.

**Követelmények:** Windows 10/11 x86-64 Direct3D 12-vel — a hardveres GPU és a beépített WARP szoftveres adapter egyaránt működik.

---

## Parancssori felület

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

| Stúdió | Konverziós bemenetek | Konverziós kimenetek |
|---|---|---|
| Writer | `.docx`, `.md`, `.markdown`, `.txt`, `.bdoc` | `.docx`, `.pdf`, `.md`, `.txt`, `.bdoc` |
| Calc | `.xlsx`, `.csv`, `.tsv`, `.bsheet` | `.xlsx`, `.csv`, `.tsv`, `.bsheet` |
| Slides | `.pptx`, `.bslides` | `.pptx`, `.bslides` |

Kilépési kódok: `0` siker, `1` konverziós vagy I/O hiba, `2` érvénytelen használat. Példákért és munkafolyamatokért lásd a [Felhasználói útmutatót](../USER_GUIDE.md).

---

## Fordítás forráskódból

A Blood csomagkezelője a `ui`, `ui.app`, `ui.desktop`, `zip` és `xml` csomagokat az `anomalyco/blood` repóból tölti, a `v0.0.30` tagen (`source: .Blood`, rögzítve a `package.lock`-ban). A `pdf` csak teszt függőség, az exportált PDF-ek keresztellenőrzésére szolgál.

### Windows — Visual Studio C++ Build Tools (szokásos folyamat)

Nyisson egy **x64 Native Tools Command Prompt for VS 2022** konzolt Clang 16+ verzióval és a `lld-link.exe`-vel a `PATH`-on:

```bat
blood pkg lock
blood check
blood lint src/
blood test --engine vm --all-reaching
blood build office.main -o blood-office.exe
blood-office.exe
```

### Windows — önálló LLVM + Windows SDK (Visual Studio CRT nélkül)

Ha a gépén van Clang/LLVM és a Windows 10/11 SDK, de nincsenek MSVC CRT fejlécek vagy importkönyvtárak, használja az önálló bootstrapot a `build-support/win/` mappában és a `scripts/windows_toolchain.py` fájlban:

```sh
python scripts/windows_toolchain.py setup     # build CRT import/startup libs into .blood-win/crt-libs
python scripts/windows_toolchain.py check     # blood check --all-errors
python scripts/windows_toolchain.py lint src/
python scripts/windows_toolchain.py test      # blood test --engine vm --all-reaching
python scripts/windows_toolchain.py build     # native office.main -> .blood-win/blood-office.exe (+ PE TLS fixup)
python scripts/windows_toolchain.py run -- --write-samples examples
```

A bootstrap CRT fejléc-shimeket ad (beleértve egy `intrin.h`-t, amely a Clang saját `immintrin.h`-jára továbbít, hogy az SDK 26100 `wchar.h`-ja AVX2 típusokat lásson MSVC inline asm fejlécek nélkül), egy `mainCRTStartup`-ot, amely lefuttatja a `.CRT$XCA`…`.CRT$XCZ` inicializálókat, egy valódi lapellenőrző `__chkstk`-ot, TLS horgonyokat, egy `wmemchr` stubot az ucrt 26100 `dllimport` hívási helyeihez, tiszta importkönyvtárakat a rendszer DLL exportjaiból generálva, valamint egy link utáni PE-javítást, amely a `_tls_used`-ot a linkelt `.tls` határvonalaira irányítja. A szkript a fejléc-shimeket a Clang resource include fájában is telepíti, és összeállít egy kis CRT-mentes indítót (`scripts/cc_include_shim.c`), amely `-I`-vel előre fűzi őket a Blood külső csomagjainak C szkennelése előtt. A CI a `windows-latest`-en ugyanezt a `python scripts/windows_toolchain.py build -o blood-office.exe` utat használja. PowerShell burkolók érhetők el: `scripts/build-windows.ps1` és `scripts/test-windows.ps1`. A technikai indoklást lásd a [docs/ARCHITECTURE.md](../ARCHITECTURE.md#5-windows-native-bootstrap) részben.

A futtatható fájl ikonja és a futásidő ablak-ikon segédje a csomag része: a `package.blood` linkeli az `assets/icon/blood-office.res.lib` fájlt (a `blood-office.rc` + `blood-office.ico` alapján fordítva) és lefordítja a `build-support/icon/window_icon.c` fájlt. A logó megváltoztatása után generálja újra az ICO-t, a resource fájlt és a webes brandet a `python scripts/build_icon_res.py --web` paranccsal.

### macOS és Linux

Használja a szokásos Blood folyamatot (`blood pkg lock && blood test --engine vm --all-reaching && blood build office.main -o blood-office`) az upstream `pkg/ui` követelményeivel:

- **macOS 15+ Apple Silicon:** Xcode Command Line Tools 16.3+.
- **Linux x86-64:** Clang 19+, Vulkan-illesztő, `wgpu-native` v29, valamint fejlesztői csomagok Waylandhez, XCB-hez, xkbcommonhoz, FreeType-hoz, HarfBuzzhoz és Fontconfighoz.

A natív fájldialógusok a `ui.desktop`-on keresztül Windowson és macOS-en vannak megvalósítva. Linuxon az upstream `ui.desktop` `Unsupported`-ot ad vissza a dialógusokra, ezért ott használja a `--convert` és `--write-samples` kapcsolókat.

---

## Tesztelés és ellenőrzés

```sh
blood test --engine vm --all-reaching     # 30 unit, roundtrip, formula, codec, and state tests
blood lint src/                           # static lint (exit 0, no warnings)
python scripts/validate_samples.py <dir>  # independent parser validation of generated files
```

Mit ellenőriznek minden pushnál és pull requestnél ([`.github/workflows/windows.yml`](../../.github/workflows/windows.yml)):

1. **Statikus elemzés:** `blood pkg lock`, `blood check` és `blood lint src/`.
2. **Blood VM tesztcsomag (30 teszt):** dokumentummodellek, Markdown/CSV/JSON oda-vissza átalakítások, undo/redo és tiszta GUI állapotátmenetek, képlet precedencia/függvények/ciklusok/hibakezelés, valamint `.docx`/`.xlsx`/`.pptx` encode→decode oda-vissza tesztek. Az exportált PDF bájtokat a Blood független `pdf` csomaga elemzi.
3. **Natív Windows build:** `windows-latest`-en fordul a Blood valódi `ui` veremén keresztül, ellenőrzik a beágyazott ikonerőforrást, és a CLI füstteszt gyakorolja be (`--version`, `--help`, `--write-samples`, konverziók és hibakilépési kódok).
4. **Független együttműködési ellenőrzések:** a `scripts/validate_samples.py` megnyitja a generált és konvertált `.docx`, `.xlsx`, `.pptx`, `.pdf`, `.csv`, `.md` és natív JSON fájlokat a `python-docx`, `openpyxl`, `python-pptx` és `pypdf` csomagokkal, és ellenőrzi a stílusokat, a számozást, a képleteket, a gyorsítótárazott értékeket, a számformátumokat, a dia geometriát és a kinyert szöveget.
5. **Vizuális és ablakellenőrzések:** offscreen `--headless-render` felvételek (a fenti képernyőképek) és egy Win32 életciklus-teszt, amely lefedi az ablaklétrehozást, a `PrintWindow` rögzítést és a tiszta `WM_CLOSE` kilépést.

---

## Architektúra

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

A tiszta logika, a kodekek és az állapotátmenetek nem deklarálnak host `needs`-t, ezért a Blood VM motorján futnak; az I/O a héjra (`gui.blood`, `app_files.blood`) és a CLI-re korlátozódik. A rétegdiagramokért, az OOXML/PDF lánc részleteiért, a Windows TLS bootstrapért és a tervezési kompromisszumokért olvassa el a [docs/ARCHITECTURE.md](../ARCHITECTURE.md) dokumentumot.

---

## Formátumtámogatás

| Formátum | Stúdió | Import | Export | Megjegyzések |
|---|---|---|---|---|
| `.docx` | Writer | Igen | Igen | Stílusok, számozás, igazítás, run tulajdonságok, alapvető tulajdonságok, táblázatok |
| `.pdf` | Writer | — | Igen | PDF 1.4, A4, Helvetica/Courier Type1 betűtípusok, kinyerhető szöveg, táblázatrácsok |
| `.md`, `.txt` | Writer | Igen | Igen | Címsorok, idézetek, kódblokkok, listák, kiemelési jelölők, pipe-táblázatok |
| `.html`, `.htm` | Writer | Igen | — | Címsorok, bekezdések, listák, idézetek, entitások és táblázatok Writer-tartalommá alakulnak |
| `.bdoc` | Writer | Igen | Igen | Veszteségmentes natív JSON |
| `.xlsx` | Calc | Igen | Igen | Megosztott szövegek, gyorsítótárazott értékű képletek, stílusok, több munkalap |
| `.csv`, `.tsv` | Calc | Igen | Igen | RFC 4180 idézés; az export az aktív munkalap kiértékelt értékeit írja |
| `.bsheet` | Calc | Igen | Igen | Veszteségmentes natív JSON |
| `.pptx` | Slides | Igen | Igen | Mester, elrendezés, téma, 16:9, DrawingML szövegalakzatok |
| `.bslides` | Slides | Igen | Igen | Veszteségmentes natív JSON |

A régi bináris formátumok (`.doc`, `.xls`, `.ppt`) és a titkosított archívumok nem támogatottak. A teljes, funkcionként lebontott mátrix a [docs/COMPATIBILITY.md](../COMPATIBILITY.md) fájlban található.

---

## Dokumentáció

| Dokumentum | Tartalom |
|---|---|
| [Felhasználói útmutató](../USER_GUIDE.md) | Stúdióknál vezetett körök, képletreferencia, gyorsbillentyűk, CLI példák, hibaelhárítás |
| [Architektúra](../ARCHITECTURE.md) | Rétegek, modultérkép, OOXML/PDF láncok, Windows bootstrap, bővítési pontok |
| [Kompatibilitási mátrix](../COMPATIBILITY.md) | Import/export/megőrzési állapot minden formátumra és funkcióra |
| [Közreműködés](../../CONTRIBUTING.md) | Fejlesztői beállítás, kódolási konvenciók, minőségi kapuk, kiadási folyamat |
| [Changelog](../../CHANGELOG.md) | Kiadástörténet Keep a Changelog formátumban |
| [Biztonsági házirend](../../SECURITY.md) | Támogatott verziók és privát sérülékenység-bejelentés |
| [Támogatás](../../SUPPORT.md) | Hol érdemes kérdéseket feltenni és problémákat bejelenteni |
| [Magatartási kódex](../../CODE_OF_CONDUCT.md) | Közösségi elvárások (Contributor Covenant 2.1) |

---

## Hatókör és korlátok

A Blood Office egy jelentős natív alkalmazás, nem teljes funkciójú Microsoft Office klón. A jelenlegi modellek és kodekek szándékos határai:

- **Writer:** a formázás bekezdésenként tárolódik (egy stílus, félkövér/dőlt/aláhúzott jelző, méret és szín); a táblázatok cellánként egy félkövér/igazítás jelzőt tárolnak. Lebegő képek, élőfejek/élőlábak, lábjegyzetek, változatkövetés és beágyazott betűtípusok nem mennek át oda-vissza; a külső `.docx` fájlok inline runjai importáláskor összeolvasztódnak.
- **Calc:** a képletek cellánként, igény szerint értékelődnek ki ciklusmélység-védelemmel; a feltételes formázási szabályok a natív `.bsheet` formátumban tárolódnak, az `.xlsx` exportálásnál egyelőre még nem. Munkalapok közötti hivatkozások, definiált nevek, pivot táblák, diagramok és makrók nincsenek megvalósítva. Az oszlopszélességek a képernyőn rögzítettek.
- **Slides:** a diák szöveghelykitöltők, előadói jegyzetek, hátterek és akcentusok köré épülnek; a szabad formájú alakzatok, a beágyazott médiák és az animációk a hatókörön kívül esnek, és az előadói jegyzetek nem íródnak a `.pptx`-be.
- **Platform:** maga a Blood pre-alpha, a `ui` Windowson pedig kísérleti upstream (D3D12 + DirectWrite).

---

## Közreműködés

Issue-k és pull requestek szívesen látottak. Kezdje a [CONTRIBUTING.md](../../CONTRIBUTING.md) fájllal, hibajelentésekhez és funkciókérésekhez használja az issue űrlapokat, és pull request megnyitása előtt futtassa le az ott felsorolt minőségi kapukat. A biztonsági problémákat a [SECURITY.md](../../SECURITY.md) szerint kell kezelni.

## Star History

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="../assets/star-history-dark.png">
    <source media="(prefers-color-scheme: light)" srcset="../assets/star-history-light.png">
    <img src="../assets/star-history-dark.png" width="1200" alt="Blood Office GitHub star history">
  </picture>
</p>

---

## Licenc és köszönet

[MIT licenc](../../LICENSE).

A [Blood](https://github.com/anomalyco/blood) nyelvi ökoszisztémához készült (a Blood MIT licencű, `anomalyco/blood`, fordító és csomagok `v0.0.30`). A Blood hivatalos `ui`, `ui.app`, `ui.desktop`, `zip` és `xml` futtató csomagjait, valamint a `pdf` csomagot használja tesztellenőrzéshez.
