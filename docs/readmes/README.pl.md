<div align="center">

<img src="../../assets/icon/blood-office.png" width="120" height="120" alt="Ikona Blood Office">

# Blood Office

[![CI](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml/badge.svg?branch=main)](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml)
[![Wydanie](../assets/badges/release.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Windows](../assets/badges/windows.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Linux](../assets/badges/linux.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![macOS](../assets/badges/macos.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Pobrania](../assets/badges/downloads.svg)](https://github.com/saboorsarem/Blood-Office/releases)
[![gwiazdki](../assets/badges/stars.svg)](https://github.com/saboorsarem/Blood-Office/stargazers)
[![Licencja: MIT](../assets/badges/license.svg)](../../LICENSE)
[![Blood 0.0.30](../assets/badges/blood.svg)](https://github.com/anomalyco/blood)
[![Strona projektu](../assets/badges/site.svg)](https://saboorsarem.com)
[![Featured on blood.so](../assets/badges/bloodso.svg)](https://blood.so/)

**Natywny pakiet biurowy na pulpit — Writer, Calc i Slides — napisany w języku programowania [Blood](https://github.com/anomalyco/blood).**

</div>

## Przełącznik języków

<a href="../../README.md">English</a> · <a href="README.es.md">Español</a> · <a href="README.pt.md">Português</a> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <strong>Polski</strong> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a> · <a href="README.prs.md">دری</a>

<p align="center">
  <a href="https://x.com/saborsarem"><img src="../assets/badges/x-follow-us.svg" alt="Obserwuj nas na X"></a>
</p>

Blood Office uruchamia trzy pełne studia dokumentów w jednym oknie z akceleracją GPU, oparte na natywnych pakietach Blood `ui` / `ui.app` / `ui.desktop` (Win32 + Direct3D 12 + DirectWrite w Windows). Modele dokumentów, silnik formuł arkusza kalkulacyjnego, kodeki OpenXML, obsługa CSV/Markdown i generator PDF 1.4 to czyste pliki źródłowe Blood — bez Electrona, bez silnika przeglądarki, bez środowiska C# ani Pythona w aplikacji.

> **Status języka:** Blood jest w wersji pre-alpha. Blood Office przypina kompilator i pakiety do wersji **`0.0.30`** w `package.blood` i `package.lock`.


---

## Spis treści

- [Zrzuty ekranu](#zrzuty-ekranu)
- [Studia](#studia)
- [Pobieranie i szybki start](#pobieranie-i-szybki-start)
- [Interfejs wiersza poleceń](#interfejs-wiersza-poleceń)
- [Budowanie ze źródeł](#budowanie-ze-źródeł)
- [Testowanie i weryfikacja](#testowanie-i-weryfikacja)
- [Architektura](#architektura)
- [Obsługa formatów](#obsługa-formatów)
- [Dokumentacja](#dokumentacja)
- [Zakres i ograniczenia](#zakres-i-ograniczenia)
- [Współpraca](#współpraca)
- [Star History](#star-history)
- [Licencja i podziękowania](#licencja-i-podziękowania)

---

## Zrzuty ekranu

Renderowane przez natywny potok Blood Office na Direct3D 12 + DirectWrite (okno 1440×900, skala 2×):

| Writer | Calc |
|---|---|
| ![Blood Office Writer](../screenshots/writer.png) | ![Blood Office Calc](../screenshots/calc.png) |

| Slides | Tryb Present |
|---|---|
| ![Blood Office Slides](../screenshots/slides.png) | ![Blood Office, tryb Present](../screenshots/present.png) |

---

## Studia

### Writer — `src/model.blood`, `src/docx.blood`, `src/pdfout.blood`

- Style akapitów (Normal, Title, Subtitle, Heading 1–3, Quote, Code), wyrównanie (do lewej, do środka, do prawej, wyjustowanie), pogrubienie, kursywa, podkreślenie, rozmiar czcionki, kolory tekstu, listy punktowane i numerowane.
- Bezpośrednia edycja na stronie, nawigator konspektu dokumentu, znajdź i zamień, statystyki słów/znaków/akapitów/stron w czasie rzeczywistym.
- Tabele z edytowalnymi wierszami i kolumnami, przełącznikiem wiersza nagłówka, pogrubieniem i wyrównaniem dla poszczególnych komórek, a także zaznaczaniem komórek; są eksportowane jako prawdziwe tabele Word, renderowane jako siatki w PDF i zachowywane w obie strony przez pipe-tabele Markdown.
- Odczytuje i zapisuje **`.docx` (WordprocessingML)** z nazwanymi stylami, definicjami numeracji, właściwościami run i właściwościami dokumentu; a także **Markdown**, zwykły tekst, natywny **`.bdoc`** i eksport do wielostronicowego **PDF 1.4** (czcionki Type1 Helvetica/Courier, kodowanie WinAnsi, tabela xref, numery stron).

### Calc — `src/calc_model.blood`, `src/formula.blood`, `src/xlsx.blood`, `src/csvcodec.blood`

- Skoroszyty z wieloma arkuszami i kartami arkuszy (dodawanie, zmiana nazwy, usuwanie, przełączanie), wstawianie/usuwanie wierszy, sortowanie z uwzględnieniem liczb, AutoSum, pogrubienie, wypełnienia, wyrównanie i pięć formatów liczb.
- Pasek formuł z wynikami w czasie rzeczywistym, nawigacja strzałkami, zaznaczanie kliknięciem oraz rekursywny parser zstępujący formuł obejmujący odwołania (`A1`, `$B$2`), zakresy, arytmetykę, `%`, porównania, konkatenację `&` i ponad 30 funkcji (`SUM`, `AVERAGE`, `IF`, `IFERROR`, `AND`, `OR`, `NOT`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `ROUND`, `MOD`, `POWER`, `SQRT`, `CONCAT`, `LEFT`, `RIGHT`, `MID`, `FIND`, `SEARCH`, `SUBSTITUTE`, `VALUE`, `ISNUMBER`, `ISTEXT`, …) z obsługą błędów `#DIV/0!`, `#NAME?`, `#REF!`, `#CYCLE!`, `#NUM!` i `#VALUE!`.
- Reguły formatowania warunkowego per kolumna (powyżej / poniżej / równe liczbie, z wyborem koloru), które wyróżniają pasujące komórki na podstawie ich obliczonej wartości; reguły są zapisywane w natywnym formacie `.bsheet`.
- Odczytuje i zapisuje **`.xlsx` (SpreadsheetML)** ze współdzielonymi ciągami, komórkami formuł wraz z zapisanymi wynikami, częściami wielu arkuszy i obustronną wymianą stylów (`numFmt`, wyrównanie, pogrubienie); a także **CSV/TSV** (cytowanie zgodne z RFC 4180, pola wieloliniowe, obsługa BOM) i natywny **`.bsheet`**.

### Slides — `src/slides_model.blood`, `src/pptx.blood`

- Sześć układów (Title Slide, Title + Content, Two Column, Section, Quote, Blank), pięć gotowych motywów, notatki prelegenta, szyna slajdów z wstawianiem/duplikowaniem/usuwaniem/zmianą kolejności oraz edycja w miejscu na kanwie 16:9.
- Pełnoekranowy tryb **Present** z nawigacją klawiaturą (`←` `→` `Enter` `PageUp` `PageDown` `Esc`).
- Odczytuje i zapisuje **`.pptx` (PresentationML)** ze wzorcem slajdów, układem, motywem, rozmiarem slajdu 16:9, kształtami tekstowymi i punktami DrawingML, kolorami uwzględniającymi kontrast i jednolitymi tłami; a także natywny **`.bslides`**.

### Wspólna powłoka — `src/gui.blood`, `src/app_state.blood`, `src/app_files.blood`, `src/cli.blood`

- Wszystkie trzy dokumenty pozostają otwarte jednocześnie; przełączanie Writer / Calc / Slides nigdy nie odrzuca rozpracowanej pracy.
- Przyciski Undo / Redo w górnym pasku, osobna historia undo/redo dla każdego studia, natywne okna dialogowe Win32 Open/Save przez `ui.desktop`, skróty klawiszowe (`Ctrl+S`, `Ctrl+Shift+S`, `Ctrl+O`, `Ctrl+N`, `Ctrl+Z`, `Ctrl+Y`, `Esc`), pasek stanu, okna modalne, szablony startowe i konwersja wsadowa przez CLI.
- Natywna ikona aplikacji (przezroczysty kwadrat z zaokrąglonymi narożnikami — logo Blood Office) osadzona jako zasób ikon Windows i nakładana na okno, pasek zadań i przełącznik Alt+Tab w czasie działania.

---

## Pobieranie i szybki start

### Gotowa kompilacja dla Windows

1. Pobierz **`blood-office-windows-x86_64.zip`** z [najnowszego wydania](https://github.com/saboorsarem/Blood-Office/releases/latest).
2. Opcjonalnie zweryfikuj go plikiem `SHA256SUMS.txt` z tego samego wydania:

   ```powershell
   certutil -hashfile blood-office-windows-x86_64.zip SHA256
   ```

3. Rozpakuj archiwum i uruchom `blood-office.exe`. Pakiet zawiera `README.md`, `LICENSE`, `CHANGELOG.md` oraz przykładowe dokumenty.

**Wymagania:** Windows 10/11 x86-64 z Direct3D 12 — działa zarówno fizyczny procesor graficzny, jak i wbudowany programowy adapter WARP.

---

## Interfejs wiersza poleceń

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

| Studio | Wejścia konwersji | Wyjścia konwersji |
|---|---|---|
| Writer | `.docx`, `.md`, `.markdown`, `.txt`, `.bdoc` | `.docx`, `.pdf`, `.md`, `.txt`, `.bdoc` |
| Calc | `.xlsx`, `.csv`, `.tsv`, `.bsheet` | `.xlsx`, `.csv`, `.tsv`, `.bsheet` |
| Slides | `.pptx`, `.bslides` | `.pptx`, `.bslides` |

Kody wyjścia: `0` — sukces, `1` — błąd konwersji lub wejścia/wyjścia, `2` — nieprawidłowe użycie. Przykłady i przepływy pracy znajdziesz w [Przewodniku użytkownika](../USER_GUIDE.md).

---

## Budowanie ze źródeł

Menedżer pakietów Blood pobiera `ui`, `ui.app`, `ui.desktop`, `zip` i `xml` z `anomalyco/blood` w tagu `v0.0.30` (`source: .Blood`, zablokowane w `package.lock`). `pdf` to zależność wyłącznie do testów, używana do weryfikacji krzyżowej eksportowanych plików PDF.

### Windows — Visual Studio C++ Build Tools (standardowy przepływ)

Otwórz **x64 Native Tools Command Prompt for VS 2022** z Clang 16+ i `lld-link.exe` w `PATH`:

```bat
blood pkg lock
blood check
blood lint src/
blood test --engine vm --all-reaching
blood build office.main -o blood-office.exe
blood-office.exe
```

### Windows — samodzielny LLVM + Windows SDK (bez CRT z Visual Studio)

Jeśli na twojej maszynie jest Clang/LLVM i Windows 10/11 SDK, ale nie ma nagłówków CRT MSVC ani bibliotek importu, użyj samodzielnego bootstrapa w `build-support/win/` i `scripts/windows_toolchain.py`:

```sh
python scripts/windows_toolchain.py setup     # build CRT import/startup libs into .blood-win/crt-libs
python scripts/windows_toolchain.py check     # blood check --all-errors
python scripts/windows_toolchain.py lint src/
python scripts/windows_toolchain.py test      # blood test --engine vm --all-reaching
python scripts/windows_toolchain.py build     # native office.main -> .blood-win/blood-office.exe (+ PE TLS fixup)
python scripts/windows_toolchain.py run -- --write-samples examples
```

Bootstrap dostarcza shimy nagłówków CRT (w tym `intrin.h`, który przekierowuje do własnego `immintrin.h` Clang, aby `wchar.h` z SDK 26100 widział typy AVX2 bez nagłówków asemblera wbudowanego MSVC), `mainCRTStartup` uruchamiający inicjalizatory `.CRT$XCA`…`.CRT$XCZ`, prawdziwy sprawdzający strony `__chkstk`, kotwice TLS, stub `wmemchr` dla miejsc wywołań `dllimport` ucrt 26100, czyste biblioteki importu generowane z eksportów systemowych DLL oraz korektę PE po konsolidacji, kierującą `_tls_used` na granice połączonego `.tls`. Skrypt instaluje też shimy nagłówków wewnątrz drzewa nagłówków zasobów Clang i buduje mały launcher bez CRT (`scripts/cc_include_shim.c`), który wstawia je przez `-I` przed skanowaniem C zewnętrznych pakietów Blood. CI na `windows-latest` korzysta z tej samej ścieżki `python scripts/windows_toolchain.py build -o blood-office.exe`. Orywki PowerShell są dostępne jako `scripts/build-windows.ps1` i `scripts/test-windows.ps1`. Uzasadnienie techniczne znajdziesz w [docs/ARCHITECTURE.md](../ARCHITECTURE.md#5-windows-native-bootstrap).

Ikona pliku wykonywalnego i pomocnik ikony okna w czasie działania są częścią samego pakietu: `package.blood` linkuje `assets/icon/blood-office.res.lib` (kompilowany z `blood-office.rc` + `blood-office.ico`) i kompiluje `build-support/icon/window_icon.c`. Po zmianie logo wygeneruj ponownie ICO, plik zasobów i branding webowy przez `python scripts/build_icon_res.py --web`.

### macOS i Linux

Użyj standardowego przepływu Blood (`blood pkg lock && blood test --engine vm --all-reaching && blood build office.main -o blood-office`) z wymaganiami upstream `pkg/ui`:

- **macOS 15+ Apple Silicon:** Xcode Command Line Tools 16.3+.
- **Linux x86-64:** Clang 19+, sterownik Vulkan, `wgpu-native` v29 oraz pakiety deweloperskie dla Wayland, XCB, xkbcommon, FreeType, HarfBuzz i Fontconfig.

Natywne okna dialogowe plików przez `ui.desktop` są zaimplementowane w Windows i macOS. W Linuksie upstream `ui.desktop` zwraca `Unsupported` dla okien dialogowych, więc używaj tam `--convert` i `--write-samples`.

---

## Testowanie i weryfikacja

```sh
blood test --engine vm --all-reaching     # 30 unit, roundtrip, formula, codec, and state tests
blood lint src/                           # static lint (exit 0, no warnings)
python scripts/validate_samples.py <dir>  # independent parser validation of generated files
```

Co jest weryfikowane przy każdym pushu i pull requeście ([`.github/workflows/windows.yml`](../../.github/workflows/windows.yml)):

1. **Analiza statyczna:** `blood pkg lock`, `blood check` i `blood lint src/`.
2. **Zestaw testów VM Blood (30 testy):** modele dokumentów, roundtripy Markdown/CSV/JSON, przejścia stanów undo/redo i czystego GUI, priorytet operacji/funkcje/cykle/obsługa błędów w formułach oraz roundtripy encode→decode `.docx`/`.xlsx`/`.pptx`. Bajty wyeksportowanych PDF są parsowane przez niezależny pakiet `pdf` Blood.
3. **Natywna kompilacja Windows:** kompilowana na `windows-latest` przez prawdziwy stos `ui` Blood, sprawdzana pod kątem osadzonego zasobu ikony i wypróbniana testem dymnym CLI (`--version`, `--help`, `--write-samples`, konwersje i kody wyjścia przy błędach).
4. **Niezależne sprawdzenia interoperacyjności:** `scripts/validate_samples.py` otwiera wygenerowane i skonwertowane pliki `.docx`, `.xlsx`, `.pptx`, `.pdf`, `.csv`, `.md` oraz natywne JSON za pomocą `python-docx`, `openpyxl`, `python-pptx` i `pypdf`, sprawdzając style, numerację, formuły, wartości zapisane w pamięci podręcznej, formaty liczb, geometrię slajdów i wyodrębniony tekst.
5. **Kontrole wizualne i okna:** przechwyty `--headless-render` poza ekranem (zrzuty ekranu powyżej) oraz test cyklu życia Win32 obejmujący tworzenie okna, przechwytywanie przez `PrintWindow` i czyste zamknięcie przez `WM_CLOSE`.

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

Czysta logika, kodeki i przejścia stanów nie deklarują hostowych `needs`, więc działają na silniku VM Blood; wejście/wyjście jest ograniczone do powłoki (`gui.blood`, `app_files.blood`) i CLI. Diagramy warstw, szczegóły potoków OOXML/PDF, bootstrap TLS w Windows i kompromisy projektowe opisuje [docs/ARCHITECTURE.md](../ARCHITECTURE.md).

---

## Obsługa formatów

| Format | Studio | Import | Eksport | Uwagi |
|---|---|---|---|---|
| `.docx` | Writer | Tak | Tak | Style, numeracja, wyrównanie, właściwości run, właściwości podstawowe, tabele |
| `.pdf` | Writer | — | Tak | PDF 1.4, A4, czcionki Type1 Helvetica/Courier, tekst do wyodrębnienia, siatki tabel |
| `.md`, `.txt` | Writer | Tak | Tak | Nagłówki, cytaty, bloki kodu, listy, znaczniki wyróżnień, pipe-tabele |
| `.html`, `.htm` | Writer | Tak | — | Nagłówki, akapity, listy, cytaty, encje i tabele stają się zawartością Writer |
| `.bdoc` | Writer | Tak | Tak | Natywny JSON bez strat |
| `.xlsx` | Calc | Tak | Tak | Współdzielone ciągi, formuły z zapisanymi wartościami, style, wiele arkuszy |
| `.csv`, `.tsv` | Calc | Tak | Tak | Cytowanie RFC 4180; eksport zapisuje obliczone wartości aktywnego arkusza |
| `.bsheet` | Calc | Tak | Tak | Natywny JSON bez strat |
| `.pptx` | Slides | Tak | Tak | Wzorzec, układ, motyw, 16:9, kształty tekstowe DrawingML |
| `.bslides` | Slides | Tak | Tak | Natywny JSON bez strat |

Starsze formaty binarne (`.doc`, `.xls`, `.ppt`) i zaszyfrowane archiwa nie są obsługiwane. Pełna macierz funkcja po funkcji znajduje się w [docs/COMPATIBILITY.md](../COMPATIBILITY.md).

---

## Dokumentacja

| Dokument | Zawartość |
|---|---|
| [Przewodnik użytkownika](../USER_GUIDE.md) | Prezentacje studiów, dokumentacja formuł, skróty klawiszowe, przykłady CLI, rozwiązywanie problemów |
| [Architektura](../ARCHITECTURE.md) | Warstwy, mapa modułów, potoki OOXML/PDF, bootstrap Windows, punkty rozszerzeń |
| [Macierz zgodności](../COMPATIBILITY.md) | Status importu/eksportu/zachowania dla każdego formatu i funkcji |
| [Współpraca](../../CONTRIBUTING.md) | Konfiguracja środowiska, konwencje kodowania, bramki jakości, proces wydawniczy |
| [Changelog](../../CHANGELOG.md) | Historia wydań w formacie Keep a Changelog |
| [Polityka bezpieczeństwa](../../SECURITY.md) | Obsługiwane wersje i prywatne zgłaszanie luk |
| [Wsparcie](../../SUPPORT.md) | Gdzie zadawać pytania i zgłaszać problemy |
| [Zasady społeczności](../../CODE_OF_CONDUCT.md) | Oczekiwania społeczności (Contributor Covenant 2.1) |

---

## Zakres i ograniczenia

Blood Office to rozbudowana aplikacja natywna, a nie klon Microsoft Office z pełnym zestawem funkcji. Świadome granice obecnych modeli i kodeków:

- **Writer:** formatowanie jest przechowywane na poziomie akapitu (jeden styl, flaga pogrubienia/kursywy/podkreślenia, rozmiar i kolor); tabele przechowują jedną flagę pogrubienia/wyrównania na komórkę. Pływające obrazy, nagłówki/stopki, przypisy, śledzenie zmian i osadzone czcionki nie są zachowywane w obie strony; runy w treści z zewnętrznych plików `.docx` są spłaszczane przy imporcie.
- **Calc:** formuły są obliczane per komórka na żądanie, z zabezpieczeniem przed cyklami; reguły formatowania warunkowego są zapisywane w natywnym formacie `.bsheet`, ale jeszcze nie przy eksporcie do `.xlsx`. Odwołania między arkuszami, nazwy zdefiniowane, tabele przestawne, wykresy i makra nie są zaimplementowane. Szerokość kolumn na ekranie jest stała.
- **Slides:** slajdy są zbudowane wokół zastępników tekstowych, notatek prelegenta, tł i akcentów; dowolne kształty, osadzone media i animacje są poza zakresem, a notatki prelegenta nie są zapisywane do `.pptx`.
- **Platforma:** sam Blood jest pre-alfą, a `ui` w Windows to eksperymentalny upstream (D3D12 + DirectWrite).

---

## Współpraca

Issues i pull requesty są mile widziane. Zacznij od [CONTRIBUTING.md](../../CONTRIBUTING.md), używaj formularzy issue do zgłaszania błędów i propozycji funkcji, a przed otwarciem pull requesta przepuść kod przez wymienione tam bramki jakości. Kwestie bezpieczeństwa należy zgłaszać zgodnie z [SECURITY.md](../../SECURITY.md).

## Star History

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="../assets/star-history-dark.png">
    <source media="(prefers-color-scheme: light)" srcset="../assets/star-history-light.png">
    <img src="../assets/star-history-dark.png" width="1200" alt="Blood Office GitHub star history">
  </picture>
</p>

---

## Licencja i podziękowania

[Licencja MIT](../../LICENSE).

Zbudowane dla ekosystemu języka [Blood](https://github.com/anomalyco/blood) (Blood jest na licencji MIT, `anomalyco/blood`, kompilator i pakiety `v0.0.30`). Używa oficjalnych pakietów środowiskowych Blood `ui`, `ui.app`, `ui.desktop`, `zip` i `xml` oraz pakietu `pdf` do weryfikacji testowej.
