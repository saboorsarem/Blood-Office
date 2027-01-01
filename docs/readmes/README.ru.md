<div align="center">

<img src="../../assets/icon/blood-office.png" width="120" height="120" alt="Значок Blood Office">

# Blood Office

[![CI](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml/badge.svg?branch=main)](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml)
[![Релиз](../assets/badges/release.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Windows](../assets/badges/windows.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Linux](../assets/badges/linux.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![macOS](../assets/badges/macos.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Загрузки](../assets/badges/downloads.svg)](https://github.com/saboorsarem/Blood-Office/releases)
[![звёзды](../assets/badges/stars.svg)](https://github.com/saboorsarem/Blood-Office/stargazers)
[![Лицензия: MIT](../assets/badges/license.svg)](../../LICENSE)
[![Blood 0.0.30](../assets/badges/blood.svg)](https://github.com/anomalyco/blood)
[![Сайт проекта](../assets/badges/site.svg)](https://saboorsarem.com)
[![Featured on blood.so](../assets/badges/bloodso.svg)](https://blood.so/)

**Нативный офисный пакет для рабочего стола — Writer, Calc и Slides — написанный на языке программирования [Blood](https://github.com/anomalyco/blood).**

</div>

## Переключение языков

<a href="../../README.md">English</a> · <a href="README.es.md">Español</a> · <a href="README.pt.md">Português</a> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <strong>Русский</strong> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a> · <a href="README.prs.md">دری</a>

<p align="center">
  <a href="https://x.com/saborsarem"><img src="../assets/badges/x-follow-us.svg" alt="Подпишитесь на нас в X"></a>
</p>

Blood Office — три полноценные студии документов в одном окне с ускорением на GPU, построенные на собственных пакетах Blood `ui` / `ui.app` / `ui.desktop` (Win32 + Direct3D 12 + DirectWrite в Windows). Модели документов, движок формул электронной таблицы, кодеки OpenXML, поддержка CSV/Markdown и генератор PDF 1.4 — чистые исходные файлы Blood: ни Electron, ни браузерного движка, ни среды выполнения C# или Python в приложении.

> **Статус языка:** Blood находится в пре-альфа-стадии. Blood Office закрепляет компилятор и пакеты на версии **`0.0.30`** в `package.blood` и `package.lock`.


---

## Оглавление

- [Скриншоты](#скриншоты)
- [Студии](#студии)
- [Загрузка и быстрый старт](#загрузка-и-быстрый-старт)
- [Интерфейс командной строки](#интерфейс-командной-строки)
- [Сборка из исходного кода](#сборка-из-исходного-кода)
- [Тестирование и проверка](#тестирование-и-проверка)
- [Архитектура](#архитектура)
- [Поддержка форматов](#поддержка-форматов)
- [Документация](#документация)
- [Область применения и ограничения](#область-применения-и-ограничения)
- [Участие в разработке](#участие-в-разработке)
- [Star History](#star-history)
- [Лицензия и авторы](#лицензия-и-авторы)

---

## Скриншоты

Отрисовано нативным конвейером Blood Office на Direct3D 12 + DirectWrite (окно 1440×900, масштаб 2×):

| Writer | Calc |
|---|---|
| ![Blood Office Writer](../screenshots/writer.png) | ![Blood Office Calc](../screenshots/calc.png) |

| Slides | Режим Present |
|---|---|
| ![Blood Office Slides](../screenshots/slides.png) | ![Blood Office, режим Present](../screenshots/present.png) |

---

## Студии

### Writer — `src/model.blood`, `src/docx.blood`, `src/pdfout.blood`

- Стили абзацев (Normal, Title, Subtitle, Heading 1–3, Quote, Code), выравнивание (по левому краю, по центру, по правому краю, по ширине), полужирное начертание, курсив, подчёркивание, размер шрифта, цвета текста, маркированные и нумерованные списки.
- Прямое редактирование на странице, навигатор по структуре документа, поиск и замена, живая статистика слов/символов/абзацев/страниц.
- Таблицы с редактируемыми строками и столбцами, переключателем строки заголовков, полужирным начертанием и выравниванием для отдельных ячеек, а также выделением ячеек; они экспортируются как настоящие таблицы Word, отображаются в PDF в виде сеток и проходят двусторонний перенос через pipe-таблицы Markdown.
- Читает и записывает **`.docx` (WordprocessingML)** с именованными стилями, определениями нумерации, свойствами run и свойствами документа; а также **Markdown**, обычный текст, нативный **`.bdoc`** и экспорт в многостраничный **PDF 1.4** (шрифты Type1 Helvetica/Courier, кодировка WinAnsi, таблица xref, номера страниц).

### Calc — `src/calc_model.blood`, `src/formula.blood`, `src/xlsx.blood`, `src/csvcodec.blood`

- Книги с несколькими листами и вкладками листов (добавление, переименование, удаление, переключение), вставка/удаление строк, сортировка с учётом чисел, AutoSum, полужирное начертание, заливка, выравнивание и пять числовых форматов.
- Строка формул с результатами в реальном времени, навигация клавишами-стрелками, выбор щелчком и рекурсивный нисходящий движок формул, охватывающий ссылки (`A1`, `$B$2`), диапазоны, арифметику, `%`, сравнения, конкатенацию `&` и более 30 функций (`SUM`, `AVERAGE`, `IF`, `IFERROR`, `AND`, `OR`, `NOT`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `ROUND`, `MOD`, `POWER`, `SQRT`, `CONCAT`, `LEFT`, `RIGHT`, `MID`, `FIND`, `SEARCH`, `SUBSTITUTE`, `VALUE`, `ISNUMBER`, `ISTEXT`, …) с обработкой ошибок `#DIV/0!`, `#NAME?`, `#REF!`, `#CYCLE!`, `#NUM!` и `#VALUE!`.
- Правила условного форматирования для каждого столбца (больше / меньше / равно числу, с выбором цвета), которые выделяют подходящие ячейки по их вычисленному значению; правила сохраняются в нативном формате `.bsheet`.
- Читает и записывает **`.xlsx` (SpreadsheetML)** с общими строками, ячейками формул с кэшированными результатами, частями нескольких листов и двусторонним переносом стилей (`numFmt`, выравнивание, полужирное начертание); а также **CSV/TSV** (экранирование по RFC 4180, многострочные поля, обработка BOM) и нативный **`.bsheet`**.

### Slides — `src/slides_model.blood`, `src/pptx.blood`

- Шесть макетов (Title Slide, Title + Content, Two Column, Section, Quote, Blank), пять готовых тем, заметки докладчика, панель слайдов со вставкой/дублированием/удалением/перестановкой и встроенное редактирование на холсте 16:9.
- Полноэкранный режим **Present** с навигацией с клавиатуры (`←` `→` `Enter` `PageUp` `PageDown` `Esc`).
- Читает и записывает **`.pptx` (PresentationML)** с образцом слайдов, макетом, темой, размером слайда 16:9, текстовыми фигурами и маркерами DrawingML, контрастными цветами и сплошными фонами; а также нативный **`.bslides`**.

### Общая оболочка — `src/gui.blood`, `src/app_state.blood`, `src/app_files.blood`, `src/cli.blood`

- Все три документа остаются открытыми одновременно; переключение между Writer / Calc / Slides никогда не отбрасывает работу.
- Кнопки Undo / Redo в верхней панели, отдельная история отмены/повтора для каждой студии, нативные диалоги Win32 Open/Save через `ui.desktop`, горячие клавиши (`Ctrl+S`, `Ctrl+Shift+S`, `Ctrl+O`, `Ctrl+N`, `Ctrl+Z`, `Ctrl+Y`, `Esc`), строка состояния, модальные диалоги, стартовые шаблоны и пакетная конвертация через CLI.
- Нативный значок приложения (прозрачный скруглённый квадрат — логотип Blood Office) встроен как ресурс значков Windows и применяется к окну, панели задач и переключателю Alt+Tab во время выполнения.

---

## Загрузка и быстрый старт

### Готовая сборка для Windows

1. Скачайте **`blood-office-windows-x86_64.zip`** из [последнего релиза](https://github.com/saboorsarem/Blood-Office/releases/latest).
2. При желании проверьте его по `SHA256SUMS.txt` из того же релиза:

   ```powershell
   certutil -hashfile blood-office-windows-x86_64.zip SHA256
   ```

3. Распакуйте архив и запустите `blood-office.exe`. В пакет входят `README.md`, `LICENSE`, `CHANGELOG.md` и образцы документов.

**Требования:** Windows 10/11 x86-64 с Direct3D 12 — подойдёт как аппаратный GPU, так и встроенный программный адаптер WARP.

---

## Интерфейс командной строки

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

| Студия | Входные форматы конвертации | Выходные форматы конвертации |
|---|---|---|
| Writer | `.docx`, `.md`, `.markdown`, `.txt`, `.bdoc` | `.docx`, `.pdf`, `.md`, `.txt`, `.bdoc` |
| Calc | `.xlsx`, `.csv`, `.tsv`, `.bsheet` | `.xlsx`, `.csv`, `.tsv`, `.bsheet` |
| Slides | `.pptx`, `.bslides` | `.pptx`, `.bslides` |

Коды выхода: `0` — успех, `1` — сбой конвертации или ввода-вывода, `2` — неверное использование. Примеры и рабочие процессы см. в [Руководстве пользователя](../USER_GUIDE.md).

---

## Сборка из исходного кода

Менеджер пакетов Blood загружает `ui`, `ui.app`, `ui.desktop`, `zip` и `xml` из `anomalyco/blood` по тегу `v0.0.30` (`source: .Blood`, зафиксировано в `package.lock`). `pdf` — зависимость только для тестов, используемая для перекрёстной проверки экспортируемых PDF-файлов.

### Windows — Visual Studio C++ Build Tools (стандартный сценарий)

Откройте **x64 Native Tools Command Prompt for VS 2022** с Clang 16+ и `lld-link.exe` в `PATH`:

```bat
blood pkg lock
blood check
blood lint src/
blood test --engine vm --all-reaching
blood build office.main -o blood-office.exe
blood-office.exe
```

### Windows — автономный LLVM + Windows SDK (без CRT Visual Studio)

Если на вашей машине есть Clang/LLVM и Windows 10/11 SDK, но нет заголовков CRT MSVC или библиотек импорта, используйте самодостаточный bootstrap в `build-support/win/` и `scripts/windows_toolchain.py`:

```sh
python scripts/windows_toolchain.py setup     # build CRT import/startup libs into .blood-win/crt-libs
python scripts/windows_toolchain.py check     # blood check --all-errors
python scripts/windows_toolchain.py lint src/
python scripts/windows_toolchain.py test      # blood test --engine vm --all-reaching
python scripts/windows_toolchain.py build     # native office.main -> .blood-win/blood-office.exe (+ PE TLS fixup)
python scripts/windows_toolchain.py run -- --write-samples examples
```

Bootstrap предоставляет заглушки заголовков CRT (включая `intrin.h`, который переадресует на собственный `immintrin.h` Clang, чтобы `wchar.h` из SDK 26100 видел типы AVX2 без заголовков встроенного ассемблера MSVC), `mainCRTStartup`, выполняющий инициализаторы `.CRT$XCA`…`.CRT$XCZ`, настоящий проверяющий страницы `__chkstk`, якоря TLS, заглушку `wmemchr` для мест вызовов `dllimport` ucrt 26100, чистые библиотеки импорта, сгенерированные из экспортов системных DLL, и пост-линковую PE-коррекцию, направляющую `_tls_used` на границы связанного `.tls`. Скрипт также устанавливает заглушки заголовков внутри дерева ресурсных заголовков Clang и собирает небольшой лаунчер без CRT (`scripts/cc_include_shim.c`), который подставляет их через `-I` перед сканированием C внешних пакетов Blood. CI на `windows-latest` использует этот же путь `python scripts/windows_toolchain.py build -o blood-office.exe`. Обёртки PowerShell доступны как `scripts/build-windows.ps1` и `scripts/test-windows.ps1`. Техническое обоснование см. в [docs/ARCHITECTURE.md](../ARCHITECTURE.md#5-windows-native-bootstrap).

Значок исполняемого файла и хелпер значка окна во время выполнения — часть самого пакета: `package.blood` связывает `assets/icon/blood-office.res.lib` (собранный из `blood-office.rc` + `blood-office.ico`) и компилирует `build-support/icon/window_icon.c`. После изменения логотипа перегенерируйте ICO, файл ресурсов и веб-брендинг командой `python scripts/build_icon_res.py --web`.

### macOS и Linux

Используйте стандартный сценарий Blood (`blood pkg lock && blood test --engine vm --all-reaching && blood build office.main -o blood-office`) с требованиями upstream `pkg/ui`:

- **macOS 15+ Apple Silicon:** Xcode Command Line Tools 16.3+.
- **Linux x86-64:** Clang 19+, драйвер Vulkan, `wgpu-native` v29 и пакеты разработки для Wayland, XCB, xkbcommon, FreeType, HarfBuzz и Fontconfig.

Нативные диалоги файлов через `ui.desktop` реализованы в Windows и macOS. В Linux upstream `ui.desktop` возвращает `Unsupported` для диалогов, поэтому там используйте `--convert` и `--write-samples`.

---

## Тестирование и проверка

```sh
blood test --engine vm --all-reaching     # 30 unit, roundtrip, formula, codec, and state tests
blood lint src/                           # static lint (exit 0, no warnings)
python scripts/validate_samples.py <dir>  # independent parser validation of generated files
```

Что проверяется при каждом push и pull request ([`.github/workflows/windows.yml`](../../.github/workflows/windows.yml)):

1. **Статический анализ:** `blood pkg lock`, `blood check` и `blood lint src/`.
2. **Набор тестов VM Blood (30 теста):** модели документов, roundtrips Markdown/CSV/JSON, переходы состояний undo/redo и чистого GUI, приоритет операций/функции/циклы/обработка ошибок в формулах, а также roundtrips encode→decode `.docx`/`.xlsx`/`.pptx`. Байты экспортированных PDF разбираются независимым пакетом `pdf` Blood.
3. **Нативная сборка Windows:** компилируется на `windows-latest` через настоящий стек `ui` Blood, проверяется на наличие встроенного ресурса значка и прогоняется через дымовой тест CLI (`--version`, `--help`, `--write-samples`, конвертации и коды выхода при ошибках).
4. **Независимые проверки совместимости:** `scripts/validate_samples.py` открывает сгенерированные и сконвертированные файлы `.docx`, `.xlsx`, `.pptx`, `.pdf`, `.csv`, `.md` и нативные JSON с помощью `python-docx`, `openpyxl`, `python-pptx` и `pypdf`, проверяя стили, нумерацию, формулы, кэшированные значения, числовые форматы, геометрию слайдов и извлечённый текст.
5. **Визуальные проверки и проверки окна:** внеэкранные захваты `--headless-render` (скриншоты выше) и тест жизненного цикла Win32, охватывающий создание окна, захват `PrintWindow` и чистый выход по `WM_CLOSE`.

---

## Архитектура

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

Чистая логика, кодеки и переходы состояний не объявляют хостовых `needs`, поэтому выполняются на движке VM Blood; ввод-вывод ограничен оболочкой (`gui.blood`, `app_files.blood`) и CLI. Диаграммы слоёв, детали конвейеров OOXML/PDF, bootstrap TLS в Windows и компромиссы проекта описаны в [docs/ARCHITECTURE.md](../ARCHITECTURE.md).

---

## Поддержка форматов

| Формат | Студия | Импорт | Экспорт | Примечания |
|---|---|---|---|---|
| `.docx` | Writer | Да | Да | Стили, нумерация, выравнивание, свойства run, основные свойства, таблицы |
| `.pdf` | Writer | — | Да | PDF 1.4, A4, шрифты Type1 Helvetica/Courier, извлекаемый текст, сетки таблиц |
| `.md`, `.txt` | Writer | Да | Да | Заголовки, цитаты, блоки кода, списки, маркеры выделения, pipe-таблицы |
| `.html`, `.htm` | Writer | Да | — | Заголовки, абзацы, списки, цитаты, HTML-сущности и таблицы становятся содержимым Writer |
| `.bdoc` | Writer | Да | Да | Нативный JSON без потерь |
| `.xlsx` | Calc | Да | Да | Общие строки, формулы с кэшированными значениями, стили, несколько листов |
| `.csv`, `.tsv` | Calc | Да | Да | Экранирование по RFC 4180; при экспорте записываются вычисленные значения активного листа |
| `.bsheet` | Calc | Да | Да | Нативный JSON без потерь |
| `.pptx` | Slides | Да | Да | Образец слайдов, макет, тема, 16:9, текстовые фигуры DrawingML |
| `.bslides` | Slides | Да | Да | Нативный JSON без потерь |

Устаревшие бинарные форматы (`.doc`, `.xls`, `.ppt`) и зашифрованные архивы не поддерживаются. Полная матрица по каждой функции находится в [docs/COMPATIBILITY.md](../COMPATIBILITY.md).

---

## Документация

| Документ | Содержание |
|---|---|
| [Руководство пользователя](../USER_GUIDE.md) | Обзор студий, справочник формул, горячие клавиши, примеры CLI, устранение неполадок |
| [Архитектура](../ARCHITECTURE.md) | Слои, карта модулей, конвейеры OOXML/PDF, bootstrap Windows, точки расширения |
| [Матрица совместимости](../COMPATIBILITY.md) | Статус импорта/экспорта/сохранения для каждого формата и функции |
| [Участие в разработке](../../CONTRIBUTING.md) | Настройка окружения, соглашения по коду, ворота качества, процесс выпуска |
| [Список изменений](../../CHANGELOG.md) | История релизов в формате Keep a Changelog |
| [Политика безопасности](../../SECURITY.md) | Поддерживаемые версии и приватное сообщение об уязвимостях |
| [Поддержка](../../SUPPORT.md) | Где задавать вопросы и сообщать о проблемах |
| [Кодекс поведения](../../CODE_OF_CONDUCT.md) | Ожидания сообщества (Contributor Covenant 2.1) |

---

## Область применения и ограничения

Blood Office — это объёмное нативное приложение, а не функционально полный клон Microsoft Office. Намеренные границы текущих моделей и кодеков:

- **Writer:** форматирование хранится на уровне абзаца (один стиль, флаг полужирного/курсива/подчёркивания, размер и цвет); таблицы хранят один флаг полужирного начертания/выравнивания на ячейку. Плавающие изображения, колонтитулы, сноски, отслеживание правок и встроенные шрифты не сохраняются при двустороннем переносе; встроенные run из внешних файлов `.docx` при импорте сглаживаются.
- **Calc:** формулы вычисляются по ячейке по требованию с защитой от глубины циклов; правила условного форматирования сохраняются в нативном формате `.bsheet`, но пока не при экспорте в `.xlsx`. Ссылки между листами, именованные диапазоны, сводные таблицы, диаграммы и макросы не реализованы. Ширина столбцов на экране фиксирована.
- **Slides:** слайды строятся вокруг текстовых заполнителей, заметок докладчика, фонов и акцентов; свободные фигуры, встроенные медиа и анимации выходят за рамки, а заметки докладчика не записываются в `.pptx`.
- **Платформа:** сам Blood находится в пре-альфе, а `ui` в Windows — экспериментальный upstream (D3D12 + DirectWrite).

---

## Участие в разработке

Issues и pull request'ы приветствуются. Начните с [CONTRIBUTING.md](../../CONTRIBUTING.md), используйте формы issue для отчётов об ошибках и запросов функций и прогоните перечисленные там ворота качества перед открытием pull request. Вопросы безопасности следует решать в соответствии с [SECURITY.md](../../SECURITY.md).

## Star History

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="../assets/star-history-dark.png">
    <source media="(prefers-color-scheme: light)" srcset="../assets/star-history-light.png">
    <img src="../assets/star-history-dark.png" width="1200" alt="Blood Office GitHub star history">
  </picture>
</p>

---

## Лицензия и авторы

[Лицензия MIT](../../LICENSE).

Создано для экосистемы языка [Blood](https://github.com/anomalyco/blood) (Blood лицензирован по MIT, `anomalyco/blood`, компилятор и пакеты `v0.0.30`). Используются официальные рантайм-пакеты Blood `ui`, `ui.app`, `ui.desktop`, `zip` и `xml`, а также пакет `pdf` для тестовой проверки.
