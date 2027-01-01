<div align="center">

<img src="../../assets/icon/blood-office.png" width="120" height="120" alt="סמל Blood Office">

# Blood Office

[![CI](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml/badge.svg?branch=main)](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml)
[![Release](../assets/badges/release.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Windows](../assets/badges/windows.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Linux](../assets/badges/linux.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![macOS](../assets/badges/macos.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Downloads](../assets/badges/downloads.svg)](https://github.com/saboorsarem/Blood-Office/releases)
[![כוכבים](../assets/badges/stars.svg)](https://github.com/saboorsarem/Blood-Office/stargazers)
[![רישיון: MIT](../assets/badges/license.svg)](../../LICENSE)
[![Blood 0.0.30](../assets/badges/blood.svg)](https://github.com/anomalyco/blood)
[![אתר הפרויקט](../assets/badges/site.svg)](https://saboorsarem.com)
[![Featured on blood.so](../assets/badges/bloodso.svg)](https://blood.so/)

**חבילת תוכנה משרדית נייטיבית לשולחן העבודה — Writer, Calc ו-Slides — הכתובה בשפת התכנות [Blood](https://github.com/anomalyco/blood).**

</div>

## בחירת שפה

<a href="../../README.md">English</a> · <a href="README.es.md">Español</a> · <a href="README.pt.md">Português</a> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <strong>עברית</strong> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a> · <a href="README.prs.md">دری</a>

<p align="center">
  <a href="https://x.com/saborsarem"><img src="../assets/badges/x-follow-us.svg" alt="עקבו אחרינו ברשת X"></a>
</p>

Blood Office מריץ שלושה סטודיואים מלאים למסמכים בתוך חלון אחד עם האצת GPU, על גבי החבילות `ui` / `ui.app` / `ui.desktop` של Blood עצמה (Win32 + Direct3D 12 + DirectWrite ב-Windows). מודלי המסמכים, מנוע הנוסחאות של הגיליונות, מקודדי OpenXML, תמיכת CSV/Markdown וכותב ה-PDF 1.4 הם קובצי מקור Blood טהורים — בלי Electron, בלי מנוע דפדפן ובלי סביבת ריצה של C#‎ או Python ביישום.

> **מצב השפה:** Blood עדיין בשלב pre-alpha. Blood Office מקבע את הקומפיילר והחבילות לגרסה **`0.0.30`** ב-`package.blood` וב-`package.lock`.


---

## תוכן העניינים

- [צילומי מסך](#צילומי-מסך)
- [סטודיואים](#סטודיואים)
- [הורדה והתחלה מהירה](#הורדה-והתחלה-מהירה)
- [ממשק שורת הפקודה](#ממשק-שורת-הפקודה)
- [בנייה מקוד המקור](#בנייה-מקוד-המקור)
- [בדיקות ואימות](#בדיקות-ואימות)
- [ארכיטקטורה](#ארכיטקטורה)
- [תמיכה בפורמטים](#תמיכה-בפורמטים)
- [תיעוד](#תיעוד)
- [היקף ומגבלות](#היקף-ומגבלות)
- [תרומה לקוד](#תרומה-לקוד)
- [Star History](#star-history)
- [רישיון ותודות](#רישיון-ותודות)

---

## צילומי מסך

מוצגים באמצעות צינור העיבוד הנייטיבי Direct3D 12 + DirectWrite של Blood Office (חלון ‎1440×900‎ בקנה מידה ‎2×‎):

| Writer | Calc |
|---|---|
| ![Blood Office Writer](../screenshots/writer.png) | ![Blood Office Calc](../screenshots/calc.png) |

| Slides | מצב Present |
|---|---|
| ![Blood Office Slides](../screenshots/slides.png) | ![Blood Office במצב Present](../screenshots/present.png) |

---

## סטודיואים

### Writer — `src/model.blood`, `src/docx.blood`, `src/pdfout.blood`

- סגנונות פסקה (Normal, Title, Subtitle, Heading 1–3, Quote, Code), יישור (שמאל, מרכז, ימין, מוצדק), הדגשה, נטוי, קו תחתון, התאמת גודל גופן, צבעי טקסט, ורשימות תבליטים וממוספרות.
- עריכה ישירה בדף, נווט מתאר המסמך, חיפוש והחלפה, וסטטיסטיקות חיות של מילים/תווים/פסקאות/עמודים.
- טבלאות עם שורות ועמודות ניתנות לעריכה, מתג לשורת כותרת, הדגשה ויישור לכל תא, ובחירת תאים; הן מיוצאות כטבלאות Word אמיתיות, מוצגות כרשתות ב-PDF, ועוברות השבה דרך טבלאות pipe של Markdown.
- קורא וכותב **`.docx` (WordprocessingML)** עם סגנונות בשמות, הגדרות מספור, מאפייני קטעי טקסט (runs) ומאפייני מסמך; כמו כן **Markdown**, טקסט פשוט, **`.bdoc`** המקורי, וייצוא **PDF 1.4** מרובה עמודים (גופני Helvetica/Courier מסוג Type1, קידוד WinAnsi, טבלת xref, מספרי עמודים).

### Calc — `src/calc_model.blood`, `src/formula.blood`, `src/xlsx.blood`, `src/csvcodec.blood`

- חוברות עם גיליונות מרובים ולשוניות גיליון (הוספה, שינוי שם, הסרה, מעבר), הוספה/מחיקת שורות, מיון שמתחשב בערכים מספריים, AutoSum, הדגשה, מילויים, יישור, וחמש תבניות מספר.
- סרגל נוסחאות עם תוצאות חיות, ניווט בחצי מקלדת, בחירה בלחיצה, ומנוע נוסחאות מסוג ירידה רקורסיבי שתומך בהפניות (`A1`, `$B$2`), טווחים, חשבון, `%`, השוואות, שרשור `&`, ויותר מ-30 פונקציות (`SUM`, `AVERAGE`, `IF`, `IFERROR`, `AND`, `OR`, `NOT`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `ROUND`, `MOD`, `POWER`, `SQRT`, `CONCAT`, `LEFT`, `RIGHT`, `MID`, `FIND`, `SEARCH`, `SUBSTITUTE`, `VALUE`, `ISNUMBER`, `ISTEXT`, …) עם טיפול בשגיאות `#DIV/0!`, `#NAME?`, `#REF!`, `#CYCLE!`, `#NUM!` ו-`#VALUE!`.
- כללי עיצוב מותנה לכל עמודה (מעל / מתחת / שווה למספר, עם בורר צבעים) שמדגישים תאים תואמים על בסיס הערך המחושב שלהם; הכללים נשמרים בפורמט `.bsheet` המקורי.
- קורא וכותב **`.xlsx` (SpreadsheetML)** עם מחרוזות משותפות, תאי נוסחה וערכים שמורים (cached), חלקים מרובי גיליונות, והשבה של עיצובים (`numFmt`, יישור, הדגשה); כמו כן **CSV/TSV** (ציטוט לפי RFC 4180, שדות מרובי שורות, טיפול ב-BOM) ואת **`.bsheet`** המקורי.

### Slides — `src/slides_model.blood`, `src/pptx.blood`

- שישה פריסות (Title Slide, Title + Content, Two Column, Section, Quote, Blank), חמש ערכות נושא מוכנות, הערות מרצה, מסילת שקופיות עם הוספה/שכפול/מחיקה/סידור מחדש, ועריכה ישירה על בד 16:9.
- מצב **Present** במסך מלא עם ניווט במקלדת (`←` `→` `Enter` `PageUp` `PageDown` `Esc`).
- קורא וכותב **`.pptx` (PresentationML)** עם שקופית אם (master), פריסה, ערכת נושא, גודל שקופית 16:9, צורות טקסט ותבליטים של DrawingML, צבעים מותאמי ניגודיות, ורקעים אחידים; כמו כן את **`.bslides`** המקורי.

### מעטפת משותפת — `src/gui.blood`, `src/app_state.blood`, `src/app_files.blood`, `src/cli.blood`

- שלושת המסמכים נשארים פתוחים בו-זמנית; מעבר בין Writer / Calc / Slides לעולם לא משליך עבודה.
- כפתורי ביטול / ביצוע חזרה (Undo / Redo) בסרגל העליון, היסטוריית ביטול/ביצוע חזרה נפרדת לכל סטודיו, דיאלוגי פתיחה/שמירה מקוריים של Win32 באמצעות `ui.desktop`, קיצורי מקלדת (`Ctrl+S`, `Ctrl+Shift+S`, `Ctrl+O`, `Ctrl+N`, `Ctrl+Z`, `Ctrl+Y`, `Esc`), סרגל מצב, דיאלוגים מודאליים, תבניות פתיחה, והמרה אצווה דרך שורת הפקודה.
- סמל יישום מקורי (לוגו Blood Office המרובע-מעוגל השקוף) המוטמע כמשאב סמל של Windows ומוחל על החלון, שורת המשימות ומחליף ה-Alt+Tab בזמן ריצה.

---

## הורדה והתחלה מהירה

### מהדורת Windows מוכנה מראש

1. הורידו את **`blood-office-windows-x86_64.zip`** מתוך [המהדורה האחרונה](https://github.com/saboorsarem/Blood-Office/releases/latest).
2. אפשר לאמת אותו מול `SHA256SUMS.txt` מאותה מהדורה:

   ```powershell
   certutil -hashfile blood-office-windows-x86_64.zip SHA256
   ```

3. חלצו את הארכיון והריצו את `blood-office.exe`. החבילה כוללת את `README.md`, `LICENSE`, `CHANGELOG.md` ומסמכים לדוגמה.

**דרישות:** Windows 10/11 x86-64 עם Direct3D 12 — גם מעבד גרפי חומרתי וגם מתאם התוכנה המובנה WARP עובדים.

---

## ממשק שורת הפקודה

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

| סטודיו | קלטים להמרה | פלטים להמרה |
|---|---|---|
| Writer | `.docx`, `.md`, `.markdown`, `.txt`, `.bdoc` | `.docx`, `.pdf`, `.md`, `.txt`, `.bdoc` |
| Calc | `.xlsx`, `.csv`, `.tsv`, `.bsheet` | `.xlsx`, `.csv`, `.tsv`, `.bsheet` |
| Slides | `.pptx`, `.bslides` | `.pptx`, `.bslides` |

קודי יציאה: `0` הצלחה, `1` כשל המרה או קלט/פלט, `2` שימוש לא תקין. ראו [מדריך המשתמש](../USER_GUIDE.md) לדוגמאות ולתהליכי עבודה.

---

## בנייה מקוד המקור

מנהל החבילות של Blood מוריד את `ui`, `ui.app`, `ui.desktop`, `zip` ו-`xml` מ-`anomalyco/blood` בתג `v0.0.30` (`source: .Blood`, נעול ב-`package.lock`). `pdf` היא תלות לבדיקות בלבד, המשמשת לבדיקה צולבת של PDF שיוצאו.

### Windows — Visual Studio C++ Build Tools (התהליך הרגיל)

פתחו **x64 Native Tools Command Prompt for VS 2022** עם Clang 16+ ו-`lld-link.exe` ב-`PATH`:

```bat
blood pkg lock
blood check
blood lint src/
blood test --engine vm --all-reaching
blood build office.main -o blood-office.exe
blood-office.exe
```

### Windows — LLVM עצמאי + Windows SDK (בלי CRT של Visual Studio)

אם במכונה שלכם יש Clang/LLVM ואת ה-Windows 10/11 SDK אבל אין כותרות CRT של MSVC או ספריות ייבוא, השתמשו באתחול העצמאי שב-`build-support/win/` וב-`scripts/windows_toolchain.py`:

```sh
python scripts/windows_toolchain.py setup     # build CRT import/startup libs into .blood-win/crt-libs
python scripts/windows_toolchain.py check     # blood check --all-errors
python scripts/windows_toolchain.py lint src/
python scripts/windows_toolchain.py test      # blood test --engine vm --all-reaching
python scripts/windows_toolchain.py build     # native office.main -> .blood-win/blood-office.exe (+ PE TLS fixup)
python scripts/windows_toolchain.py run -- --write-samples examples
```

אתחול עצמאי זה מספק מעטפות כותרות CRT (כולל `intrin.h` שמפנה אל ה-`immintrin.h` של Clang עצמו, כך שה-`wchar.h` של SDK 26100 רואה את טיפוסי AVX2 בלי כותרות האסמבלי המוטבע של MSVC), `mainCRTStartup` שמריץ את האתחולים `.CRT$XCA`…`.CRT$XCZ`, `__chkstk` אמיתי שבודק עמודי זיכרון, עוגני TLS, `wmemchr` חלופי עבור אתרי קריאה מסוג `dllimport` ב-ucrt 26100, ספריות ייבוא נקיות שנוצרו מהייצוא של ה-DLL של המערכת, ותיקון PE אחרי קישור שמכוון את `_tls_used` אל גבולות ה-`.tls` המקושרים. הסקריפט גם מתקין את מעטפות הכותרות בתוך עץ ה-include של משאבי Clang ובונה משגר קטן נטול CRT (`scripts/cc_include_shim.c`) שמקדים אותן באמצעות `-I` לפני סריקת ה-C של חבילות החוץ של Blood. ה-CI ב-`windows-latest` משתמש בדיוק בנתיב `python scripts/windows_toolchain.py build -o blood-office.exe` הזה. עוטפי PowerShell זמינים בקבצים `scripts/build-windows.ps1` ו-`scripts/test-windows.ps1`. ראו [docs/ARCHITECTURE.md](../ARCHITECTURE.md#5-windows-native-bootstrap) לנימוק הטכני.

את סמל קובץ ההרצה ואת מסייע סמל החלון בזמן ריצה מספקת החבילה עצמה: `package.blood` מקשר את `assets/icon/blood-office.res.lib` (מהודר מ-`blood-office.rc` + `blood-office.ico`) ומהדר את `build-support/icon/window_icon.c`. אחרי שינוי הלוגו, החישו מחדש את קובץ ה-ICO, את קובץ המשאבים ואת המיתוג לווב עם `python scripts/build_icon_res.py --web`.

### macOS ו-Linux

השתמשו בתהליך הרגיל של Blood (`blood pkg lock && blood test --engine vm --all-reaching && blood build office.main -o blood-office`) עם דרישות ה-`pkg/ui` מהמקור (upstream):

- **macOS 15+ על Apple Silicon:** Xcode Command Line Tools 16.3+.
- **Linux x86-64:** Clang 19+, דרייבר Vulkan, `wgpu-native` v29, וחבילות פיתוח עבור Wayland, XCB, xkbcommon, FreeType, HarfBuzz ו-Fontconfig.

דיאלוגי קבצים מקוריים באמצעות `ui.desktop` ממומשים ב-Windows וב-macOS. בלינוקס, `ui.desktop` מהמקור מחזיר `Unsupported` עבור דיאלוגים, ולכן השתמשו שם ב-`--convert` וב-`--write-samples`.

---

## בדיקות ואימות

```sh
blood test --engine vm --all-reaching     # 30 unit, roundtrip, formula, codec, and state tests
blood lint src/                           # static lint (exit 0, no warnings)
python scripts/validate_samples.py <dir>  # independent parser validation of generated files
```

מה נבדק בכל push ו-pull request ([`.github/workflows/windows.yml`](../../.github/workflows/windows.yml)):

1. **ניתוח סטטי:** `blood pkg lock`, `blood check` ו-`blood lint src/`.
2. **מאגר הבדיקות של ה-VM של Blood (30 בדיקות):** מודלי מסמכים, השבות (roundtrips) של Markdown/CSV/JSON, מעברי מצב של ביטול/ביצוע חזרה ומצבי GUI טהורים, קדימויות/פונקציות/מעגלים/טיפול בשגיאות בנוסחאות, והשבות של קידוד ופענוח עבור `.docx`/`.xlsx`/`.pptx`. את בתי ה-PDF שיוצאו מנתחת חבילת ה-`pdf` העצמאית של Blood.
3. **בנייה נייטיבית ל-Windows:** מהודרת ב-`windows-latest` דרך מחסנית ה-`ui` האמיתית של Blood, נבדקת לקיום משאב סמל מוטמע, ומנוסית בבדיקת עשן של ה-CLI (`--version`, `--help`, `--write-samples`, המרות, וקודי יציאה של שגיאות).
4. **בדיקות אינטראופרביליות עצמאיות:** `scripts/validate_samples.py` פותח את קובצי ה-`.docx`, `.xlsx`, `.pptx`, `.pdf`, `.csv`, `.md` וה-JSON המקוריים שנוצרו ושהומרו עם `python-docx`, `openpyxl`, `python-pptx` ו-`pypdf`, ומאמת סגנונות, מספור, נוסחאות, ערכים שמורים, תבניות מספר, גאומטריית שקופיות וטקסט שחולץ.
5. **בדיקות ויזואליות ושל חלונות:** לכידות `--headless-render` מחוץ למסך (צילומי המסך לעיל) ובדיקת מחזור חיים של Win32 שמכסה יצירת חלון, לכידת `PrintWindow` ויציאה נקייה ב-`WM_CLOSE`.

---

## ארכיטקטורה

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

לוגיקה טהורה, מקודדים ומעברי מצב לא מכריזים על `needs` של מארח, ולכן הם רצים על מנוע ה-VM של Blood; קלט/פלט מוגבל למעטפת (`gui.blood`, `app_files.blood`) ול-CLI. קראו [docs/ARCHITECTURE.md](../ARCHITECTURE.md) לדיאגרמות שכבות, לפרטי צינורות OOXML/PDF, לאתחול ה-TLS של Windows ולהתפשרויות העיצוב.

---

## תמיכה בפורמטים

| פורמט | סטודיו | ייבוא | ייצוא | הערות |
|---|---|---|---|---|
| `.docx` | Writer | כן | כן | סגנונות, מספור, יישור, מאפייני קטעי טקסט, מאפייני ליבה, טבלאות |
| `.pdf` | Writer | — | כן | PDF 1.4, A4, גופני Helvetica/Courier מסוג Type1, טקסט ניתן לחילוץ, רשתות טבלאות |
| `.md`, `.txt` | Writer | כן | כן | כותרות, ציטוטים, גדרות קוד, רשימות, סימני הדגשה, טבלאות pipe |
| `.html`, `.htm` | Writer | כן | — | כותרות, פסקאות, רשימות, ציטוטים, ישויות וטבלאות הופכים לתוכן Writer |
| `.bdoc` | Writer | כן | כן | JSON מקורי ללא אובדן |
| `.xlsx` | Calc | כן | כן | מחרוזות משותפות, נוסחאות עם ערכים שמורים, סגנונות, גיליונות מרובים |
| `.csv`, `.tsv` | Calc | כן | כן | ציטוט לפי RFC 4180; הייצוא כותב את הערכים המחושבים של הגיליון הפעיל |
| `.bsheet` | Calc | כן | כן | JSON מקורי ללא אובדן |
| `.pptx` | Slides | כן | כן | שקופית אם, פריסה, ערכת נושא, 16:9, צורות טקסט של DrawingML |
| `.bslides` | Slides | כן | כן | JSON מקורי ללא אובדן |

פורמטים בינאריים ישנים (`.doc`, `.xls`, `.ppt`) וארכיונים מוצפנים אינם נתמכים. המטריצה המלאה תכונה-אחר-תכונה נמצאת ב-[docs/COMPATIBILITY.md](../COMPATIBILITY.md).

---

## תיעוד

| מסמך | תוכן |
|---|---|
| [מדריך למשתמש](../USER_GUIDE.md) | סיורים בסטודיואים, חומר עזר לנוסחאות, קיצורי מקלדת, דוגמאות CLI, פתרון תקלות |
| [ארכיטקטורה](../ARCHITECTURE.md) | שכבות, מפת מודולים, צינורות OOXML/PDF, אתחול Windows, נקודות הרחבה |
| [מטריצת תאימות](../COMPATIBILITY.md) | מצב ייבוא/ייצוא/שימור לכל פורמט ותכונה |
| [תרומה לקוד](../../CONTRIBUTING.md) | הקמת סביבת פיתוח, מוסכמות קידוד, שערי איכות, תהליך שחרור |
| [יומן שינויים](../../CHANGELOG.md) | היסטוריית מהדורות בפורמט Keep a Changelog |
| [מדיניות אבטחה](../../SECURITY.md) | גרסאות נתמכות ודיווח פרטי על פגיעויות |
| [תמיכה](../../SUPPORT.md) | היכן לשאול שאלות ולדווח על בעיות |
| [קוד התנהגות](../../CODE_OF_CONDUCT.md) | הציפיות מהקהילה (Contributor Covenant 2.1) |

---

## היקף ומגבלות

Blood Office הוא יישום נייטיבי משמעותי, לא שיבוט של Microsoft Office עם כל התכונות. גבולות מכוונים של המודלים והמקודדים הנוכחיים:

- **Writer:** העיצוב נשמר לכל פסקה (סגנון אחד, דגל מודגש/נטוי/קו תחתון, גודל וצבע); טבלאות שומרות דגל אחד של מודגש/יישור לכל תא. תמונות צפות, כותרות עליונות/תחתונות, הערות שוליים, מעקב שינויים וגופנים מוטמעים אינם נשמרים בהשבה; קטעי טקסט מוטמעים מקובצי `.docx` חיצוניים ממוטחים בייבוא.
- **Calc:** נוסחאות מחושבות לכל תא לפי דרישה עם שומר עומק מעגלים; כללי עיצוב מותנה נשמרים בפורמט `.bsheet` המקורי, ועדיין לא בייצוא של `.xlsx`. הפניות בין גיליונות, שמות מוגדרים, טבלאות צירים, תרשימים ומאקרואים אינם ממומשים. רוחב העמודות קבוע על המסך.
- **Slides:** השקופיות בנויות סביב מצייני מקום לטקסט, הערות מרצה, רקעים והדגשות; צורות חופשיות, מדיה מוטמעת ואנימציות מחוץ להיקף, והערות המרצה אינן נכתבות אל `.pptx`.
- **פלטפורמה:** Blood עצמה עדיין בשלב pre-alpha, וה-`ui` ב-Windows ניסיוני במקור (D3D12 + DirectWrite).

---

## תרומה לקוד

Issues ו-pull requests מתקבלים בברכה. התחילו מ-[CONTRIBUTING.md](../../CONTRIBUTING.md), השתמשו בטפסי ה-Issue לדיווחי באגים ולבקשות תכונות, והריצו את שערי האיכות המפורטים שם לפני פתיחת pull request. סוגיות אבטחה יטופלו לפי [SECURITY.md](../../SECURITY.md).

## Star History

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="../assets/star-history-dark.png">
    <source media="(prefers-color-scheme: light)" srcset="../assets/star-history-light.png">
    <img src="../assets/star-history-dark.png" width="1200" alt="Blood Office GitHub star history">
  </picture>
</p>

---

## רישיון ותודות

[רישיון MIT](../../LICENSE).

נבנה עבור האקוסיסטם של שפת [Blood](https://github.com/anomalyco/blood) (Blood תחת רישיון MIT, `anomalyco/blood`, הקומפיילר והחבילות `v0.0.30`). משתמש בחבילות הריצה הרשמיות של Blood — `ui`, `ui.app`, `ui.desktop`, `zip` ו-`xml` — ובחבילת ה-`pdf` לאימות בבדיקות.
