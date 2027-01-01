<div align="center">

<img src="../../assets/icon/blood-office.png" width="120" height="120" alt="آیکون Blood Office">

# Blood Office

[![CI](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml/badge.svg?branch=main)](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml)
[![Release](../assets/badges/release.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Windows](../assets/badges/windows.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Linux](../assets/badges/linux.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![macOS](../assets/badges/macos.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Downloads](../assets/badges/downloads.svg)](https://github.com/saboorsarem/Blood-Office/releases)
[![ستاره‌ها](../assets/badges/stars.svg)](https://github.com/saboorsarem/Blood-Office/stargazers)
[![لایسنس: MIT](../assets/badges/license.svg)](../../LICENSE)
[![Blood 0.0.30](../assets/badges/blood.svg)](https://github.com/anomalyco/blood)
[![سایت پروژه](../assets/badges/site.svg)](https://saboorsarem.com)
[![Featured on blood.so](../assets/badges/bloodso.svg)](https://blood.so/)

**بسته‌ی نرم‌افزار اداری اصیل برای دسکتاپ — Writer، Calc و Slides — نوشته‌شده به زبان برنامه‌نویسی [Blood](https://github.com/anomalyco/blood).**

</div>

## انتخاب زبان

<a href="../../README.md">English</a> · <a href="README.es.md">Español</a> · <a href="README.pt.md">Português</a> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a> · <strong>دری</strong>

<p align="center">
  <a href="https://x.com/saborsarem"><img src="../assets/badges/x-follow-us.svg" alt="ما را در X دنبال کنید"></a>
</p>

Blood Office سه استودیوی کامل اسناد را در یک پنجره‌ی با شتاب‌دهی GPU اجرا می‌کند، روی بسته‌های خودِ زبان Blood یعنی `ui` / `ui.app` / `ui.desktop` (Win32 + Direct3D 12 + DirectWrite در ویندوز). مدل‌های سند، انجن فورمولای جدول‌های محاسباتی، انکودرهای OpenXML، پشتیبانی CSV/Markdown و تولیدکننده‌ی PDF 1.4 همگی فایل‌های منبع خالص Blood هستند — بدون Electron، بدون انجن براوزر و بدون محیط اجرای C#‎ یا Python در برنامه.

> **وضعیت زبان:** زبان Blood هنوز در مرحله‌ی pre-alpha است. Blood Office کمپایلر و بسته‌ها را روی نسخه‌ی **`0.0.30`** در `package.blood` و `package.lock` ثابت نگه می‌دارد.


---

## فهرست مطالب

- [تصویرهای صفحه](#تصویرهای-صفحه)
- [استودیوها](#استودیوها)
- [دانلود و شروع سریع](#دانلود-و-شروع-سریع)
- [واسط خط فرمان](#واسط-خط-فرمان)
- [ساخت از کود منبع](#ساخت-از-کود-منبع)
- [آزمایش و تصدیق](#آزمایش-و-تصدیق)
- [معماری](#معماری)
- [پشتیبانی از فورمت‌ها](#پشتیبانی-از-فورمتها)
- [مستندات](#مستندات)
- [ساحه و محدودیت‌ها](#ساحه-و-محدودیتها)
- [مشارکت](#مشارکت)
- [Star History](#star-history)
- [لایسنس و قدردانی‌ها](#لایسنس-و-قدردانیها)

---

## تصویرهای صفحه

با پایپ‌لاین اصلی Direct3D 12 + DirectWrite خودِ Blood Office رندر شده‌اند (پنجره‌ی ‎1440×900‎ در مقیاس ‎2×‎):

| Writer | Calc |
|---|---|
| ![Blood Office Writer](../screenshots/writer.png) | ![Blood Office Calc](../screenshots/calc.png) |

| Slides | حالت Present |
|---|---|
| ![Blood Office Slides](../screenshots/slides.png) | ![Blood Office در حالت Present](../screenshots/present.png) |

---

## استودیوها

### Writer — `src/model.blood`, `src/docx.blood`, `src/pdfout.blood`

- ستایل‌های پاراگراف (Normal، Title، Subtitle، Heading 1–3، Quote، Code)، هم‌ترازی (چپ، وسط، راست، هم‌ترازی از دو طرف)، توپر، مورب، خط زیر، تعیین اندازه‌ی فونت، رنگ‌های متن و فهرست‌های نشانه‌دار و شماره‌دار.
- ویرایش مستقیم روی صفحه، راهنمای مرور ساختار سند، جست‌وجو و جانشینی، و آمار زنده‌ی کلمه‌ها/حرف‌ها/پاراگراف‌ها/صفحه‌ها.
- جدول‌ها با سطرها و کالم‌های قابل ویرایش، سوییچ سطر سرفصل، توپر و هم‌ترازی برای هر خانه، و انتخاب خانه‌ها؛ این جدول‌ها به‌شکل جدول‌های واقعی Word صادر می‌شوند، در PDF به‌شکل شبکه رندر می‌شوند و از طریق جدول‌های pipe در Markdown رفت‌وبرگشت می‌شوند.
- خواندن و نوشتن **`.docx` (WordprocessingML)** با ستایل‌های نام‌دار، تعریف‌های شماره‌گذاری، خاصیت‌های ران (run) و خاصیت‌های سند؛ همچنان **Markdown**، متن ساده، **`.bdoc`** بومی و صدور **PDF 1.4** چندصفحه‌ای (فونت‌های Helvetica/Courier از نوع Type1، انکودینگ WinAnsi، جدول xref، شماره‌گذاری صفحه‌ها).

### Calc — `src/calc_model.blood`, `src/formula.blood`, `src/xlsx.blood`, `src/csvcodec.blood`

- دفترهای کاری چندورقی با تب‌های ورق (افزودن، تغییر نام، حذف، تبدیل)، درج/حذف سطرها، مرتب‌سازی با در نظر گرفتن ارقام، AutoSum، توپر، فیل‌ها، هم‌ترازی و پنج فورمت عددی.
- نوار فورمولا با نتیجه‌های زنده، حرکت با کلیدهای فلش، انتخاب با کلیک، و انجن فورمولای بازگشتی-نزولی که ارجاع‌ها (`A1`, `$B$2`)، محدوده‌ها، حساب، `%`، مقایسه‌ها، الحاق با `&` و بیش از 30 فنکشن (`SUM`, `AVERAGE`, `IF`, `IFERROR`, `AND`, `OR`, `NOT`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `ROUND`, `MOD`, `POWER`, `SQRT`, `CONCAT`, `LEFT`, `RIGHT`, `MID`, `FIND`, `SEARCH`, `SUBSTITUTE`, `VALUE`, `ISNUMBER`, `ISTEXT`, …) را پوشش می‌دهد، با مدیریت خطاهای `#DIV/0!`، `#NAME?`، `#REF!`، `#CYCLE!`، `#NUM!` و `#VALUE!`.
- قواعد فورمت‌بندی شرطی به‌ازای هر کالم (بیشتر از / کمتر از / مساوی یک عدد، همراه با انتخاب‌گر رنگ) که خانه‌های منطبق را از ارزش محاسبه‌شده‌ی آنها برجسته می‌کنند؛ قواعد در فورمت بومی `.bsheet` حفظ می‌شوند.
- خواندن و نوشتن **`.xlsx` (SpreadsheetML)** با رشته‌های مشترک، خانه‌های فورمولا همراه با نتیجه‌های کش‌شده، بخش‌های چندورقی و رفت‌وبرگشت ستیل‌ها (`numFmt`، هم‌ترازی، توپر)؛ همچنان **CSV/TSV** (نقل‌قول بر اساس RFC 4180، فیلدهای چندخطی، مدیریت BOM) و **`.bsheet`** بومی.

### Slides — `src/slides_model.blood`, `src/pptx.blood`

- شش لای‌اوت (Title Slide، Title + Content، Two Column، Section، Quote، Blank)، پنج تم آماده، یادداشت‌های سخنران، نوار اسلایدها با درج/تکثیر/حذف/ترتیب‌دهی دوباره، و ویرایش درجا روی بوم 16:9.
- حالت تمام‌صفحه‌ی **Present** با ناوبری کیبورد (`←` `→` `Enter` `PageUp` `PageDown` `Esc`).
- خواندن و نوشتن **`.pptx` (PresentationML)** با اسلاید اصلی (master)، لای‌اوت، تم، اندازه‌ی اسلاید 16:9، شکل‌های متنی و نشانه‌های DrawingML، رنگ‌های آگاه به تضاد و پس‌زمینه‌های یک‌رنگ؛ همچنان **`.bslides`** بومی.

### پوسته مشترک — `src/gui.blood`, `src/app_state.blood`, `src/app_files.blood`, `src/cli.blood`

- هر سه سند هم‌زمان باز می‌مانند؛ تبدیل بین Writer / Calc / Slides هیچ‌گاه کار را از دست نمی‌دهد.
- دکمه‌های واگرد / ازنو در بخش بالایی پوسته، تاریخچه‌ی جداگانه‌ی واگرد/ازنو برای هر استودیو، دیالوگ‌های اصلی Open/Save ویندوز از طریق `ui.desktop`، کلیدهای میان‌بر (`Ctrl+S`, `Ctrl+Shift+S`, `Ctrl+O`, `Ctrl+N`, `Ctrl+Z`, `Ctrl+Y`, `Esc`)، نوار حالت، دیالوگ‌های مودال، قالب‌های آغازین و تبدیل دسته‌ای از طریق CLI.
- آیکون اصلی برنامه (لوگوی مربع-گرد شفاف Blood Office) به‌حیث منبع آیکون ویندوز جاسازی شده و در زمان اجرا روی پنجره، نوار وظایف و مبادله‌گر Alt+Tab اعمال می‌شود.

---

## دانلود و شروع سریع

### نسخه آماده Windows

1. بسته‌ی **`blood-office-windows-x86_64.zip`** را از [آخرین انتشار](https://github.com/saboorsarem/Blood-Office/releases/latest) دانلود کنید.
2. در صورت صلاحدید، آن را با `SHA256SUMS.txt` از همان انتشار تأیید کنید:

   ```powershell
   certutil -hashfile blood-office-windows-x86_64.zip SHA256
   ```

3. آرشیو را استخراج کنید و `blood-office.exe` را اجرا کنید. این بسته شامل `README.md`، `LICENSE`، `CHANGELOG.md` و اسناد نمونه است.

**متطلبات:** Windows 10/11 x86-64 با Direct3D 12 — هم GPU سخت‌افزاری کار می‌کند و هم آداپتور نرم‌افزاری داخلی WARP.

---

## واسط خط فرمان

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

| استودیو | ورودی‌های تبدیل | خروجی‌های تبدیل |
|---|---|---|
| Writer | `.docx`, `.md`, `.markdown`, `.txt`, `.bdoc` | `.docx`, `.pdf`, `.md`, `.txt`, `.bdoc` |
| Calc | `.xlsx`, `.csv`, `.tsv`, `.bsheet` | `.xlsx`, `.csv`, `.tsv`, `.bsheet` |
| Slides | `.pptx`, `.bslides` | `.pptx`, `.bslides` |

کودهای خروج: `0` موفقیت، `1` شکست تبدیل یا ورودی/خروجی، `2` استعمال نادرست. برای مثال‌ها و سیرهای کار [راهنمای کاربر](../USER_GUIDE.md) را ببینید.

---

## ساخت از کود منبع

مدیر بسته‌ی Blood بسته‌های `ui`، `ui.app`، `ui.desktop`، `zip` و `xml` را از `anomalyco/blood` در تگ `v0.0.30` (`source: .Blood`، قفل‌شده در `package.lock`) می‌گیرد. `pdf` وابستگی مخصوص آزمایش است که برای تطبیق متقاطع PDFهای صادرشده به کار می‌رود.

### Windows — Visual Studio C++ Build Tools (روش معیاری)

**x64 Native Tools Command Prompt for VS 2022** را با Clang 16+ و `lld-link.exe` روی `PATH` باز کنید:

```bat
blood pkg lock
blood check
blood lint src/
blood test --engine vm --all-reaching
blood build office.main -o blood-office.exe
blood-office.exe
```

### Windows — LLVM مستقل + Windows SDK (بدون CRT ویژه Visual Studio)

اگر کمپیوتر شما Clang/LLVM و Windows 10/11 SDK را دارد اما هدرفایل‌های CRT مربوط MSVC یا کتابخانه‌های ایمپورت را ندارد، از بوت‌استرپ خوداتکای موجود در `build-support/win/` و `scripts/windows_toolchain.py` استفاده کنید:

```sh
python scripts/windows_toolchain.py setup     # build CRT import/startup libs into .blood-win/crt-libs
python scripts/windows_toolchain.py check     # blood check --all-errors
python scripts/windows_toolchain.py lint src/
python scripts/windows_toolchain.py test      # blood test --engine vm --all-reaching
python scripts/windows_toolchain.py build     # native office.main -> .blood-win/blood-office.exe (+ PE TLS fixup)
python scripts/windows_toolchain.py run -- --write-samples examples
```

این بوت‌استرپ شیم‌های هدرفایل CRT را فراهم می‌کند (شامل `intrin.h` که به `immintrin.h` خود Clang ارجاع می‌دهد تا `wchar.h` مربوط SDK 26100 نوع‌های AVX2 را بدون هدرفایل‌های اسمبلی درون‌خطی MSVC ببیند)، `mainCRTStartup`ای که مبتدیل‌کننده‌های `.CRT$XCA`…`.CRT$XCZ` را اجرا می‌کند، `__chkstk` واقعی که صفحات را آزمایش می‌کند، لنگرگاه‌های TLS، `wmemchr` بدلی برای سایت‌های فراخوانی `dllimport` در ucrt 26100، کتابخانه‌های ایمپورت پاک که از ایکسپورت‌های DLLهای سیستم تولید شده‌اند، و اصلاح PE پس از لینک که `_tls_used` را به حدود `.tls` لینک‌شده اشاره می‌دهد. اسکریپت هم‌چنین شیم‌های هدرفایل را داخل درخت include منابع Clang نصب می‌کند و لانچر کوچک بدون CRT (`scripts/cc_include_shim.c`) را می‌سازد که پیش از اسکن C بسته‌های بیرونی Blood آنها را با `-I` در آغاز می‌افزاید. CI روی `windows-latest` همین مسیر `python scripts/windows_toolchain.py build -o blood-office.exe` را استفاده می‌کند. رپرهای PowerShell به‌شکل `scripts/build-windows.ps1` و `scripts/test-windows.ps1` موجودند. برای توجیه فنی [docs/ARCHITECTURE.md](../ARCHITECTURE.md#5-windows-native-bootstrap) را ببینید.

آیکون فایل اجرایی و کمک‌کننده‌ی آیکون پنجره در زمان اجرا جزو خود بسته‌اند: `package.blood` به `assets/icon/blood-office.res.lib` (کمپایل‌شده از `blood-office.rc` + `blood-office.ico`) لینک می‌دهد و `build-support/icon/window_icon.c` را کمپایل می‌کند. پس از تغییر لوگو، ICO، فایل منابع و برندینگ وب را با `python scripts/build_icon_res.py --web` دوباره تولید کنید.

### macOS و Linux

روش معیاری Blood (`blood pkg lock && blood test --engine vm --all-reaching && blood build office.main -o blood-office`) را با متطلبات `pkg/ui` منبع اصلی به کار ببرید:

- **macOS 15+ روی Apple Silicon:** Xcode Command Line Tools 16.3+.
- **Linux x86-64:** Clang 19+، درایور Vulkan، `wgpu-native` v29 و بسته‌های انکشافی برای Wayland، XCB، xkbcommon، FreeType، HarfBuzz و Fontconfig.

دیالوگ‌های اصلی فایل از طریق `ui.desktop` در ویندوز و macOS پیاده‌سازی شده‌اند. در لینوکس، `ui.desktop` منبع اصلی برای دیالوگ‌ها `Unsupported` برمی‌گرداند، پس آنجا از `--convert` و `--write-samples` استفاده کنید.

---

## آزمایش و تصدیق

```sh
blood test --engine vm --all-reaching     # 30 unit, roundtrip, formula, codec, and state tests
blood lint src/                           # static lint (exit 0, no warnings)
python scripts/validate_samples.py <dir>  # independent parser validation of generated files
```

آنچه در هر پوش و هر درخواست ادغام آزمایش و تصدیق می‌شود ([`.github/workflows/windows.yml`](../../.github/workflows/windows.yml)):

1. **تحلیل ساکن:** `blood pkg lock`، `blood check` و `blood lint src/`.
2. **مجموعه آزمون‌های VM زبان Blood (30 آزمون):** مدل‌های اسناد، رفت‌وبرگشت‌های Markdown/CSV/JSON، انتقال‌های حالت واگرد/ازنو و حالت‌های خالص GUI، اولویت/فنکشن‌ها/حلقه‌ها/مدیریت خطای فورمولاها، و رفت‌وبرگشت‌های رمزگذاری و رمزگشایی برای `.docx`/`.xlsx`/`.pptx`. بایت‌های PDF صادرشده توسط بسته‌ی مستقل `pdf` زبان Blood تجزیه می‌شوند.
3. **ساخت اصلی ویندوز:** روی `windows-latest` از طریق استک واقعی `ui` زبان Blood کمپایل می‌شود، برای وجود منبع آیکون جاسازی‌شده بررسی می‌شود و با آزمون دود CLI (`--version`، `--help`، `--write-samples`، تبدیل‌ها و کودهای خروج خطا) آزموده می‌شود.
4. **بررسی‌های مستقل توافق‌پذیری:** `scripts/validate_samples.py` فایل‌های تولیدشده و تبدیل‌شده‌ی `.docx`، `.xlsx`، `.pptx`، `.pdf`، `.csv`، `.md` و JSON بومی را با `python-docx`، `openpyxl`، `python-pptx` و `pypdf` باز می‌کند و ستیل‌ها، شماره‌گذاری، فورمولاها، ارزش‌های کش‌شده، فورمت‌های عدد، هندسه‌ی اسلایدها و متن استخراج‌شده را تصدیق می‌کند.
5. **بررسی‌های بصری و پنجره:** تصاویر گرفته‌شده به‌واسطه‌ی `--headless-render` بیرون از صفحه (تصویرهای صفحه بالا) و آزمون چرخه‌ی حیات Win32 که ایجاد پنجره، گرفتن `PrintWindow` و خروج تمیز با `WM_CLOSE` را پوشش می‌دهد.

---

## معماری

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

منطق خالص، انکودرها و انتقال‌های حالت هیچ `needs` میزبانی را اعلان نمی‌کنند، پس روی انجن VM زبان Blood اجرا می‌شوند؛ ورودی/خروجی به پوسته (`gui.blood`, `app_files.blood`) و CLI محدود است. برای نمودارهای لایه‌ها، تفصیل پایپ‌لاین‌های OOXML/PDF، بوت‌استرپ TLS ویندوز و جانب‌داری‌های طراحی [docs/ARCHITECTURE.md](../ARCHITECTURE.md) را بخوانید.

---

## پشتیبانی از فورمت‌ها

| فورمت | استودیو | امپورت | ایکسپورت | یادداشت‌ها |
|---|---|---|---|---|
| `.docx` | Writer | آری | آری | ستیل‌ها، شماره‌گذاری، هم‌ترازی، خاصیت‌های ران، خاصیت‌های اصلی، جدول‌ها |
| `.pdf` | Writer | — | آری | PDF 1.4، A4، فونت‌های Helvetica/Courier از نوع Type1، متن قابل استخراج، شبکه‌های جدول |
| `.md`, `.txt` | Writer | آری | آری | سرفصل‌ها، اقتباس‌ها، بلاک‌های کود، فهرست‌ها، نشان‌های تأکید، جدول‌های pipe |
| `.html`, `.htm` | Writer | آری | — | سرفصل‌ها، پاراگراف‌ها، فهرست‌ها، اقتباس‌ها، انتیتی‌ها و جدول‌ها به محتوای Writer تبدیل می‌شوند |
| `.bdoc` | Writer | آری | آری | JSON بومی بدون افت |
| `.xlsx` | Calc | آری | آری | رشته‌های مشترک، فورمولاها با ارزش‌های کش‌شده، ستیل‌ها، ورق‌های متعدد |
| `.csv`, `.tsv` | Calc | آری | آری | نقل‌قول RFC 4180؛ ایکسپورت ارزش‌های محاسبه‌شده‌ی ورق فعال را می‌نویسد |
| `.bsheet` | Calc | آری | آری | JSON بومی بدون افت |
| `.pptx` | Slides | آری | آری | اسلاید اصلی، لای‌اوت، تم، 16:9، شکل‌های متنی DrawingML |
| `.bslides` | Slides | آری | آری | JSON بومی بدون افت |

فورمت‌های باینری قدیمی (`.doc`، `.xls`، `.ppt`) و آرشیوهای مشفّر پشتیبانی نمی‌شوند. ماتریکس کامل ویژگی‌به‌ویژگی در [docs/COMPATIBILITY.md](../COMPATIBILITY.md) قرار دارد.

---

## مستندات

| سند | محتویات |
|---|---|
| [راهنمای کاربر](../USER_GUIDE.md) | گشتن در استودیوها، مرجع فورمولاها، کلیدهای میان‌بر، مثال‌های CLI، حل مشکلات |
| [معماری](../ARCHITECTURE.md) | لایه‌ها، نقشه‌ی ماژول‌ها، پایپ‌لاین‌های OOXML/PDF، بوت‌استرپ ویندوز، نقاط توسعه |
| [ماتریکس توافق‌پذیری](../COMPATIBILITY.md) | وضعیت امپورت/ایکسپورت/حفظ برای هر فورمت و ویژگی |
| [مشارکت](../../CONTRIBUTING.md) | آماده‌سازی محیط انکشاف، قواعد کودنویسی، دروازه‌های کیفیت، روند انتشار |
| [تاریخ تغییرات](../../CHANGELOG.md) | تاریخ انتشارها به‌شکل Keep a Changelog |
| [سیاست امنیتی](../../SECURITY.md) | نسخه‌های پشتیبانی‌شده و گزارش‌دهی خصوصی نقطه‌ضعف‌ها |
| [حمایت](../../SUPPORT.md) | کجا پرسش مطرح کنید و مشکل گزارش کنید |
| [کد اخلاقی](../../CODE_OF_CONDUCT.md) | انتظارات جامعه (Contributor Covenant 2.1) |

---

## ساحه و محدودیت‌ها

Blood Office یک برنامه‌ی اصلی و قابل‌اعتنا است، نه کلون کامل‌الویژگی Microsoft Office. حدود تعمدی مدل‌ها و انکودرهای کنونی:

- **Writer:** فورمت‌بندی به‌ازای هر پاراگراف ذخیره می‌شود (یک ستایل، فلیگ توپر/مورب/خط‌زیر، اندازه و رنگ)؛ جدول‌ها به‌ازای هر خانه یک فلیگ توپر/هم‌ترازی ذخیره می‌کنند. عکس‌های شناور، سرصفحه‌ها/پاصفحه‌ها، حاشیه‌های پایین صفحه، تغییرات پیگیری‌شده و فونت‌های جاسازی‌شده رفت‌وبرگشت نمی‌شوند؛ ران‌های درون‌خطی از فایل‌های `.docx` بیرونی در زمان امپورت ساده می‌شوند.
- **Calc:** فورمولاها به‌ازای هر خانه بر اساس نیاز ارزیابی می‌شوند با محافظ عمق حلقه؛ قواعد فورمت‌بندی شرطی در فورمت بومی `.bsheet` حفظ می‌شوند، اما هنوز نه در ایکسپورت‌های `.xlsx`. ارجاع‌های بین‌ورقی، نام‌های تعریف‌شده، جدول‌های محوری، چارت‌ها و ماکروها پیاده‌سازی نشده‌اند. عرض کالم‌ها روی صفحه ثابت است.
- **Slides:** اسلایدها پیرامون جای‌نماهای متنی، یادداشت‌های سخنران، پس‌زمینه‌ها و رنگ‌های تأکیدی سازمان‌یافته‌اند؛ شکل‌های آزاد، رسانه‌های جاسازی‌شده و انیمیشن‌ها بیرون از ساحه‌اند و یادداشت‌های سخنران در `.pptx` نوشته نمی‌شوند.
- **پلتفرم:** خود زبان Blood هنوز pre-alpha است و `ui` روی ویندوز در منبع اصلی آزمایشی است (D3D12 + DirectWrite).

---

## مشارکت

ثبت ایسوها و درخواست‌های ادغام خوش‌آمد است. با [CONTRIBUTING.md](../../CONTRIBUTING.md) آغاز کنید، برای گزارش باگ‌ها و درخواست ویژگی‌ها از فورم‌های ایسو استفاده کنید و پیش از باز کردن درخواست ادغام، دروازه‌های کیفیت ذکرشده در آن را اجرا کنید. مسائل امنیتی باید طبق [SECURITY.md](../../SECURITY.md) پیگیری شوند.

## Star History

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="../assets/star-history-dark.png">
    <source media="(prefers-color-scheme: light)" srcset="../assets/star-history-light.png">
    <img src="../assets/star-history-dark.png" width="1200" alt="Blood Office GitHub star history">
  </picture>
</p>

---

## لایسنس و قدردانی‌ها

[لایسنس MIT](../../LICENSE).

برای اکوسیستم زبان [Blood](https://github.com/anomalyco/blood) ساخته شده است (Blood تحت لایسنس MIT است، `anomalyco/blood`، کمپایلر و بسته‌ها `v0.0.30`). از بسته‌های رسمی رن‌تایم Blood یعنی `ui`، `ui.app`، `ui.desktop`، `zip` و `xml`، و از بسته‌ی `pdf` برای تصدیق آزمایش‌ها استفاده می‌کند.
