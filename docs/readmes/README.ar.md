<div align="center">

<img src="../../assets/icon/blood-office.png" width="120" height="120" alt="أيقونة Blood Office">

# Blood Office

[![CI](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml/badge.svg?branch=main)](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml)
[![Release](../assets/badges/release.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Windows](../assets/badges/windows.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Linux](../assets/badges/linux.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![macOS](../assets/badges/macos.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Downloads](../assets/badges/downloads.svg)](https://github.com/saboorsarem/Blood-Office/releases)
[![نجوم](../assets/badges/stars.svg)](https://github.com/saboorsarem/Blood-Office/stargazers)
[![الرخصة: MIT](../assets/badges/license.svg)](../../LICENSE)
[![Blood 0.0.30](../assets/badges/blood.svg)](https://github.com/anomalyco/blood)
[![موقع المشروع](../assets/badges/site.svg)](https://saboorsarem.com)
[![Featured on blood.so](../assets/badges/bloodso.svg)](https://blood.so/)

**حزمة برامج مكتبية أصلية لسطح المكتب — Writer وCalc وSlides — مكتوبة بلغة البرمجة [Blood](https://github.com/anomalyco/blood).**

</div>

## قائمة اللغات

<a href="../../README.md">English</a> · <a href="README.es.md">Español</a> · <a href="README.pt.md">Português</a> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <strong>العربية</strong> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a> · <a href="README.prs.md">دری</a>

<p align="center">
  <a href="https://x.com/saborsarem"><img src="../assets/badges/x-follow-us.svg" alt="تابعونا على X"></a>
</p>

يعمل Blood Office بثلاثة استوديوهات كاملة للمستندات داخل نافذة واحدة مُسرَّعة عبر GPU، اعتمادًا على حزم Blood نفسها `ui` / `ui.app` / `ui.desktop` (Win32 + Direct3D 12 + DirectWrite على ويندوز). نماذج المستندات ومحرك صيغ جداول البيانات ومرمِّزات OpenXML ودعم CSV/Markdown وكاتب PDF 1.4 كلها ملفات مصدر Blood خالصة — بلا Electron، وبلا محرك متصفح، وبلا بيئة تشغيل C#‎ أو Python داخل التطبيق.

> **حالة اللغة:** لغة Blood ما تزال في مرحلة ما قبل الإصدار الأول (pre-alpha). يثبّت Blood Office المترجم والحزم عند الإصدار **`0.0.30`** في `package.blood` و`package.lock`.


---

## جدول المحتويات

- [لقطات الشاشة](#لقطات-الشاشة)
- [الاستوديوهات](#الاستوديوهات)
- [التنزيل والبدء السريع](#التنزيل-والبدء-السريع)
- [واجهة سطر الأوامر](#واجهة-سطر-الأوامر)
- [البناء من المصدر](#البناء-من-المصدر)
- [الاختبار والتحقق](#الاختبار-والتحقق)
- [المعمارية](#المعمارية)
- [دعم الصيغ](#دعم-الصيغ)
- [الوثائق](#الوثائق)
- [النطاق والقيود](#النطاق-والقيود)
- [المساهمة](#المساهمة)
- [Star History](#star-history)
- [الرخصة والإسنادات](#الرخصة-والإسنادات)

---

## لقطات الشاشة

مُصيَّرة عبر مسار Blood Office الأصلي المبني على Direct3D 12 + DirectWrite (نافذة ‎1440×900‎ بمقياس ‎2×‎):

| Writer | Calc |
|---|---|
| ![Blood Office Writer](../screenshots/writer.png) | ![Blood Office Calc](../screenshots/calc.png) |

| Slides | وضع Present |
|---|---|
| ![Blood Office Slides](../screenshots/slides.png) | ![وضع Present في Blood Office](../screenshots/present.png) |

---

## الاستوديوهات

### Writer — `src/model.blood`, `src/docx.blood`, `src/pdfout.blood`

- أنماط الفقرات (Normal، Title، Subtitle، Heading 1–3، Quote، Code)، والمحاذاة (يسار، وسط، يمين، ضبط)، والخط العريض، والمائل، والتسطير، وتحجيم الخط، وألوان النص، والقوائم النقطية والرقمية.
- تحرير مباشر على الصفحة، ومستعرض مخطط المستند، وبحث واستبدال، وإحصاءات حية للكلمات/الأحرف/الفقرات/الصفحات.
- جداول بصفوف وأعمدة قابلة للتحرير، ومفتاح لتفعيل صف الرؤوس، وعِلم عريض ومحاذاة لكل خلية، وتحديد الخلايا؛ تُصدَّر كجداول Word حقيقية، وتُصَرّ على هيئة شبكات في PDF، وتدور ذهابًا وإيابًا عبر جداول Markdown الأنبوبية.
- يقرأ ويكتب **`.docx` (WordprocessingML)** مع أنماط مسماة وتعريفات ترقيم وخصائص المقاطع النصية وخصائص المستند؛ كما يدعم **Markdown** والنص العادي و**`.bdoc`** الأصلي وتصدير **PDF 1.4** متعدد الصفحات (خطوط Helvetica/Courier من نوع Type1، وترميز WinAnsi، وجدول xref، وأرقام الصفحات).

### Calc — `src/calc_model.blood`, `src/formula.blood`, `src/xlsx.blood`, `src/csvcodec.blood`

- مصنفات متعددة الأوراق مع تبويبات الأوراق (إضافة، إعادة تسمية، إزالة، تبديل)، وإدراج/حذف الصفوف، وفرز يراعي الأرقام، وAutoSum، والخط العريض، والتعبئة، والمحاذاة، وخمسة تنسيقات للأرقام.
- شريط الصيغ بنتائج حية، وتنقّل بمفاتيح الأسهم، وتحديد بالنقر، ومحرك صيغ يعتمد التحليل التنازلي التكراري يغطي المراجع (`A1`, `$B$2`) والنطاقات والحساب و`%` والمقارنات والدمج عبر `&` وأكثر من 30 دالة (`SUM`, `AVERAGE`, `IF`, `IFERROR`, `AND`, `OR`, `NOT`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `ROUND`, `MOD`, `POWER`, `SQRT`, `CONCAT`, `LEFT`, `RIGHT`, `MID`, `FIND`, `SEARCH`, `SUBSTITUTE`, `VALUE`, `ISNUMBER`, `ISTEXT`, …) مع معالجة أخطاء `#DIV/0!` و`#NAME?` و`#REF!` و`#CYCLE!` و`#NUM!` و`#VALUE!`.
- قواعد تنسيق شرطي لكل عمود (أكبر من / أصغر من / يساوي عددًا، مع منتقي ألوان) تُبرز الخلايا المطابقة اعتمادًا على قيمتها المحسوبة؛ وتُحفَظ القواعد في الصيغة الأصلية `.bsheet`.
- يقرأ ويكتب **`.xlsx` (SpreadsheetML)** مع السلاسل النصية المشتركة وخلايا الصيغ مع النتائج المخزنة مؤقتًا وأجزاء متعددة الأوراق وحفظ الأنماط ذهابًا وإيابًا (`numFmt`، المحاذاة، الخط العريض)؛ كما يدعم **CSV/TSV** (اقتباسات RFC 4180، وحقول متعددة الأسطر، ومعالجة BOM) و**`.bsheet`** الأصلي.

### Slides — `src/slides_model.blood`, `src/pptx.blood`

- ستة تخطيطات (Title Slide، Title + Content، Two Column، Section، Quote، Blank)، وخمس سمات جاهزة، وملاحظات المتحدث، وشريط الشرائح مع الإدراج/التكرار/الحذف/إعادة الترتيب، وتحرير مباشر على لوحة مقاسها 16:9.
- وضع **Present** بملء الشاشة مع تنقّل بلوحة المفاتيح (`←` `→` `Enter` `PageUp` `PageDown` `Esc`).
- يقرأ ويكتب **`.pptx` (PresentationML)** مع الشريحة الرئيسية والتخطيط والسمة ومقاس الشرائح 16:9 وأشكال النصوص والنقاط في DrawingML وألوان تراعي التباين وخلفيات صلبة؛ كما يدعم **`.bslides`** الأصلي.

### الغلاف المشترك — `src/gui.blood`, `src/app_state.blood`, `src/app_files.blood`, `src/cli.blood`

- المستندات الثلاثة تبقى مفتوحة في الوقت نفسه؛ والتبديل بين Writer / Calc / Slides لا يضيع أي عمل أبدًا.
- أزرار التراجع / الإعادة في الشريط العلوي، وسجل تراجع/إعادة مستقل لكل استوديو، وحوارات فتح/حفظ أصلية بنمط Win32 عبر `ui.desktop`، واختصارات (`Ctrl+S`, `Ctrl+Shift+S`, `Ctrl+O`, `Ctrl+N`, `Ctrl+Z`, `Ctrl+Y`, `Esc`)، وشريط حالة، وحوارات مشروطة، وقوالب بداية، وتحويل دفعي عبر واجهة سطر الأوامر.
- أيقونة تطبيق أصلية (شعار Blood Office المربّع ذو الزوايا المستديرة والشفاف) مدمجة كمورد أيقونات ويندوز وتُطبَّق عند التشغيل على النافذة وشريط المهام ومبدّل Alt+Tab.

---

## التنزيل والبدء السريع

### نسخة Windows جاهزة مسبقًا

1. نزّل **`blood-office-windows-x86_64.zip`** من [أحدث إصدار](https://github.com/saboorsarem/Blood-Office/releases/latest).
2. ويمكنك اختياريًا التحقق منه مقابل `SHA256SUMS.txt` من الإصدار نفسه:

   ```powershell
   certutil -hashfile blood-office-windows-x86_64.zip SHA256
   ```

3. فُكّ ضغط الأرشيف وشغّل `blood-office.exe`. تتضمن الحزمة `README.md` و`LICENSE` و`CHANGELOG.md` ومستندات نموذجية.

**المتطلبات:** Windows 10/11 x86-64 مع Direct3D 12 — تعمل وحدة معالجة رسومات مادية أو مهايئ WARP البرمجي المدمج على حدٍّ سواء.

---

## واجهة سطر الأوامر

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

| الاستوديو | مدخلات التحويل | مخرجات التحويل |
|---|---|---|
| Writer | `.docx`, `.md`, `.markdown`, `.txt`, `.bdoc` | `.docx`, `.pdf`, `.md`, `.txt`, `.bdoc` |
| Calc | `.xlsx`, `.csv`, `.tsv`, `.bsheet` | `.xlsx`, `.csv`, `.tsv`, `.bsheet` |
| Slides | `.pptx`, `.bslides` | `.pptx`, `.bslides` |

رموز الخروج: `0` نجاح، `1` فشل في التحويل أو الإدخال/الإخراج، `2` استخدام غير صحيح. راجع [دليل المستخدم](../USER_GUIDE.md) للأمثلة وسير العمل.

---

## البناء من المصدر

يجلب مدير الحزم في Blood الحزم `ui` و`ui.app` و`ui.desktop` و`zip` و`xml` من `anomalyco/blood` عند الوسم `v0.0.30` (`source: .Blood`، مثبّتة في `package.lock`). أما `pdf` فهي تبعية مخصصة للاختبار تُستخدم للتحقق المتقاطع من ملفات PDF المُصدَّرة.

### Windows — Visual Studio C++ Build Tools (المسار القياسي)

افتح **x64 Native Tools Command Prompt for VS 2022** بحيث يتوفر Clang 16+ و`lld-link.exe` في `PATH`:

```bat
blood pkg lock
blood check
blood lint src/
blood test --engine vm --all-reaching
blood build office.main -o blood-office.exe
blood-office.exe
```

### Windows — LLVM مستقل + Windows SDK (بدون CRT الخاص بـ Visual Studio)

إذا كان جهازك يملك Clang/LLVM وحزمة Windows 10/11 SDK لكنه يفتقر إلى ترويسات CRT الخاصة بـ MSVC أو مكتبات الاستيراد، فاستخدم نظام الإقلاع الذاتي في `build-support/win/` و`scripts/windows_toolchain.py`:

```sh
python scripts/windows_toolchain.py setup     # build CRT import/startup libs into .blood-win/crt-libs
python scripts/windows_toolchain.py check     # blood check --all-errors
python scripts/windows_toolchain.py lint src/
python scripts/windows_toolchain.py test      # blood test --engine vm --all-reaching
python scripts/windows_toolchain.py build     # native office.main -> .blood-win/blood-office.exe (+ PE TLS fixup)
python scripts/windows_toolchain.py run -- --write-samples examples
```

يوفر نظام الإقلاع هذا أغلفة ترويسات CRT (بما فيها `intrin.h` التي تُحيل إلى `immintrin.h` الخاص بـ Clang نفسه بحيث ترى `wchar.h` في SDK 26100 أنواع AVX2 دون ترويسات التجميع المضمّن في MSVC)، و`mainCRTStartup` يشغّل مُهيِّئات `.CRT$XCA`…`.CRT$XCZ`، و`__chkstk` حقيقي يتفحص الصفحات، ومراسي TLS، و`wmemchr` بديلة لمواضع استدعاء `dllimport` في ucrt 26100، ومكتبات استيراد نظيفة مولَّدة من صادرات DLL النظام، وإصلاح PE بعد الربط يوجِّه `_tls_used` إلى حدود `.tls` المرتبطة. كما يثبّت السكربت أغلفة الترويسات داخل شجرة تضمينات موارد Clang ويبني مشغّلًا صغيرًا خاليًا من CRT (`scripts/cc_include_shim.c`) يضيفها في المقدمة عبر `-I` قبل مسح C لحزم Blood الخارجية. ويستخدم CI على `windows-latest` المسار نفسه `python scripts/windows_toolchain.py build -o blood-office.exe`. وتتوفر أغلفة PowerShell في `scripts/build-windows.ps1` و`scripts/test-windows.ps1`. راجع [docs/ARCHITECTURE.md](../ARCHITECTURE.md#5-windows-native-bootstrap) للأساس التقني.

أيقونة الملف التنفيذي ومساعد أيقونة النافذة أثناء التشغيل جزء من الحزمة نفسها: يربط `package.blood` الملف `assets/icon/blood-office.res.lib` (المجمَّع من `blood-office.rc` + `blood-office.ico`) ويجمِّع `build-support/icon/window_icon.c`. بعد تغيير الشعار، أعد توليد ملف ICO وملف الموارد والهوية البصرية للموقع بالأمر `python scripts/build_icon_res.py --web`.

### macOS وLinux

استخدم مسار Blood القياسي (`blood pkg lock && blood test --engine vm --all-reaching && blood build office.main -o blood-office`) مع متطلبات `pkg/ui` من المنبع:

- **macOS 15+ على رقائق Apple Silicon:** Xcode Command Line Tools 16.3+.
- **Linux x86-64:** Clang 19+، وتعريف Vulkan، و`wgpu-native` v29، وحزم تطوير لـ Wayland وXCB وxkbcommon وFreeType وHarfBuzz وFontconfig.

حوارات الملفات الأصلية عبر `ui.desktop` مُنفَّذة على ويندوز وmacOS. أما على لينكس فيعيد `ui.desktop` من المنبع القيمة `Unsupported` للحوارات، لذا استخدم `--convert` و`--write-samples` هناك.

---

## الاختبار والتحقق

```sh
blood test --engine vm --all-reaching     # 30 unit, roundtrip, formula, codec, and state tests
blood lint src/                           # static lint (exit 0, no warnings)
python scripts/validate_samples.py <dir>  # independent parser validation of generated files
```

ما يُتحقق منه عند كل دفع وطلب دمج ([`.github/workflows/windows.yml`](../../.github/workflows/windows.yml)):

1. **التحليل الساكن:** `blood pkg lock` و`blood check` و`blood lint src/`.
2. **مجموعة اختبارات VM في Blood (30 اختبارًا):** نماذج المستندات، وتحويلات Markdown/CSV/JSON ذهابًا وإيابًا، وانتقالات حالة التراجع/الإعادة وحالة واجهة المستخدم الرسومية النقية، وأسبقية الصيغ ودوالها وحلقاتها ومعالجة أخطائها، وتحويلات الترميز وفك الترميز ذهابًا وإيابًا للصيغ `.docx`/`.xlsx`/`.pptx`. وتُحلَّل بايتات PDF المُصدَّرة بواسطة حزمة `pdf` المستقلة في Blood.
3. **بناء Windows الأصلي:** يُجمَّع على `windows-latest` عبر مكدس `ui` الحقيقي في Blood، ويُفحص وجود مورد أيقونة مضمّن، ويُختبر عبر اختبار الدخان لواجهة سطر الأوامر (`--version`، `--help`، `--write-samples`، والتحويلات، ورموز الخروج عند الخطأ).
4. **فحوص التوافقية المستقلة:** يفتح `scripts/validate_samples.py` الملفات المولَّدة والمحوَّلة `.docx` و`.xlsx` و`.pptx` و`.pdf` و`.csv` و`.md` وملفات JSON الأصلية باستخدام `python-docx` و`openpyxl` و`python-pptx` و`pypdf`، متأكدًا من الأنماط والترقيم والصيغ والقيم المخزنة مؤقتًا وتنسيقات الأرقام وهندسة الشرائح والنص المستخرج.
5. **الفحوص البصرية وفحوص النافذة:** لقطات `--headless-render` خارج الشاشة (لقطات الشاشة أعلاه)، واختبار دورة حياة Win32 يغطي إنشاء النافذة والتقاط `PrintWindow` والخروج النظيف عبر `WM_CLOSE`.

---

## المعمارية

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

المنطق النقي والمرمِّزات وانتقالات الحالة لا تُعلن عن أي `needs` على المضيف، لذا تعمل على محرك VM في Blood؛ أما الإدخال/الإخراج فمقتصر على الغلاف (`gui.blood`, `app_files.blood`) وواجهة سطر الأوامر. راجع [docs/ARCHITECTURE.md](../ARCHITECTURE.md) لمخططات الطبقات وتفاصيل مسارات OOXML/PDF وإقلاع TLS في ويندوز ومقايضات التصميم.

---

## دعم الصيغ

| الصيغة | الاستوديو | الاستيراد | التصدير | ملاحظات |
|---|---|---|---|---|
| `.docx` | Writer | نعم | نعم | الأنماط، الترقيم، المحاذاة، خصائص المقاطع النصية، الخصائص الأساسية، الجداول |
| `.pdf` | Writer | — | نعم | PDF 1.4، A4، خطوط Helvetica/Courier من نوع Type1، نص قابل للاستخراج، شبكات الجداول |
| `.md`, `.txt` | Writer | نعم | نعم | العناوين، الاقتباسات، أسيجة الكود، القوائم، علامات التوكيد، الجداول الأنبوبية |
| `.html`, `.htm` | Writer | نعم | — | العناوين والفقرات والقوائم والاقتباسات والكيانات والجداول تتحول إلى محتوى Writer |
| `.bdoc` | Writer | نعم | نعم | JSON أصلي بدون فقدان |
| `.xlsx` | Calc | نعم | نعم | سلاسل مشتركة، صيغ بقيم مخزنة مؤقتًا، أنماط، أوراق متعددة |
| `.csv`, `.tsv` | Calc | نعم | نعم | اقتباس RFC 4180؛ التصدير يكتب القيم المحسوبة للورقة النشطة |
| `.bsheet` | Calc | نعم | نعم | JSON أصلي بدون فقدان |
| `.pptx` | Slides | نعم | نعم | الشريحة الرئيسية، التخطيط، السمة، 16:9، أشكال نصوص DrawingML |
| `.bslides` | Slides | نعم | نعم | JSON أصلي بدون فقدان |

الصيغ الثنائية القديمة (`.doc` و`.xls` و`.ppt`) والمحفوظات المشفَّرة غير مدعومة. المصفوفة الكاملة ميزةً بميزة موجودة في [docs/COMPATIBILITY.md](../COMPATIBILITY.md).

---

## الوثائق

| المستند | المحتويات |
|---|---|
| [دليل المستخدم](../USER_GUIDE.md) | جولات في الاستوديوهات، مرجع الصيغ، الاختصارات، أمثلة سطر الأوامر، استكشاف الأخطاء وإصلاحها |
| [المعمارية](../ARCHITECTURE.md) | الطبقات، خريطة الوحدات، مسارات OOXML/PDF، إقلاع ويندوز، نقاط التوسعة |
| [مصفوفة التوافق](../COMPATIBILITY.md) | حالة الاستيراد/التصدير/الحفظ لكل صيغة وميزة |
| [المساهمة](../../CONTRIBUTING.md) | تهيئة بيئة التطوير، أعراف الكود، بوابات الجودة، عملية الإصدار |
| [سجل التغييرات](../../CHANGELOG.md) | تاريخ الإصدارات بتنسيق Keep a Changelog |
| [سياسة الأمان](../../SECURITY.md) | الإصدارات المدعومة والإبلاغ الخاص عن الثغرات |
| [الدعم](../../SUPPORT.md) | أين تطرح الأسئلة وتُبلّغ عن المشكلات |
| [مدونة السلوك](../../CODE_OF_CONDUCT.md) | توقعات المجتمع (Contributor Covenant 2.1) |

---

## النطاق والقيود

Blood Office تطبيق أصلي ضخم الحجم، وليس نسخة مكتملة الميزات من Microsoft Office. الحدود المتعمدة للنماذج والمرمِّزات الحالية:

- **Writer:** يُخزَّن التنسيق لكل فقرة (نمط واحد، وعِلم عريض/مائل/مسطَّر، وحجم، ولون)؛ وتُخزِّن الجداول عِلمًا واحدًا للعريض/المحاذاة في كل خلية. أما الصور العائمة والترويسات/التذييلات والحواشي السفلية وتتبُّع التغييرات والخطوط المضمّنة فلا تُحفظ ذهابًا وإيابًا؛ وتُسطَّح المقاطع النصية المضمّنة من ملفات `.docx` خارجية عند الاستيراد.
- **Calc:** تُقيَّم الصيغ لكل خلية عند الطلب مع حارس لعمق الحلقات؛ وتُحفَظ قواعد التنسيق الشرطي في الصيغة الأصلية `.bsheet`، وليس بعد في صادرات `.xlsx`. والمراجع بين الأوراق والأسماء المعرَّفة والجداول المحورية والمخططات ووحدات الماكرو غير منفَّذة. عرض الأعمدة ثابت على الشاشة.
- **Slides:** تُبنى الشرائح حول عناصر نائبة للنص وملاحظات المتحدث والخلفيات واللمسات اللونية؛ والأشكال الحرة والوسائط المضمّنة والحركات خارج النطاق، ولا تُكتب ملاحظات المتحدث في `.pptx`.
- **المنصة:** لغة Blood نفسها ما تزال في مرحلة ما قبل الإصدار الأول، و`ui` على ويندوز تجريبية من المنبع (D3D12 + DirectWrite).

---

## المساهمة

البلاغات وطلبات الدمج مرحَّب بها. ابدأ من [CONTRIBUTING.md](../../CONTRIBUTING.md)، واستخدم نماذج البلاغات لتقارير الأخطاء وطلبات الميزات، ونفِّذ بوابات الجودة المذكورة هناك قبل فتح طلب دمج. أما قضايا الأمان فاتبع فيها [SECURITY.md](../../SECURITY.md).

## Star History

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="../assets/star-history-dark.png">
    <source media="(prefers-color-scheme: light)" srcset="../assets/star-history-light.png">
    <img src="../assets/star-history-dark.png" width="1200" alt="Blood Office GitHub star history">
  </picture>
</p>

---

## الرخصة والإسنادات

[رخصة MIT](../../LICENSE).

مبني لمنظومة لغة [Blood](https://github.com/anomalyco/blood) (Blood مرخَّصة بموجب MIT، `anomalyco/blood`، المترجم والحزم `v0.0.30`). يستخدم حزم التشغيل الرسمية من Blood: `ui` و`ui.app` و`ui.desktop` و`zip` و`xml`، وحزمة `pdf` للتحقق في الاختبارات.
