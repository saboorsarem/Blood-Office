<div align="center">

<img src="../../assets/icon/blood-office.png" width="120" height="120" alt="Blood Office आइकन">

# Blood Office

[![CI](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml/badge.svg?branch=main)](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml)
[![Release](../assets/badges/release.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Windows](../assets/badges/windows.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Linux](../assets/badges/linux.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![macOS](../assets/badges/macos.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Downloads](../assets/badges/downloads.svg)](https://github.com/saboorsarem/Blood-Office/releases)
[![सितारे](../assets/badges/stars.svg)](https://github.com/saboorsarem/Blood-Office/stargazers)
[![License: MIT](../assets/badges/license.svg)](../../LICENSE)
[![Blood 0.0.30](../assets/badges/blood.svg)](https://github.com/anomalyco/blood)
[![Project site](../assets/badges/site.svg)](https://saboorsarem.com)
[![Featured on blood.so](../assets/badges/bloodso.svg)](https://blood.so/)

**एक नेटिव डेस्कटॉप ऑफ़िस सुइट — Writer, Calc और Slides — जो [Blood](https://github.com/anomalyco/blood) प्रोग्रामिंग भाषा में लिखा गया है।**

</div>

## भाषा

<a href="../../README.md">English</a> · <a href="README.es.md">Español</a> · <a href="README.pt.md">Português</a> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <strong>हिन्दी</strong> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a> · <a href="README.prs.md">دری</a>

<p align="center">
  <a href="https://x.com/saborsarem"><img src="../assets/badges/x-follow-us.svg" alt="X पर हमें फ़ॉलो करें"></a>
</p>

Blood Office, Blood के अपने `ui` / `ui.app` / `ui.desktop` पैकेजों पर (Windows पर Win32 + Direct3D 12 + DirectWrite), एक GPU-त्वरित विंडो के भीतर तीन पूर्ण दस्तावेज़ स्टूडियो चलाता है। दस्तावेज़ मॉडल, स्प्रेडशीट फ़ॉर्मूला इंजन, OpenXML कोडेक, CSV/Markdown समर्थन और PDF 1.4 राइटर शुद्ध Blood स्रोत फ़ाइलें हैं — ऐप में न Electron है, न ब्राउज़र इंजन, और न ही C# या Python रनटाइम।

> **भाषा की स्थिति:** Blood प्री-अल्फ़ा है। Blood Office, `package.blood` और `package.lock` में कंपाइलर और पैकेजों को **`0.0.30`** पर पिन करता है।


---

## विषय-सूची

- [स्क्रीनशॉट](#स्क्रीनशॉट)
- [स्टूडियो](#स्टूडियो)
- [डाउनलोड और त्वरित शुरुआत](#डाउनलोड-और-त्वरित-शुरुआत)
- [कमांड-लाइन इंटरफ़ेस](#कमांड-लाइन-इंटरफ़ेस)
- [सोर्स से बिल्ड करना](#सोर्स-से-बिल्ड-करना)
- [टेस्टिंग और सत्यापन](#टेस्टिंग-और-सत्यापन)
- [आर्किटेक्चर](#आर्किटेक्चर)
- [फ़ॉर्मैट समर्थन](#फ़ॉर्मैट-समर्थन)
- [दस्तावेज़ीकरण](#दस्तावेज़ीकरण)
- [कार्यक्षेत्र और सीमाएँ](#कार्यक्षेत्र-और-सीमाएँ)
- [योगदान](#योगदान)
- [Star History](#star-history)
- [लाइसेंस और श्रेय](#लाइसेंस-और-श्रेय)

---

## स्क्रीनशॉट

Blood Office के नेटिव Direct3D 12 + DirectWrite पाइपलाइन से रेंडर किया गया (1440×900 विंडो, 2× स्केल):

| Writer | Calc |
|---|---|
| ![Blood Office Writer](../screenshots/writer.png) | ![Blood Office Calc](../screenshots/calc.png) |

| Slides | प्रेज़ेंट मोड |
|---|---|
| ![Blood Office Slides](../screenshots/slides.png) | ![Blood Office प्रेज़ेंट मोड](../screenshots/present.png) |

---

## स्टूडियो

### Writer — `src/model.blood`, `src/docx.blood`, `src/pdfout.blood`

- पैराग्राफ़ शैलियाँ (Normal, शीर्षक, उपशीर्षक, हेडिंग 1–3, उद्धरण, कोड), संरेखण (बाएँ, केंद्र, दाएँ, दोनों ओर), बोल्ड, इटैलिक, अंडरलाइन, फ़ॉन्ट आकार, टेक्स्ट रंग, बुलेट और क्रमांकित सूचियाँ।
- सीधे पेज पर संपादन, दस्तावेज़ आउटलाइन नेविगेटर, खोजें और बदलें, लाइव शब्द/वर्ण/पैराग्राफ़/पृष्ठ आँकड़े।
- संपादन योग्य पंक्तियों और कॉलम वाली टेबल, हेडर-पंक्ति टॉगल, प्रति-सेल बोल्ड और संरेखण, और सेल चयन; ये असली Word टेबल के रूप में एक्सपोर्ट होते हैं, PDF में ग्रिड के रूप में रेंडर होते हैं, और Markdown पाइप टेबल के ज़रिए राउंडट्रिप होते हैं।
- नामित शैलियों, नंबरिंग परिभाषाओं, run गुणों और दस्तावेज़ गुणों के साथ **`.docx` (WordprocessingML)** पढ़ता और लिखता है; साथ ही **Markdown**, सादा टेक्स्ट, नेटिव **`.bdoc`** और बहु-पृष्ठ **PDF 1.4** निर्यात (Helvetica/Courier Type1 फ़ॉन्ट, WinAnsi एनकोडिंग, xref तालिका, पृष्ठ संख्याएँ)।

### Calc — `src/calc_model.blood`, `src/formula.blood`, `src/xlsx.blood`, `src/csvcodec.blood`

- शीट टैबों वाली बहु-शीट वर्कबुक (जोड़ें, नाम बदलें, हटाएँ, स्विच करें), पंक्ति जोड़ना/हटाना, संख्या-सजग छँटाई, ऑटोसम, बोल्ड, भराव, संरेखण और पाँच संख्या प्रारूप।
- लाइव परिणामों वाला फ़ॉर्मूला बार, तीर-कुंजी नेविगेशन, क्लिक-चयन, और एक रिकर्सिव-डिसेंट फ़ॉर्मूला इंजन जो संदर्भ (`A1`, `$B$2`), श्रेणियाँ, अंकगणित, `%`, तुलनाएँ, `&` संयोजन और 30+ फ़ंक्शन (`SUM`, `AVERAGE`, `IF`, `IFERROR`, `AND`, `OR`, `NOT`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `ROUND`, `MOD`, `POWER`, `SQRT`, `CONCAT`, `LEFT`, `RIGHT`, `MID`, `FIND`, `SEARCH`, `SUBSTITUTE`, `VALUE`, `ISNUMBER`, `ISTEXT`, …) कवर करता है — `#DIV/0!`, `#NAME?`, `#REF!`, `#CYCLE!`, `#NUM!` और `#VALUE!` त्रुटि प्रबंधन के साथ।
- प्रति कॉलम कंडीशनल फ़ॉर्मैटिंग नियम (किसी संख्या से अधिक / कम / बराबर, कलर पिकर के साथ) जो मूल्यांकित मान के आधार पर मिलते-जुलते सेल हाइलाइट करते हैं; नियम नेटिव `.bsheet` प्रारूप में संग्रहीत रहते हैं।
- साझा स्ट्रिंग, कैश किए गए परिणामों वाले फ़ॉर्मूला सेल, बहु-शीट पार्ट्स और स्टाइल राउंडट्रिप (`numFmt`, संरेखण, बोल्ड) के साथ **`.xlsx` (SpreadsheetML)** पढ़ता और लिखता है; साथ ही **CSV/TSV** (RFC 4180 क्वोटिंग, बहु-पंक्ति फ़ील्ड, BOM हैंडलिंग) और नेटिव **`.bsheet`**।

### Slides — `src/slides_model.blood`, `src/pptx.blood`

- छह लेआउट (शीर्षक स्लाइड, शीर्षक + सामग्री, दो कॉलम, सेक्शन, उद्धरण, खाली), पाँच थीम प्रीसेट, स्पीकर नोट्स, डालना/प्रतिलिपि बनाना/हटाना/क्रम बदलने वाला स्लाइड रेल, और 16:9 कैनवस पर इनलाइन संपादन।
- कीबोर्ड नेविगेशन (`←` `→` `Enter` `PageUp` `PageDown` `Esc`) के साथ पूर्ण-स्क्रीन **प्रेज़ेंट** मोड।
- स्लाइड मास्टर, लेआउट, थीम, 16:9 स्लाइड आकार, DrawingML टेक्स्ट शेप और बुलेट, कंट्रास्ट-सजग रंग और ठोस पृष्ठभूमि के साथ **`.pptx` (PresentationML)** पढ़ता और लिखता है; साथ ही नेटिव **`.bslides`**।

### साझा शेल — `src/gui.blood`, `src/app_state.blood`, `src/app_files.blood`, `src/cli.blood`

- तीनों दस्तावेज़ एक साथ खुले रहते हैं; Writer / Calc / Slides पर स्विच करने से काम कभी नष्ट नहीं होता।
- ऊपरी पट्टी में अनडू / रीडू बटन, प्रति स्टूडियो अलग अनडू/रीडू इतिहास, `ui.desktop` के ज़रिए नेटिव Win32 ओपन/सेव डायलॉग, शॉर्टकट (`Ctrl+S`, `Ctrl+Shift+S`, `Ctrl+O`, `Ctrl+N`, `Ctrl+Z`, `Ctrl+Y`, `Esc`), स्टेटस बार, मॉडल डायलॉग, स्टार्टर टेम्पलेट और बैच CLI रूपांतरण।
- नेटिव ऐप आइकन (पारदर्शी, गोल कोनों वाला Blood Office लोगो) Windows आइकन संसाधन के रूप में एम्बेड है और रनटाइम पर विंडो, टास्कबार और Alt+Tab स्विचर पर लागू होता है।

---

## डाउनलोड और त्वरित शुरुआत

### पूर्वनिर्मित Windows बिल्ड

1. [नवीनतम रिलीज़](https://github.com/saboorsarem/Blood-Office/releases/latest) से **`blood-office-windows-x86_64.zip`** डाउनलोड करें।
2. चाहें तो उसे उसी रिलीज़ की `SHA256SUMS.txt` के मुक़ाबले सत्यापित करें:

   ```powershell
   certutil -hashfile blood-office-windows-x86_64.zip SHA256
   ```

3. संग्रह निकालें और `blood-office.exe` चलाएँ। पैकेज में `README.md`, `LICENSE`, `CHANGELOG.md` और नमूना दस्तावेज़ शामिल हैं।

**आवश्यकताएँ:** Direct3D 12 वाला Windows 10/11 x86-64 — हार्डवेयर GPU या अंतर्निहित WARP सॉफ़्टवेयर एडॉप्टर, दोनों ही चलते हैं।

---

## कमांड-लाइन इंटरफ़ेस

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

| स्टूडियो | रूपांतरण इनपुट | रूपांतरण आउटपुट |
|---|---|---|
| Writer | `.docx`, `.md`, `.markdown`, `.txt`, `.bdoc` | `.docx`, `.pdf`, `.md`, `.txt`, `.bdoc` |
| Calc | `.xlsx`, `.csv`, `.tsv`, `.bsheet` | `.xlsx`, `.csv`, `.tsv`, `.bsheet` |
| Slides | `.pptx`, `.bslides` | `.pptx`, `.bslides` |

एक्ज़िट कोड: `0` सफलता, `1` रूपांतरण या I/O विफलता, `2` अमान्य उपयोग। उदाहरणों और वर्कफ़्लो के लिए [यूज़र गाइड](../USER_GUIDE.md) देखें।

---

## सोर्स से बिल्ड करना

Blood का पैकेज मैनेजर `ui`, `ui.app`, `ui.desktop`, `zip` और `xml` को `anomalyco/blood` से टैग `v0.0.30` पर लाता है (`source: .Blood`, `package.lock` में लॉक)। `pdf` केवल-टेस्ट वाली निर्भरता है, जिसका उपयोग निर्यातित PDF की क्रॉस-जाँच के लिए होता है।

### Windows — Visual Studio C++ Build Tools (मानक तरीका)

Clang 16+ और `lld-link.exe` को `PATH` पर रखते हुए **x64 Native Tools Command Prompt for VS 2022** खोलें:

```bat
blood pkg lock
blood check
blood lint src/
blood test --engine vm --all-reaching
blood build office.main -o blood-office.exe
blood-office.exe
```

### Windows — स्टैंडअलोन LLVM + Windows SDK (Visual Studio CRT के बिना)

अगर आपकी मशीन पर Clang/LLVM और Windows 10/11 SDK हैं लेकिन MSVC CRT हेडर या इम्पोर्ट लाइब्रेरी नहीं हैं, तो `build-support/win/` का स्वयंपूर्ण बूटस्ट्रैप और `scripts/windows_toolchain.py` उपयोग करें:

```sh
python scripts/windows_toolchain.py setup     # build CRT import/startup libs into .blood-win/crt-libs
python scripts/windows_toolchain.py check     # blood check --all-errors
python scripts/windows_toolchain.py lint src/
python scripts/windows_toolchain.py test      # blood test --engine vm --all-reaching
python scripts/windows_toolchain.py build     # native office.main -> .blood-win/blood-office.exe (+ PE TLS fixup)
python scripts/windows_toolchain.py run -- --write-samples examples
```

बूटस्ट्रैप CRT हेडर शिम देता है (जिनमें एक `intrin.h` शामिल है जो Clang के अपने `immintrin.h` पर फ़ॉरवर्ड करता है ताकि SDK 26100 का `wchar.h` MSVC के इनलाइन-एस्म हेडर के बिना AVX2 प्रकार देख सके), एक `mainCRTStartup` जो `.CRT$XCA`…`.CRT$XCZ` इनिशियलाइज़र चलाता है, वास्तविक पेज-प्रोबिंग करने वाला `__chkstk`, TLS एंकर, ucrt 26100 `dllimport` कॉल साइटों के लिए `wmemchr` स्टब, सिस्टम DLL एक्सपोर्ट से बनी साफ़ इम्पोर्ट लाइब्रेरी, और एक पोस्ट-लिंक PE फ़िक्सअप जो `_tls_used` को लिंक की गई `.tls` सीमाओं पर इंगित कराता है। स्क्रिप्ट हेडर शिम को Clang के रिसोर्स इनक्लूड ट्री के भीतर भी इंस्टॉल करता है और एक छोटा CRT-रहित लॉन्चर (`scripts/cc_include_shim.c`) बनाता है, जो Blood के बाहरी-पैकेज C स्कैन से पहले इन्हें `-I` के ज़रिए आगे जोड़ता है। `windows-latest` पर CI यही `python scripts/windows_toolchain.py build -o blood-office.exe` पथ उपयोग करता है। PowerShell रैपर `scripts/build-windows.ps1` और `scripts/test-windows.ps1` के रूप में उपलब्ध हैं। तकनीकी तर्क के लिए [docs/ARCHITECTURE.md](../../docs/ARCHITECTURE.md#5-windows-native-bootstrap) देखें।

एक्ज़ीक्यूटेबल का आइकन और रनटाइम विंडो-आइकन हेल्पर पैकेज का ही हिस्सा हैं: `package.blood`, `assets/icon/blood-office.res.lib` (`blood-office.rc` + `blood-office.ico` से कंपाइल) लिंक करता है और `build-support/icon/window_icon.c` कंपाइल करता है। लोगो बदलने के बाद ICO, रिसोर्स फ़ाइल और वेब ब्रांडिंग `python scripts/build_icon_res.py --web` से फिर से बनाएँ।

### macOS और Linux

मानक Blood फ़्लो (`blood pkg lock && blood test --engine vm --all-reaching && blood build office.main -o blood-office`) अपस्ट्रीम `pkg/ui` आवश्यकताओं के साथ उपयोग करें:

- **macOS 15+ Apple Silicon:** Xcode Command Line Tools 16.3+।
- **Linux x86-64:** Clang 19+, एक Vulkan ड्राइवर, `wgpu-native` v29, और Wayland, XCB, xkbcommon, FreeType, HarfBuzz तथा Fontconfig के लिए डेवलपमेंट पैकेज।

`ui.desktop` के ज़रिए नेटिव फ़ाइल डायलॉग Windows और macOS पर लागू हैं। Linux पर अपस्ट्रीम `ui.desktop` डायलॉग के लिए `Unsupported` लौटाता है, इसलिए वहाँ `--convert` और `--write-samples` उपयोग करें।

---

## टेस्टिंग और सत्यापन

```sh
blood test --engine vm --all-reaching     # 30 unit, roundtrip, formula, codec, and state tests
blood lint src/                           # static lint (exit 0, no warnings)
python scripts/validate_samples.py <dir>  # independent parser validation of generated files
```

हर push और pull request पर क्या सत्यापित होता है ([`.github/workflows/windows.yml`](../../.github/workflows/windows.yml)):

1. **स्टैटिक विश्लेषण:** `blood pkg lock`, `blood check` और `blood lint src/`।
2. **Blood VM टेस्ट सुइट (30 टेस्ट):** दस्तावेज़ मॉडल, Markdown/CSV/JSON राउंडट्रिप, अनडू/रीडू और शुद्ध GUI स्टेट ट्रांज़िशन, फ़ॉर्मूला प्राथमिकता/फ़ंक्शन/साइकिल/त्रुटि प्रबंधन, और `.docx`/`.xlsx`/`.pptx` एनकोड→डिकोड राउंडट्रिप। निर्यातित PDF बाइटों को Blood के स्वतंत्र `pdf` पैकेज से पार्स किया जाता है।
3. **नेटिव Windows बिल्ड:** `windows-latest` पर Blood के वास्तविक `ui` स्टैक से कंपाइल किया जाता है, एम्बेडेड आइकन संसाधन की जाँच होती है, और CLI स्मोक टेस्ट (`--version`, `--help`, `--write-samples`, रूपांतरण और त्रुटि एक्ज़िट कोड) से परखा जाता है।
4. **स्वतंत्र इंटरऑपरेबिलिटी जाँचें:** `scripts/validate_samples.py` जनरेट की गई और रूपांतरित `.docx`, `.xlsx`, `.pptx`, `.pdf`, `.csv`, `.md` तथा नेटिव JSON फ़ाइलों को `python-docx`, `openpyxl`, `python-pptx` और `pypdf` से खोलता है और शैलियों, नंबरिंग, फ़ॉर्मूलों, कैश किए गए मानों, संख्या प्रारूपों, स्लाइड ज्यामिति तथा निकाले गए टेक्स्ट की पुष्टि करता है।
5. **विज़ुअल और विंडो जाँचें:** ऑफ़स्क्रीन `--headless-render` कैप्चर (ऊपर के स्क्रीनशॉट) और विंडो बनाना, `PrintWindow` कैप्चर तथा साफ़ `WM_CLOSE` एक्ज़िट को कवर करने वाला Win32 लाइफ़साइकिल टेस्ट।

---

## आर्किटेक्चर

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

शुद्ध लॉजिक, कोडेक और स्टेट ट्रांज़िशन कोई होस्ट `needs` घोषित नहीं करते, इसलिए वे Blood के VM इंजन पर चलते हैं; I/O शेल (`gui.blood`, `app_files.blood`) और CLI तक सीमित है। लेयर आरेख, OOXML/PDF पाइपलाइन विवरण, Windows TLS बूटस्ट्रैप और डिज़ाइन ट्रेड-ऑफ़ के लिए [docs/ARCHITECTURE.md](../../docs/ARCHITECTURE.md) पढ़ें।

---

## फ़ॉर्मैट समर्थन

| फ़ॉर्मैट | स्टूडियो | इंपोर्ट | एक्सपोर्ट | नोट्स |
|---|---|---|---|---|
| `.docx` | Writer | हाँ | हाँ | शैलियाँ, नंबरिंग, संरेखण, run गुण, कोर गुण, टेबल |
| `.pdf` | Writer | — | हाँ | PDF 1.4, A4, Helvetica/Courier Type1 फ़ॉन्ट, निकालने योग्य टेक्स्ट, टेबल ग्रिड |
| `.md`, `.txt` | Writer | हाँ | हाँ | हेडिंग, कोट्स, कोड फ़ेंस, सूचियाँ, इम्फ़ेसिस मार्कर, पाइप टेबल |
| `.html`, `.htm` | Writer | हाँ | — | हेडिंग, पैराग्राफ़, सूचियाँ, कोट्स, एंटिटी और टेबल Writer सामग्री बन जाते हैं |
| `.bdoc` | Writer | हाँ | हाँ | लॉसलेस नेटिव JSON |
| `.xlsx` | Calc | हाँ | हाँ | साझा स्ट्रिंग, कैश किए गए मानों वाले फ़ॉर्मूले, शैलियाँ, बहु-शीट |
| `.csv`, `.tsv` | Calc | हाँ | हाँ | RFC 4180 क्वोटिंग; एक्सपोर्ट सक्रिय शीट के मूल्यांकित मान लिखता है |
| `.bsheet` | Calc | हाँ | हाँ | लॉसलेस नेटिव JSON |
| `.pptx` | Slides | हाँ | हाँ | मास्टर, लेआउट, थीम, 16:9, DrawingML टेक्स्ट शेप |
| `.bslides` | Slides | हाँ | हाँ | लॉसलेस नेटिव JSON |

पुराने बाइनरी फ़ॉर्मैट (`.doc`, `.xls`, `.ppt`) और एन्क्रिप्टेड आर्काइव समर्थित नहीं हैं। पूरी फ़ीचर-दर-फ़ीचर मैट्रिक्स [docs/COMPATIBILITY.md](../COMPATIBILITY.md) में है।

---

## दस्तावेज़ीकरण

| दस्तावेज़ | सामग्री |
|---|---|
| [यूज़र गाइड](../USER_GUIDE.md) | स्टूडियो टूर, फ़ॉर्मूला संदर्भ, शॉर्टकट, CLI उदाहरण, समस्या निवारण |
| [आर्किटेक्चर](../ARCHITECTURE.md) | लेयर, मॉड्यूल मैप, OOXML/PDF पाइपलाइन, Windows बूटस्ट्रैप, एक्सटेंशन पॉइंट |
| [कम्पैटिबिलिटी मैट्रिक्स](../COMPATIBILITY.md) | हर फ़ॉर्मैट और फ़ीचर के लिए इंपोर्ट/एक्सपोर्ट/संरक्षण की स्थिति |
| [योगदान गाइड](../../CONTRIBUTING.md) | डेवलपमेंट सेटअप, कोडिंग परंपराएँ, क्वालिटी गेट, रिलीज़ प्रक्रिया |
| [चेंजलॉग](../../CHANGELOG.md) | Keep a Changelog प्रारूप में रिलीज़ इतिहास |
| [सुरक्षा नीति](../../SECURITY.md) | समर्थित संस्करण और निजी वल्नरेबिलिटी रिपोर्टिंग |
| [सहायता](../../SUPPORT.md) | प्रश्न पूछने और समस्याएँ रिपोर्ट करने के स्थान |
| [आचार संहिता](../../CODE_OF_CONDUCT.md) | समुदाय की अपेक्षाएँ (Contributor Covenant 2.1) |

---

## कार्यक्षेत्र और सीमाएँ

Blood Office एक ठोस नेटिव एप्लिकेशन है, फ़ीचर-पूर्ण Microsoft Office क्लोन नहीं। वर्तमान मॉडल और कोडेक की जानबूझकर रखी गई सीमाएँ:

- **Writer:** फ़ॉर्मैटिंग प्रति पैराग्राफ़ संग्रहीत होती है (एक शैली, बोल्ड/इटैलिक/अंडरलाइन फ़्लैग, आकार और रंग); टेबल प्रति सेल एक बोल्ड/संरेखण फ़्लैग संग्रहीत करते हैं। फ़्लोटिंग इमेज, हेडर/फ़ुटर, फ़ुटनोट, ट्रैक्ड चेंजेस और एम्बेडेड फ़ॉन्ट राउंडट्रिप नहीं होते; बाहरी `.docx` फ़ाइलों के इनलाइन रन इंपोर्ट पर फ़्लैट हो जाते हैं।
- **Calc:** फ़ॉर्मूले प्रति सेल, साइकिल-गहराई गार्ड के साथ माँग पर मूल्यांकित होते हैं; कंडीशनल-फ़ॉर्मैट नियम नेटिव `.bsheet` प्रारूप में संग्रहीत रहते हैं, अभी `.xlsx` एक्सपोर्ट में नहीं। क्रॉस-शीट संदर्भ, डिफ़ाइंड नेम, पिवट टेबल, चार्ट और मैक्रो लागू नहीं हैं। कॉलम की चौड़ाई स्क्रीन पर स्थिर है।
- **Slides:** स्लाइड टेक्स्ट प्लेसहोल्डर, स्पीकर नोट्स, पृष्ठभूमि और एक्सेंट के इर्द-गिर्द संरचित होते हैं; फ़्री-फ़ॉर्म शेप, एम्बेडेड मीडिया और एनिमेशन दायरे से बाहर हैं, और स्पीकर नोट्स `.pptx` में नहीं लिखे जाते।
- **Platform:** Blood स्वयं प्री-अल्फ़ा है, और Windows पर `ui` अपस्ट्रीम में प्रायोगिक है (D3D12 + DirectWrite)।

---

## योगदान

इश्यू और पुल रिक्वेस्ट का स्वागत है। [CONTRIBUTING.md](../../CONTRIBUTING.md) से शुरू करें, बग रिपोर्ट और फ़ीचर रिक्वेस्ट के लिए इश्यू फ़ॉर्म का उपयोग करें, और पुल रिक्वेस्ट खोलने से पहले वहाँ सूचीबद्ध क्वालिटी गेट चलाएँ। सुरक्षा संबंधी समस्याएँ [SECURITY.md](../../SECURITY.md) का पालन करें।

## Star History

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="../assets/star-history-dark.png">
    <source media="(prefers-color-scheme: light)" srcset="../assets/star-history-light.png">
    <img src="../assets/star-history-dark.png" width="1200" alt="Blood Office GitHub star history">
  </picture>
</p>

---

## लाइसेंस और श्रेय

[MIT लाइसेंस](../../LICENSE)।

[Blood](https://github.com/anomalyco/blood) भाषा इकोसिस्टम के लिए बनाया गया (Blood MIT-लाइसेंस्ड है, `anomalyco/blood`, कंपाइलर और पैकेज `v0.0.30`)। Blood के आधिकारिक `ui`, `ui.app`, `ui.desktop`, `zip` और `xml` रनटाइम पैकेजों का और टेस्ट सत्यापन के लिए `pdf` पैकेज का उपयोग करता है।
