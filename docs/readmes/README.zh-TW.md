<div align="center">

<img src="../../assets/icon/blood-office.png" width="120" height="120" alt="Blood Office 圖示">

# Blood Office

[![CI](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml/badge.svg?branch=main)](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml)
[![發行](../assets/badges/release.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Windows](../assets/badges/windows.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Linux](../assets/badges/linux.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![macOS](../assets/badges/macos.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![下載次數](../assets/badges/downloads.svg)](https://github.com/saboorsarem/Blood-Office/releases)
[![星標](../assets/badges/stars.svg)](https://github.com/saboorsarem/Blood-Office/stargazers)
[![授權條款：MIT](../assets/badges/license.svg)](../../LICENSE)
[![Blood 0.0.30](../assets/badges/blood.svg)](https://github.com/anomalyco/blood)
[![專案網站](../assets/badges/site.svg)](https://saboorsarem.com)
[![Featured on blood.so](../assets/badges/bloodso.svg)](https://blood.so/)

**一款使用 [Blood](https://github.com/anomalyco/blood) 程式語言編寫的原生桌面辦公套件——包含 Writer、Calc 與 Slides 三大元件。**

</div>

## 語言切換

<strong>English</strong> · <a href="README.es.md">Español</a> · <a href="README.pt.md">Português</a> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <strong>繁體中文</strong> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a> · <a href="README.prs.md">دری</a>

<p align="center">
  <a href="https://x.com/saborsarem"><img src="../assets/badges/x-follow-us.svg" alt="在 X 上追蹤我們"></a>
</p>

Blood Office 在單一 GPU 加速視窗中執行三個完整的文件工作室，建構於 Blood 自有的 `ui` / `ui.app` / `ui.desktop` 套件之上（Windows 上為 Win32 + Direct3D 12 + DirectWrite）。文件模型、試算表公式引擎、OpenXML 編解碼器、CSV/Markdown 支援以及 PDF 1.4 寫入器全都是純 Blood 原始碼檔案——應用程式中不含 Electron，沒有瀏覽器引擎，也沒有 C# 或 Python 執行階段。

> **語言狀態：** Blood 尚處於 pre-alpha 階段。Blood Office 在 `package.blood` 與 `package.lock` 中將編譯器及各套件鎖定為 **`0.0.30`**。


---

## 目錄

- [螢幕擷圖](#螢幕擷圖)
- [工作室](#工作室)
- [下載與快速開始](#下載與快速開始)
- [命令列介面](#命令列介面)
- [從原始碼建置](#從原始碼建置)
- [測試與驗證](#測試與驗證)
- [架構](#架構)
- [格式支援](#格式支援)
- [說明文件](#說明文件)
- [範圍與限制](#範圍與限制)
- [參與貢獻](#參與貢獻)
- [Star History](#star-history)
- [授權與致謝](#授權與致謝)

---

## 螢幕擷圖

以下擷圖由 Blood Office 原生的 Direct3D 12 + DirectWrite 渲染管線產生（1440×900 視窗，2× 縮放）：

| Writer | Calc |
|---|---|
| ![Blood Office Writer](../screenshots/writer.png) | ![Blood Office Calc](../screenshots/calc.png) |

| Slides | Present 模式 |
|---|---|
| ![Blood Office Slides](../screenshots/slides.png) | ![Blood Office Present 模式](../screenshots/present.png) |

---

## 工作室

### Writer — `src/model.blood`, `src/docx.blood`, `src/pdfout.blood`

- 段落樣式（Normal、Title、Subtitle、Heading 1–3、Quote、Code）、對齊方式（靠左、置中、靠右、兩端對齊）、粗體、斜體、底線、字型大小、文字色彩，以及項目符號與編號清單。
- 支援直接在頁面上編輯、文件大綱導覽、尋找與取代，以及即時的字數/字元數/段落數/頁數統計。
- 支援列與欄可編輯的表格、標題列切換、每個儲存格的粗體與對齊設定，以及儲存格選取；表格會匯出為真正的 Word 表格，在 PDF 中以網格渲染，並可透過 Markdown 管線表格（pipe tables）往返轉換。
- 可讀寫 **`.docx`（WordprocessingML）**，支援具名樣式、編號定義、run 屬性與文件屬性；另外還支援 **Markdown**、純文字、原生 **`.bdoc`**，以及多頁 **PDF 1.4** 匯出（Helvetica/Courier Type1 字型、WinAnsi 編碼、xref 表、頁碼）。

### Calc — `src/calc_model.blood`, `src/formula.blood`, `src/xlsx.blood`, `src/csvcodec.blood`

- 多工作表活頁簿，附工作表索引標籤（新增、重新命名、移除、切換），支援插入/刪除列、依數值排序、自動加總（AutoSum）、粗體、填滿色彩、對齊方式以及五種數字格式。
- 公式列即時顯示計算結果，支援方向鍵瀏覽與點選；遞迴下降公式引擎涵蓋參照（`A1`、`$B$2`）、範圍、算術運算、`%`、比較運算、`&` 字串串接，以及 30 多個函數（`SUM`、`AVERAGE`、`IF`、`IFERROR`、`AND`、`OR`、`NOT`、`MIN`、`MAX`、`COUNT`、`COUNTA`、`ROUND`、`MOD`、`POWER`、`SQRT`、`CONCAT`、`LEFT`、`RIGHT`、`MID`、`FIND`、`SEARCH`、`SUBSTITUTE`、`VALUE`、`ISNUMBER`、`ISTEXT` 等），並處理 `#DIV/0!`、`#NAME?`、`#REF!`、`#CYCLE!`、`#NUM!`、`#VALUE!` 等錯誤。
- 支援為每一欄設定條件格式規則（大於/小於/等於某個數字，並附色彩選擇器），依儲存格計算後的值醒目提示符合的儲存格；規則會保存在原生 `.bsheet` 格式中。
- 可讀寫 **`.xlsx`（SpreadsheetML）**，支援共用字串、公式儲存格及其快取結果、多工作表部分與樣式往返（`numFmt`、對齊、粗體）；另外還支援 **CSV/TSV**（RFC 4180 引號規則、多行欄位、BOM 處理）與原生 **`.bsheet`**。

### Slides — `src/slides_model.blood`, `src/pptx.blood`

- 六種版面配置（Title Slide、Title + Content、Two Column、Section、Quote、Blank）、五種佈景主題預設集、演講者備註、可插入/複製/刪除/重新排序的投影片欄，以及 16:9 畫布上的直接編輯。
- 全螢幕 **Present** 模式，支援鍵盤瀏覽（`←` `→` `Enter` `PageUp` `PageDown` `Esc`）。
- 可讀寫 **`.pptx`（PresentationML）**，支援投影片母片、版面配置、佈景主題、16:9 投影片大小、DrawingML 文字圖形與項目符號、對比度感知色彩與純色背景；另外還支援原生 **`.bslides`**。

### 共享外殼 — `src/gui.blood`, `src/app_state.blood`, `src/app_files.blood`, `src/cli.blood`

- 三份文件同時保持開啟；在 Writer / Calc / Slides 之間切換絕不會遺失工作內容。
- 頂端介面列上有復原/重做按鈕，每個工作室擁有獨立的復原/重做歷程，透過 `ui.desktop` 呼叫原生 Win32 開啟/儲存對話方塊，快速鍵（`Ctrl+S`、`Ctrl+Shift+S`、`Ctrl+O`、`Ctrl+N`、`Ctrl+Z`、`Ctrl+Y`、`Esc`），以及狀態列、強制回應對話方塊、入門範本與批次 CLI 轉換。
- 原生應用程式圖示（即透明的圓角方形 Blood Office 標誌）以 Windows 圖示資源的形式內嵌，並在執行階段套用到視窗、工作列與 Alt+Tab 切換器。

---

## 下載與快速開始

### 預先建置的 Windows 版本

1. 從[最新發行版本](https://github.com/saboorsarem/Blood-Office/releases/latest)下載 **`blood-office-windows-x86_64.zip`**。
2. （選用）使用同一發行版本中的 `SHA256SUMS.txt` 進行驗證：

   ```powershell
   certutil -hashfile blood-office-windows-x86_64.zip SHA256
   ```

3. 解壓縮封存檔並執行 `blood-office.exe`。該套件內含 `README.md`、`LICENSE`、`CHANGELOG.md` 與範例文件。

**系統需求：** Windows 10/11 x86-64 且具備 Direct3D 12 —— 硬體 GPU 或內建 WARP 軟體介面卡皆可運作。

---

## 命令列介面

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

| 工作室 | 轉換輸入格式 | 轉換輸出格式 |
|---|---|---|
| Writer | `.docx`, `.md`, `.markdown`, `.txt`, `.bdoc` | `.docx`, `.pdf`, `.md`, `.txt`, `.bdoc` |
| Calc | `.xlsx`, `.csv`, `.tsv`, `.bsheet` | `.xlsx`, `.csv`, `.tsv`, `.bsheet` |
| Slides | `.pptx`, `.bslides` | `.pptx`, `.bslides` |

結束代碼：`0` 表示成功，`1` 表示轉換或 I/O 失敗，`2` 表示用法無效。範例與工作流程請參閱[使用者指南](../USER_GUIDE.md)。

---

## 從原始碼建置

Blood 的套件管理器會從 `anomalyco/blood` 的 `v0.0.30` 標籤取得 `ui`、`ui.app`、`ui.desktop`、`zip` 與 `xml`（`source: .Blood`，鎖定於 `package.lock`）。`pdf` 是僅用於測試的相依套件，用來交叉驗證匯出的 PDF。

### Windows — Visual Studio C++ Build Tools（標準流程）

開啟 **x64 Native Tools Command Prompt for VS 2022**，確定 Clang 16+ 與 `lld-link.exe` 位於 `PATH` 上：

```bat
blood pkg lock
blood check
blood lint src/
blood test --engine vm --all-reaching
blood build office.main -o blood-office.exe
blood-office.exe
```

### Windows — 獨立 LLVM + Windows SDK（無 Visual Studio CRT）

如果你的機器上裝有 Clang/LLVM 與 Windows 10/11 SDK，但沒有 MSVC CRT 標頭檔或匯入程式庫，請使用 `build-support/win/` 中自包含的開機引導程式與 `scripts/windows_toolchain.py`：

```sh
python scripts/windows_toolchain.py setup     # build CRT import/startup libs into .blood-win/crt-libs
python scripts/windows_toolchain.py check     # blood check --all-errors
python scripts/windows_toolchain.py lint src/
python scripts/windows_toolchain.py test      # blood test --engine vm --all-reaching
python scripts/windows_toolchain.py build     # native office.main -> .blood-win/blood-office.exe (+ PE TLS fixup)
python scripts/windows_toolchain.py run -- --write-samples examples
```

此開機引導程式提供 CRT 標頭檔墊片（其中包含一個轉送至 Clang 自帶 `immintrin.h` 的 `intrin.h`，讓 SDK 26100 的 `wchar.h` 在沒有 MSVC 內嵌組譯標頭檔的情況下也能看到 AVX2 型別）、一個會依序執行 `.CRT$XCA`…`.CRT$XCZ` 初始化器的 `mainCRTStartup`、真正逐頁探測的 `__chkstk`、TLS 錨點、為 ucrt 26100 `dllimport` 呼叫點準備的 `wmemchr` 存根、由系統 DLL 匯出表產生的乾淨匯入程式庫，以及一個把 `_tls_used` 指向已連結 `.tls` 邊界的連結後 PE 修正。此腳本還會把標頭檔墊片安裝到 Clang 的資源 include 目錄樹中，並建置一個不依賴 CRT 的小型啟動器（`scripts/cc_include_shim.c`），在 Blood 掃描外部套件的 C 程式碼之前透過 `-I` 把這些墊片加到包含路徑最前面。`windows-latest` 上的 CI 使用的正是 `python scripts/windows_toolchain.py build -o blood-office.exe` 這條路徑。PowerShell 包裝腳本見 `scripts/build-windows.ps1` 與 `scripts/test-windows.ps1`。技術原理詳見 [docs/ARCHITECTURE.md](../ARCHITECTURE.md#5-windows-native-bootstrap)。

可執行檔的圖示與執行階段視窗圖示輔助程式是套件自身的一部分：`package.blood` 連結 `assets/icon/blood-office.res.lib`（由 `blood-office.rc` + `blood-office.ico` 編譯而來），並編譯 `build-support/icon/window_icon.c`。修改標誌之後，請使用 `python scripts/build_icon_res.py --web` 重新產生 ICO、資源檔與網頁品牌素材。

### macOS 與 Linux

使用標準的 Blood 流程（`blood pkg lock && blood test --engine vm --all-reaching && blood build office.main -o blood-office`），並滿足上游 `pkg/ui` 的需求：

- **macOS 15+ Apple Silicon：** Xcode Command Line Tools 16.3+。
- **Linux x86-64：** Clang 19+、Vulkan 驅動程式、`wgpu-native` v29，以及 Wayland、XCB、xkbcommon、FreeType、HarfBuzz 與 Fontconfig 的開發套件。

透過 `ui.desktop` 實現的原生檔案對話方塊在 Windows 與 macOS 上皆已實作。在 Linux 上，上游 `ui.desktop` 對對話方塊回傳 `Unsupported`，因此請在該平台使用 `--convert` 與 `--write-samples`。

---

## 測試與驗證

```sh
blood test --engine vm --all-reaching     # 30 unit, roundtrip, formula, codec, and state tests
blood lint src/                           # static lint (exit 0, no warnings)
python scripts/validate_samples.py <dir>  # independent parser validation of generated files
```

每次推送與拉取請求都會驗證以下內容（[`.github/workflows/windows.yml`](../../.github/workflows/windows.yml)）：

1. **靜態分析：** `blood pkg lock`、`blood check` 與 `blood lint src/`。
2. **Blood VM 測試套件（30 項測試）：** 文件模型、Markdown/CSV/JSON 往返轉換、復原/重做與純 GUI 狀態轉換、公式優先順序/函數/循環參照/錯誤處理，以及 `.docx`/`.xlsx`/`.pptx` 的編碼→解碼往返。匯出的 PDF 位元組由 Blood 獨立的 `pdf` 套件解析。
3. **原生 Windows 建置：** 在 `windows-latest` 上透過 Blood 真實的 `ui` 技術堆疊編譯，檢查是否內嵌圖示資源，並執行 CLI 煙霧測試（`--version`、`--help`、`--write-samples`、格式轉換與錯誤結束代碼）。
4. **獨立的互通性檢查：** `scripts/validate_samples.py` 使用 `python-docx`、`openpyxl`、`python-pptx` 與 `pypdf` 開啟產生及轉換出的 `.docx`、`.xlsx`、`.pptx`、`.pdf`、`.csv`、`.md` 與原生 JSON 檔案，斷言樣式、編號、公式、快取值、數字格式、投影片幾何資訊與擷取出的文字。
5. **視覺與視窗檢查：** 離屏 `--headless-render` 擷圖（即上面的擷圖），以及涵蓋視窗建立、`PrintWindow` 擷取與乾淨 `WM_CLOSE` 結束的 Win32 生命週期測試。

---

## 架構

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

純邏輯、編解碼器與狀態轉換不宣告任何主機 `needs`，因此在 Blood 的 VM 引擎上執行；I/O 僅限於外殼層（`gui.blood`、`app_files.blood`）與 CLI。分層圖、OOXML/PDF 管線細節、Windows TLS 引導與設計權衡請閱讀 [docs/ARCHITECTURE.md](../ARCHITECTURE.md)。

---

## 格式支援

| 格式 | 工作室 | 匯入 | 匯出 | 備註 |
|---|---|---|---|---|
| `.docx` | Writer | 是 | 是 | 樣式、編號、對齊、run 屬性、核心屬性、表格 |
| `.pdf` | Writer | — | 是 | PDF 1.4、A4、Helvetica/Courier Type1 字型、可擷取文字、表格網格 |
| `.md`, `.txt` | Writer | 是 | 是 | 標題、引用、程式碼圍籬、清單、強調標記、管線表格 |
| `.html`, `.htm` | Writer | 是 | — | 標題、段落、清單、引用、實體與表格會成為 Writer 內容 |
| `.bdoc` | Writer | 是 | 是 | 無損原生 JSON |
| `.xlsx` | Calc | 是 | 是 | 共用字串、帶快取值的公式、樣式、多工作表 |
| `.csv`, `.tsv` | Calc | 是 | 是 | RFC 4180 引號規則；匯出時寫入使用中工作表計算後的值 |
| `.bsheet` | Calc | 是 | 是 | 無損原生 JSON |
| `.pptx` | Slides | 是 | 是 | 母片、版面配置、佈景主題、16:9、DrawingML 文字圖形 |
| `.bslides` | Slides | 是 | 是 | 無損原生 JSON |

舊版二進位格式（`.doc`、`.xls`、`.ppt`）與加密的封存檔不受支援。完整的功能級對照表見 [docs/COMPATIBILITY.md](../COMPATIBILITY.md)。

---

## 說明文件

| 文件 | 內容 |
|---|---|
| [使用者指南](../USER_GUIDE.md) | 各工作室導覽、公式參考、快速鍵、CLI 範例、疑難排解 |
| [架構](../ARCHITECTURE.md) | 分層、模組圖、OOXML/PDF 管線、Windows 引導、擴充點 |
| [相容性矩陣](../COMPATIBILITY.md) | 每種格式與功能的匯入/匯出/保留狀態 |
| [貢獻指南](../../CONTRIBUTING.md) | 開發環境設定、程式碼慣例、品質關卡、發行流程 |
| [更新記錄](../../CHANGELOG.md) | Keep a Changelog 格式的發行歷史 |
| [安全性原則](../../SECURITY.md) | 支援的版本與私下回報漏洞的方式 |
| [支援](../../SUPPORT.md) | 提問與回報問題的管道 |
| [行為準則](../../CODE_OF_CONDUCT.md) | 社群期望（Contributor Covenant 2.1） |

---

## 範圍與限制

Blood Office 是一套規模可觀的原生應用程式，而非功能齊備的 Microsoft Office 複製品。目前模型與編解碼器刻意設下的界線如下：

- **Writer：** 格式設定按段落儲存（一種樣式、粗體/斜體/底線旗標、大小與色彩）；表格為每個儲存格儲存一個粗體/對齊旗標。浮動圖片、頁首/頁尾、註腳、追蹤修訂與內嵌字型不做往返轉換；來自外部 `.docx` 檔案的內聯 run 在匯入時會被扁平化。
- **Calc：** 公式按儲存格視需求求值，並具循環參照深度防護；條件格式規則會保存在原生 `.bsheet` 格式中，尚不會保存於 `.xlsx` 匯出。跨工作表參照、定義名稱、樞紐分析表、圖表與巨集均未實作。欄寬在畫面上是固定的。
- **Slides：** 投影片圍繞文字預留位置、演講者備註、背景與強調色建構；自由形狀、內嵌媒體與動畫不在範圍內，且演講者備註不會寫入 `.pptx`。
- **平台：** Blood 本身尚處於 pre-alpha 階段，Windows 上的 `ui` 在上游仍屬實驗性（D3D12 + DirectWrite）。

---

## 參與貢獻

歡迎提交 Issue 與拉取請求。請先閱讀 [CONTRIBUTING.md](../../CONTRIBUTING.md)，回報錯誤與功能請求時請使用 issue 表單，並在建立拉取請求之前執行其中列出的品質關卡。安全性問題請遵循 [SECURITY.md](../../SECURITY.md)。

## Star History

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="../assets/star-history-dark.png">
    <source media="(prefers-color-scheme: light)" srcset="../assets/star-history-light.png">
    <img src="../assets/star-history-dark.png" width="1200" alt="Blood Office GitHub star history">
  </picture>
</p>

---

## 授權與致謝

[MIT 授權條款](../../LICENSE)。

為 [Blood](https://github.com/anomalyco/blood) 語言生態系而打造（Blood 採用 MIT 授權，`anomalyco/blood`，編譯器與套件版本為 `v0.0.30`）。使用 Blood 官方的 `ui`、`ui.app`、`ui.desktop`、`zip` 與 `xml` 執行階段套件，以及用於測試驗證的 `pdf` 套件。
