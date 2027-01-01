<div align="center">

<img src="../../assets/icon/blood-office.png" width="120" height="120" alt="Blood Office 图标">

# Blood Office

[![CI](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml/badge.svg?branch=main)](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml)
[![发布](../assets/badges/release.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Windows](../assets/badges/windows.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Linux](../assets/badges/linux.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![macOS](../assets/badges/macos.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![下载量](../assets/badges/downloads.svg)](https://github.com/saboorsarem/Blood-Office/releases)
[![星标](../assets/badges/stars.svg)](https://github.com/saboorsarem/Blood-Office/stargazers)
[![许可证：MIT](../assets/badges/license.svg)](../../LICENSE)
[![Blood 0.0.30](../assets/badges/blood.svg)](https://github.com/anomalyco/blood)
[![项目网站](../assets/badges/site.svg)](https://saboorsarem.com)
[![Featured on blood.so](../assets/badges/bloodso.svg)](https://blood.so/)

**一款使用 [Blood](https://github.com/anomalyco/blood) 编程语言编写的原生桌面办公套件——包含 Writer、Calc 和 Slides 三大组件。**

</div>

## 语言切换

<strong>English</strong> · <a href="README.es.md">Español</a> · <a href="README.pt.md">Português</a> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <strong>简体中文</strong> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a> · <a href="README.prs.md">دری</a>

<p align="center">
  <a href="https://x.com/saborsarem"><img src="../assets/badges/x-follow-us.svg" alt="在 X 上关注我们"></a>
</p>

Blood Office 在一个 GPU 加速的窗口中运行三个完整的文档工作室，构建于 Blood 自有的 `ui` / `ui.app` / `ui.desktop` 包之上（在 Windows 上为 Win32 + Direct3D 12 + DirectWrite）。文档模型、电子表格公式引擎、OpenXML 编解码器、CSV/Markdown 支持以及 PDF 1.4 写入器全部是纯 Blood 源文件——应用中不含 Electron，没有浏览器引擎，也没有 C# 或 Python 运行时。

> **语言状态：** Blood 尚处于 pre-alpha 阶段。Blood Office 在 `package.blood` 和 `package.lock` 中将编译器及各包锁定为 **`0.0.30`**。


---

## 目录

- [截图](#截图)
- [工作室](#工作室)
- [下载与快速开始](#下载与快速开始)
- [命令行界面](#命令行界面)
- [从源码构建](#从源码构建)
- [测试与验证](#测试与验证)
- [架构](#架构)
- [格式支持](#格式支持)
- [文档](#文档)
- [范围与限制](#范围与限制)
- [参与贡献](#参与贡献)
- [Star History](#star-history)
- [许可证与致谢](#许可证与致谢)

---

## 截图

以下截图由 Blood Office 原生的 Direct3D 12 + DirectWrite 渲染管线生成（1440×900 窗口，2× 缩放）：

| Writer | Calc |
|---|---|
| ![Blood Office Writer](../screenshots/writer.png) | ![Blood Office Calc](../screenshots/calc.png) |

| Slides | Present 模式 |
|---|---|
| ![Blood Office Slides](../screenshots/slides.png) | ![Blood Office Present 模式](../screenshots/present.png) |

---

## 工作室

### Writer — `src/model.blood`, `src/docx.blood`, `src/pdfout.blood`

- 段落样式（Normal、Title、Subtitle、Heading 1–3、Quote、Code）、对齐方式（左对齐、居中、右对齐、两端对齐）、加粗、斜体、下划线、字号、文字颜色，以及项目符号和编号列表。
- 支持直接在页面上编辑、文档大纲导航、查找与替换，以及实时的字数/字符数/段落数/页数统计。
- 支持行与列可编辑的表格、表头行切换、按单元格的加粗与对齐设置以及单元格选择；表格会导出为真正的 Word 表格，在 PDF 中渲染为网格，并可通过 Markdown 管道表格（pipe tables）往返转换。
- 可读写 **`.docx`（WordprocessingML）**，支持命名样式、编号定义、run 属性和文档属性；另外还支持 **Markdown**、纯文本、原生 **`.bdoc`**，以及多页 **PDF 1.4** 导出（Helvetica/Courier Type1 字体、WinAnsi 编码、xref 表、页码）。

### Calc — `src/calc_model.blood`, `src/formula.blood`, `src/xlsx.blood`, `src/csvcodec.blood`

- 多工作表工作簿，带工作表标签（添加、重命名、删除、切换），支持插入/删除行、按数值排序、自动求和（AutoSum）、加粗、填充色、对齐方式以及五种数字格式。
- 公式栏实时显示计算结果，支持方向键导航和点击选择；递归下降公式引擎涵盖引用（`A1`、`$B$2`）、区域、算术运算、`%`、比较运算、`&` 字符串连接，以及 30 多个函数（`SUM`、`AVERAGE`、`IF`、`IFERROR`、`AND`、`OR`、`NOT`、`MIN`、`MAX`、`COUNT`、`COUNTA`、`ROUND`、`MOD`、`POWER`、`SQRT`、`CONCAT`、`LEFT`、`RIGHT`、`MID`、`FIND`、`SEARCH`、`SUBSTITUTE`、`VALUE`、`ISNUMBER`、`ISTEXT` 等），并处理 `#DIV/0!`、`#NAME?`、`#REF!`、`#CYCLE!`、`#NUM!`、`#VALUE!` 等错误。
- 支持为每一列设置条件格式规则（大于/小于/等于某个数字，并带有颜色选择器），依据单元格计算后的值高亮匹配的单元格；规则会持久保存在原生 `.bsheet` 格式中。
- 可读写 **`.xlsx`（SpreadsheetML）**，支持共享字符串、公式单元格及其缓存结果、多工作表部件以及样式往返（`numFmt`、对齐、加粗）；另外还支持 **CSV/TSV**（RFC 4180 引号规则、多行字段、BOM 处理）和原生 **`.bsheet`**。

### Slides — `src/slides_model.blood`, `src/pptx.blood`

- 六种版式（Title Slide、Title + Content、Two Column、Section、Quote、Blank）、五种主题预设、演讲者备注、可插入/复制/删除/重新排序的幻灯片栏，以及在 16:9 画布上的内联编辑。
- 全屏 **Present** 模式，支持键盘导航（`←` `→` `Enter` `PageUp` `PageDown` `Esc`）。
- 可读写 **`.pptx`（PresentationML）**，支持幻灯片母版、版式、主题、16:9 幻灯片尺寸、DrawingML 文本形状和项目符号、对比度感知配色以及纯色背景；另外还支持原生 **`.bslides`**。

### 共享外壳 — `src/gui.blood`, `src/app_state.blood`, `src/app_files.blood`, `src/cli.blood`

- 三个文档同时保持打开；在 Writer / Calc / Slides 之间切换绝不会丢失工作内容。
- 顶部界面栏中有撤销/重做按钮，每个工作室拥有独立的撤销/重做历史，通过 `ui.desktop` 调用原生 Win32 打开/保存对话框，快捷键（`Ctrl+S`、`Ctrl+Shift+S`、`Ctrl+O`、`Ctrl+N`、`Ctrl+Z`、`Ctrl+Y`、`Esc`），以及状态栏、模态对话框、入门模板和批量 CLI 转换。
- 原生应用图标（即透明的圆角方形 Blood Office 标志）以 Windows 图标资源的形式嵌入，并在运行时应用到窗口、任务栏和 Alt+Tab 切换器。

---

## 下载与快速开始

### 预构建的 Windows 版本

1. 从[最新发布版本](https://github.com/saboorsarem/Blood-Office/releases/latest)下载 **`blood-office-windows-x86_64.zip`**。
2. （可选）使用同一发布版本中的 `SHA256SUMS.txt` 进行校验：

   ```powershell
   certutil -hashfile blood-office-windows-x86_64.zip SHA256
   ```

3. 解压压缩包并运行 `blood-office.exe`。该软件包内含 `README.md`、`LICENSE`、`CHANGELOG.md` 和示例文档。

**系统要求：** Windows 10/11 x86-64 且支持 Direct3D 12 —— 硬件 GPU 或内置的 WARP 软件适配器均可运行。

---

## 命令行界面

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

| 工作室 | 转换输入格式 | 转换输出格式 |
|---|---|---|
| Writer | `.docx`, `.md`, `.markdown`, `.txt`, `.bdoc` | `.docx`, `.pdf`, `.md`, `.txt`, `.bdoc` |
| Calc | `.xlsx`, `.csv`, `.tsv`, `.bsheet` | `.xlsx`, `.csv`, `.tsv`, `.bsheet` |
| Slides | `.pptx`, `.bslides` | `.pptx`, `.bslides` |

退出码：`0` 表示成功，`1` 表示转换或 I/O 失败，`2` 表示用法无效。示例和工作流程请参阅[用户指南](../USER_GUIDE.md)。

---

## 从源码构建

Blood 的包管理器会从 `anomalyco/blood` 的 `v0.0.30` 标签获取 `ui`、`ui.app`、`ui.desktop`、`zip` 和 `xml`（`source: .Blood`，锁定在 `package.lock` 中）。`pdf` 是仅用于测试的依赖项，用来交叉校验导出的 PDF。

### Windows — Visual Studio C++ Build Tools（标准流程）

打开 **x64 Native Tools Command Prompt for VS 2022**，确保 Clang 16+ 和 `lld-link.exe` 位于 `PATH` 中：

```bat
blood pkg lock
blood check
blood lint src/
blood test --engine vm --all-reaching
blood build office.main -o blood-office.exe
blood-office.exe
```

### Windows — 独立 LLVM + Windows SDK（无 Visual Studio CRT）

如果你的机器上装有 Clang/LLVM 和 Windows 10/11 SDK，但没有 MSVC CRT 头文件或导入库，请使用 `build-support/win/` 中自包含的引导程序和 `scripts/windows_toolchain.py`：

```sh
python scripts/windows_toolchain.py setup     # build CRT import/startup libs into .blood-win/crt-libs
python scripts/windows_toolchain.py check     # blood check --all-errors
python scripts/windows_toolchain.py lint src/
python scripts/windows_toolchain.py test      # blood test --engine vm --all-reaching
python scripts/windows_toolchain.py build     # native office.main -> .blood-win/blood-office.exe (+ PE TLS fixup)
python scripts/windows_toolchain.py run -- --write-samples examples
```

该引导程序提供 CRT 头文件垫片（包括一个转发到 Clang 自带 `immintrin.h` 的 `intrin.h`，使 SDK 26100 的 `wchar.h` 在没有 MSVC 内联汇编头文件的情况下也能看到 AVX2 类型）、一个依次运行 `.CRT$XCA`…`.CRT$XCZ` 初始化器的 `mainCRTStartup`、真正逐页探测的 `__chkstk`、TLS 锚点、为 ucrt 26100 `dllimport` 调用点准备的 `wmemchr` 存根、由系统 DLL 导出生成的干净导入库，以及一个将 `_tls_used` 指向已链接 `.tls` 边界的链接后 PE 修正。该脚本还会把头文件垫片安装到 Clang 的资源 include 目录树中，并构建一个不依赖 CRT 的小型启动器（`scripts/cc_include_shim.c`），在 Blood 扫描外部包的 C 代码之前通过 `-I` 把这些垫片加到包含路径最前面。`windows-latest` 上的 CI 使用的正是 `python scripts/windows_toolchain.py build -o blood-office.exe` 这条路径。PowerShell 封装脚本见 `scripts/build-windows.ps1` 和 `scripts/test-windows.ps1`。技术原理详见 [docs/ARCHITECTURE.md](../ARCHITECTURE.md#5-windows-native-bootstrap)。

可执行文件的图标和运行时窗口图标辅助程序是软件包自身的一部分：`package.blood` 链接 `assets/icon/blood-office.res.lib`（由 `blood-office.rc` + `blood-office.ico` 编译而来），并编译 `build-support/icon/window_icon.c`。更改标志（logo）之后，请使用 `python scripts/build_icon_res.py --web` 重新生成 ICO、资源文件和网页品牌素材。

### macOS 和 Linux

使用标准的 Blood 流程（`blood pkg lock && blood test --engine vm --all-reaching && blood build office.main -o blood-office`），并满足上游 `pkg/ui` 的要求：

- **macOS 15+ Apple Silicon：** Xcode Command Line Tools 16.3+。
- **Linux x86-64：** Clang 19+、Vulkan 驱动、`wgpu-native` v29，以及 Wayland、XCB、xkbcommon、FreeType、HarfBuzz 和 Fontconfig 的开发包。

通过 `ui.desktop` 实现的原生文件对话框在 Windows 和 macOS 上均已实现。在 Linux 上，上游 `ui.desktop` 对对话框返回 `Unsupported`，因此请在该平台使用 `--convert` 和 `--write-samples`。

---

## 测试与验证

```sh
blood test --engine vm --all-reaching     # 30 unit, roundtrip, formula, codec, and state tests
blood lint src/                           # static lint (exit 0, no warnings)
python scripts/validate_samples.py <dir>  # independent parser validation of generated files
```

每次推送和拉取请求都会验证以下内容（[`.github/workflows/windows.yml`](../../.github/workflows/windows.yml)）：

1. **静态分析：** `blood pkg lock`、`blood check` 和 `blood lint src/`。
2. **Blood VM 测试套件（30 项测试）：** 文档模型、Markdown/CSV/JSON 往返转换、撤销/重做与纯 GUI 状态转换、公式优先级/函数/循环引用/错误处理，以及 `.docx`/`.xlsx`/`.pptx` 的编码→解码往返。导出的 PDF 字节由 Blood 独立的 `pdf` 包解析。
3. **原生 Windows 构建：** 在 `windows-latest` 上通过 Blood 真实的 `ui` 技术栈编译，检查是否嵌入了图标资源，并运行 CLI 冒烟测试（`--version`、`--help`、`--write-samples`、格式转换和错误退出码）。
4. **独立的互操作性检查：** `scripts/validate_samples.py` 使用 `python-docx`、`openpyxl`、`python-pptx` 和 `pypdf` 打开生成和转换出的 `.docx`、`.xlsx`、`.pptx`、`.pdf`、`.csv`、`.md` 以及原生 JSON 文件，断言样式、编号、公式、缓存值、数字格式、幻灯片几何信息和提取出的文本。
5. **视觉与窗口检查：** 离屏 `--headless-render` 截图（即上面的截图），以及覆盖窗口创建、`PrintWindow` 抓屏和干净 `WM_CLOSE` 退出的 Win32 生命周期测试。

---

## 架构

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

纯逻辑、编解码器和状态转换不声明任何宿主 `needs`，因此运行在 Blood 的 VM 引擎上；I/O 仅限于外壳层（`gui.blood`、`app_files.blood`）和 CLI。分层图、OOXML/PDF 管线细节、Windows TLS 引导以及设计权衡请阅读 [docs/ARCHITECTURE.md](../ARCHITECTURE.md)。

---

## 格式支持

| 格式 | 工作室 | 导入 | 导出 | 说明 |
|---|---|---|---|---|
| `.docx` | Writer | 是 | 是 | 样式、编号、对齐、run 属性、核心属性、表格 |
| `.pdf` | Writer | — | 是 | PDF 1.4、A4、Helvetica/Courier Type1 字体、可提取文本、表格网格 |
| `.md`, `.txt` | Writer | 是 | 是 | 标题、引用、代码围栏、列表、强调标记、管道表格 |
| `.html`, `.htm` | Writer | 是 | — | 标题、段落、列表、引用、实体和表格会成为 Writer 内容 |
| `.bdoc` | Writer | 是 | 是 | 无损原生 JSON |
| `.xlsx` | Calc | 是 | 是 | 共享字符串、带缓存值的公式、样式、多工作表 |
| `.csv`, `.tsv` | Calc | 是 | 是 | RFC 4180 引号规则；导出时写入活动工作表计算后的值 |
| `.bsheet` | Calc | 是 | 是 | 无损原生 JSON |
| `.pptx` | Slides | 是 | 是 | 母版、版式、主题、16:9、DrawingML 文本形状 |
| `.bslides` | Slides | 是 | 是 | 无损原生 JSON |

旧版二进制格式（`.doc`、`.xls`、`.ppt`）和加密的存档文件不受支持。完整的功能级对照表见 [docs/COMPATIBILITY.md](../COMPATIBILITY.md)。

---

## 文档

| 文档 | 内容 |
|---|---|
| [用户指南](../USER_GUIDE.md) | 各工作室导览、公式参考、快捷键、CLI 示例、故障排除 |
| [架构](../ARCHITECTURE.md) | 分层、模块图、OOXML/PDF 管线、Windows 引导、扩展点 |
| [兼容性矩阵](../COMPATIBILITY.md) | 每种格式和功能的导入/导出/保留状态 |
| [贡献指南](../../CONTRIBUTING.md) | 开发环境搭建、编码规范、质量门禁、发布流程 |
| [更新日志](../../CHANGELOG.md) | Keep a Changelog 格式的发布历史 |
| [安全策略](../../SECURITY.md) | 支持的版本和私下报告漏洞的方式 |
| [支持](../../SUPPORT.md) | 提问和报告问题的渠道 |
| [行为准则](../../CODE_OF_CONDUCT.md) | 社区期望（Contributor Covenant 2.1） |

---

## 范围与限制

Blood Office 是一个规模可观的本地应用，而不是功能完备的 Microsoft Office 克隆。当前模型和编解码器有意设定的边界如下：

- **Writer：** 格式按段落存储（一种样式、加粗/斜体/下划线标志、字号和颜色）；表格为每个单元格存储一个加粗/对齐标志。浮动图片、页眉/页脚、脚注、修订和嵌入字体不做往返转换；来自外部 `.docx` 文件的内联 run 在导入时会被扁平化。
- **Calc：** 公式按单元格按需计算，并带有循环引用深度防护；条件格式规则会持久保存在原生 `.bsheet` 格式中，`.xlsx` 导出暂不支持。跨工作表引用、定义名称、数据透视表、图表和宏均未实现。列宽在屏幕上是固定的。
- **Slides：** 幻灯片围绕文本占位符、演讲者备注、背景和强调色构建；自由形状、嵌入媒体和动画不在范围之内，并且演讲者备注不会写入 `.pptx`。
- **平台：** Blood 本身尚处于 pre-alpha 阶段，Windows 上的 `ui` 在上游仍是实验性的（D3D12 + DirectWrite）。

---

## 参与贡献

欢迎提交 Issue 和拉取请求。请先阅读 [CONTRIBUTING.md](../../CONTRIBUTING.md)，提交缺陷报告和功能请求时请使用 issue 表单，并在创建拉取请求之前运行其中列出的质量门禁。安全问题请遵循 [SECURITY.md](../../SECURITY.md)。

## Star History

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="../assets/star-history-dark.png">
    <source media="(prefers-color-scheme: light)" srcset="../assets/star-history-light.png">
    <img src="../assets/star-history-dark.png" width="1200" alt="Blood Office GitHub star history">
  </picture>
</p>

---

## 许可证与致谢

[MIT 许可证](../../LICENSE)。

为 [Blood](https://github.com/anomalyco/blood) 语言生态而构建（Blood 采用 MIT 许可证，`anomalyco/blood`，编译器和包版本为 `v0.0.30`）。使用 Blood 官方的 `ui`、`ui.app`、`ui.desktop`、`zip` 和 `xml` 运行时包，以及用于测试验证的 `pdf` 包。
