<div align="center">

<img src="../../assets/icon/blood-office.png" width="120" height="120" alt="Biểu tượng Blood Office">

# Blood Office

[![CI](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml/badge.svg?branch=main)](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml)
[![Phát hành](../assets/badges/release.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Windows](../assets/badges/windows.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Linux](../assets/badges/linux.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![macOS](../assets/badges/macos.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Lượt tải xuống](../assets/badges/downloads.svg)](https://github.com/saboorsarem/Blood-Office/releases)
[![sao](../assets/badges/stars.svg)](https://github.com/saboorsarem/Blood-Office/stargazers)
[![Giấy phép: MIT](../assets/badges/license.svg)](../../LICENSE)
[![Blood 0.0.30](../assets/badges/blood.svg)](https://github.com/anomalyco/blood)
[![Trang dự án](../assets/badges/site.svg)](https://saboorsarem.com)
[![Featured on blood.so](../assets/badges/bloodso.svg)](https://blood.so/)

**Một bộ ứng dụng văn phòng desktop native — Writer, Calc, và Slides — được viết bằng ngôn ngữ lập trình [Blood](https://github.com/anomalyco/blood).**

</div>

## Ngôn ngữ

<strong>English</strong> · <a href="README.es.md">Español</a> · <a href="README.pt.md">Português</a> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <strong>Tiếng Việt</strong> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a> · <a href="README.prs.md">دری</a>

<p align="center">
  <a href="https://x.com/saborsarem"><img src="../assets/badges/x-follow-us.svg" alt="Theo dõi chúng tôi trên X"></a>
</p>

Blood Office chạy ba studio tài liệu đầy đủ trong cùng một cửa sổ được gia tốc bằng GPU, trên các gói `ui` / `ui.app` / `ui.desktop` riêng của Blood (Win32 + Direct3D 12 + DirectWrite trên Windows). Mô hình tài liệu, engine công thức bảng tính, các bộ codec OpenXML, hỗ trợ CSV/Markdown và trình ghi PDF 1.4 đều là những tệp nguồn Blood thuần túy — không có Electron, không có engine trình duyệt, không có runtime C# hay Python trong ứng dụng.

> **Trạng thái ngôn ngữ:** Blood vẫn ở giai đoạn pre-alpha. Blood Office ghim trình biên dịch và các gói ở **`0.0.30`** trong `package.blood` và `package.lock`.


---

## Mục lục

- [Ảnh chụp màn hình](#ảnh-chụp-màn-hình)
- [Các studio](#các-studio)
- [Tải xuống và bắt đầu nhanh](#tải-xuống-và-bắt-đầu-nhanh)
- [Giao diện dòng lệnh](#giao-diện-dòng-lệnh)
- [Xây dựng từ mã nguồn](#xây-dựng-từ-mã-nguồn)
- [Kiểm thử và xác minh](#kiểm-thử-và-xác-minh)
- [Kiến trúc](#kiến-trúc)
- [Hỗ trợ định dạng](#hỗ-trợ-định-dạng)
- [Tài liệu](#tài-liệu)
- [Phạm vi và giới hạn](#phạm-vi-và-giới-hạn)
- [Đóng góp](#đóng-góp)
- [Star History](#star-history)
- [Giấy phép và ghi nhận](#giấy-phép-và-ghi-nhận)

---

## Ảnh chụp màn hình

Được kết xuất bởi pipeline native Direct3D 12 + DirectWrite của Blood Office (cửa sổ 1440×900, tỉ lệ 2×):

| Writer | Calc |
|---|---|
| ![Blood Office Writer](../screenshots/writer.png) | ![Blood Office Calc](../screenshots/calc.png) |

| Slides | Chế độ Present |
|---|---|
| ![Blood Office Slides](../screenshots/slides.png) | ![Blood Office Present mode](../screenshots/present.png) |

---

## Các studio

### Writer — `src/model.blood`, `src/docx.blood`, `src/pdfout.blood`

- Kiểu đoạn văn (Bình thường, Tiêu đề, Phụ đề, Tiêu đề 1–3, Trích dẫn, Mã), căn lề (trái, giữa, phải, đều hai bên), in đậm, in nghiêng, gạch chân, cỡ chữ, màu chữ, cùng danh sách có dấu đầu dòng và đánh số.
- Chỉnh sửa trực tiếp trên trang, bộ điều hướng dàn ý tài liệu, tìm và thay thế, cùng số liệu trực tiếp về từ/ký tự/đoạn/trang.
- Bảng với hàng và cột có thể chỉnh sửa, công tắc bật/tắt hàng tiêu đề, in đậm và căn lề từng ô, cùng việc chọn ô; chúng được xuất dưới dạng bảng Word thật, kết xuất dưới dạng lưới trong PDF và round-trip qua các bảng pipe Markdown.
- Đọc và ghi **`.docx` (WordprocessingML)** với kiểu có tên, định nghĩa đánh số, thuộc tính run và thuộc tính tài liệu; cả **Markdown**, văn bản thuần, **`.bdoc`** gốc, và xuất **PDF 1.4** nhiều trang (phông Type1 Helvetica/Courier, mã hóa WinAnsi, bảng xref, số trang).

### Calc — `src/calc_model.blood`, `src/formula.blood`, `src/xlsx.blood`, `src/csvcodec.blood`

- Sổ làm việc nhiều trang tính với thẻ trang tính (thêm, đổi tên, xóa, chuyển), chèn/xóa hàng, sắp xếp nhận biết số, AutoSum, in đậm, tô nền, căn lề và năm định dạng số.
- Thanh công thức với kết quả trực tiếp, điều hướng bằng phím mũi tên, chọn bằng cách nhấp chuột, và engine công thức recursive-descent bao gồm tham chiếu (`A1`, `$B$2`), vùng, số học, `%`, phép so sánh, nối chuỗi với `&`, cùng hơn 30 hàm (`SUM`, `AVERAGE`, `IF`, `IFERROR`, `AND`, `OR`, `NOT`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `ROUND`, `MOD`, `POWER`, `SQRT`, `CONCAT`, `LEFT`, `RIGHT`, `MID`, `FIND`, `SEARCH`, `SUBSTITUTE`, `VALUE`, `ISNUMBER`, `ISTEXT`, …) với xử lý lỗi `#DIV/0!`, `#NAME?`, `#REF!`, `#CYCLE!`, `#NUM!` và `#VALUE!`.
- Quy tắc định dạng có điều kiện theo từng cột (trên / dưới / bằng một số, với bộ chọn màu) làm nổi bật các ô khớp dựa trên giá trị đã tính của chúng; quy tắc được lưu giữ trong định dạng `.bsheet` gốc.
- Đọc và ghi **`.xlsx` (SpreadsheetML)** với chuỗi dùng chung, ô công thức kèm kết quả đệm, các phần nhiều trang tính và roundtrip kiểu (`numFmt`, căn lề, in đậm); cả **CSV/TSV** (trích dẫn RFC 4180, trường nhiều dòng, xử lý BOM) và **`.bsheet`** gốc.

### Slides — `src/slides_model.blood`, `src/pptx.blood`

- Sáu bố cục (Trang tiêu đề, Tiêu đề + Nội dung, Hai cột, Phần, Trích dẫn, Trống), năm chủ đề dựng sẵn, ghi chú thuyết trình, thanh trượt slide với chèn/nhân đôi/xóa/sắp xếp lại, cùng chỉnh sửa trực tiếp trên khung 16:9.
- Chế độ **Present** toàn màn hình với điều hướng bàn phím (`←` `→` `Enter` `PageUp` `PageDown` `Esc`).
- Đọc và ghi **`.pptx` (PresentationML)** với slide master, bố cục, chủ đề, kích thước slide 16:9, hình khối chữ DrawingML và dấu đầu dòng, màu sắc nhận biết độ tương phản và nền đặc; cả **`.bslides`** gốc.

### Vỏ dùng chung — `src/gui.blood`, `src/app_state.blood`, `src/app_files.blood`, `src/cli.blood`

- Cả ba tài liệu đều mở cùng lúc; chuyển giữa Writer / Calc / Slides không bao giờ làm mất công việc đã làm.
- Các nút Undo / Redo trên thanh trên cùng, lịch sử undo/redo riêng cho từng studio, hộp thoại Mở/Lưu Win32 native qua `ui.desktop`, phím tắt (`Ctrl+S`, `Ctrl+Shift+S`, `Ctrl+O`, `Ctrl+N`, `Ctrl+Z`, `Ctrl+Y`, `Esc`), thanh trạng thái, hộp thoại modal, mẫu khởi đầu và chuyển đổi hàng loạt qua CLI.
- Biểu tượng ứng dụng native (logo Blood Office hình vuông bo góc trong suốt) được nhúng làm tài nguyên biểu tượng Windows và áp dụng khi chạy cho cửa sổ, thanh tác vụ và bộ chuyển Alt+Tab.

---

## Tải xuống và bắt đầu nhanh

### Bản dựng Windows dựng sẵn

1. Tải xuống **`blood-office-windows-x86_64.zip`** từ [bản phát hành mới nhất](https://github.com/saboorsarem/Blood-Office/releases/latest).
2. Tuỳ ý, hãy xác minh tệp với `SHA256SUMS.txt` từ cùng bản phát hành:

   ```powershell
   certutil -hashfile blood-office-windows-x86_64.zip SHA256
   ```

3. Giải nén tệp lưu trữ và chạy `blood-office.exe`. Gói này kèm theo `README.md`, `LICENSE`, `CHANGELOG.md` và các tài liệu mẫu.

**Yêu cầu:** Windows 10/11 x86-64 với Direct3D 12 — GPU phần cứng hay bộ điều hợp phần mềm WARP tích hợp sẵn đều hoạt động.

---

## Giao diện dòng lệnh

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

| Studio | Đầu vào chuyển đổi | Đầu ra chuyển đổi |
|---|---|---|
| Writer | `.docx`, `.md`, `.markdown`, `.txt`, `.bdoc` | `.docx`, `.pdf`, `.md`, `.txt`, `.bdoc` |
| Calc | `.xlsx`, `.csv`, `.tsv`, `.bsheet` | `.xlsx`, `.csv`, `.tsv`, `.bsheet` |
| Slides | `.pptx`, `.bslides` | `.pptx`, `.bslides` |

Mã thoát: `0` thành công, `1` lỗi chuyển đổi hay I/O, `2` cách dùng không hợp lệ. Xem [Hướng dẫn sử dụng](../USER_GUIDE.md) để biết ví dụ và quy trình làm việc.

---

## Xây dựng từ mã nguồn

Trình quản lý gói của Blood tải `ui`, `ui.app`, `ui.desktop`, `zip` và `xml` từ `anomalyco/blood` tại tag `v0.0.30` (`source: .Blood`, được khoá trong `package.lock`). `pdf` là phần phụ thuộc chỉ dùng cho kiểm thử, được dùng để đối chiếu chéo các PDF đã xuất.

### Windows — Visual Studio C++ Build Tools (quy trình chuẩn)

Mở **x64 Native Tools Command Prompt cho VS 2022** với Clang 16+ và `lld-link.exe` trên `PATH`:

```bat
blood pkg lock
blood check
blood lint src/
blood test --engine vm --all-reaching
blood build office.main -o blood-office.exe
blood-office.exe
```

### Windows — LLVM độc lập + Windows SDK (không có CRT của Visual Studio)

Nếu máy của bạn có Clang/LLVM và Windows 10/11 SDK nhưng không có tiêu đề CRT MSVC hay thư viện nhập, hãy dùng bootstrap tự chứa trong `build-support/win/` và `scripts/windows_toolchain.py`:

```sh
python scripts/windows_toolchain.py setup     # build CRT import/startup libs into .blood-win/crt-libs
python scripts/windows_toolchain.py check     # blood check --all-errors
python scripts/windows_toolchain.py lint src/
python scripts/windows_toolchain.py test      # blood test --engine vm --all-reaching
python scripts/windows_toolchain.py build     # native office.main -> .blood-win/blood-office.exe (+ PE TLS fixup)
python scripts/windows_toolchain.py run -- --write-samples examples
```

Bootstrap cung cấp các shim tiêu đề CRT (trong đó có `intrin.h` chuyển tiếp đến `immintrin.h` của chính Clang để `wchar.h` của SDK 26100 nhìn thấy các kiểu AVX2 mà không cần các tiêu đề inline-asm của MSVC), một `mainCRTStartup` chạy các bộ khởi tạo `.CRT$XCA`…`.CRT$XCZ`, một `__chkstk` dò trang thật, các điểm neo TLS, stub `wmemchr` cho các điểm gọi `dllimport` của ucrt 26100, các thư viện nhập sạch được tạo từ bản xuất của DLL hệ thống, và bản sửa PE sau liên kết trỏ `_tls_used` về biên của `.tls` đã liên kết. Tập lệnh cũng cài các shim tiêu đề bên trong cây include tài nguyên của Clang và dựng một trình khởi chạy nhỏ không dùng CRT (`scripts/cc_include_shim.c`) nối chúng vào trước qua `-I` trước khi Blood quét C của các gói bên ngoài. CI trên `windows-latest` dùng chính đường `python scripts/windows_toolchain.py build -o blood-office.exe` này. Các bộ bao PowerShell có sẵn dưới dạng `scripts/build-windows.ps1` và `scripts/test-windows.ps1`. Xem [docs/ARCHITECTURE.md](../ARCHITECTURE.md#5-windows-native-bootstrap) để hiểu lý do kỹ thuật.

Biểu tượng của tệp thực thi và trình hỗ trợ biểu tượng cửa sổ khi chạy là một phần của chính gói: `package.blood` liên kết `assets/icon/blood-office.res.lib` (được biên dịch từ `blood-office.rc` + `blood-office.ico`) và biên dịch `build-support/icon/window_icon.c`. Sau khi thay đổi logo, hãy tạo lại ICO, tệp tài nguyên và bộ nhận diện web bằng `python scripts/build_icon_res.py --web`.

### macOS và Linux

Dùng quy trình Blood tiêu chuẩn (`blood pkg lock && blood test --engine vm --all-reaching && blood build office.main -o blood-office`) với các yêu cầu `pkg/ui` thượng nguồn:

- **macOS 15+ Apple Silicon:** Xcode Command Line Tools 16.3+.
- **Linux x86-64:** Clang 19+, trình điều khiển Vulkan, `wgpu-native` v29, và các gói phát triển cho Wayland, XCB, xkbcommon, FreeType, HarfBuzz và Fontconfig.

Hộp thoại tệp native qua `ui.desktop` được hiện thực trên Windows và macOS. Trên Linux, `ui.desktop` thượng nguồn trả về `Unsupported` cho hộp thoại, nên hãy dùng `--convert` và `--write-samples` tại đó.

---

## Kiểm thử và xác minh

```sh
blood test --engine vm --all-reaching     # 30 unit, roundtrip, formula, codec, and state tests
blood lint src/                           # static lint (exit 0, no warnings)
python scripts/validate_samples.py <dir>  # independent parser validation of generated files
```

Những gì được xác minh trên mỗi lần push và pull request ([`.github/workflows/windows.yml`](../../.github/workflows/windows.yml)):

1. **Phân tích tĩnh:** `blood pkg lock`, `blood check` và `blood lint src/`.
2. **Bộ kiểm thử VM của Blood (30 bài kiểm thử):** mô hình tài liệu, roundtrip Markdown/CSV/JSON, undo/redo và các chuyển đổi trạng thái GUI thuần túy, độ ưu tiên/hàm/vòng lặp/xử lý lỗi của công thức, cùng roundtrip mã hóa→giải mã `.docx`/`.xlsx`/`.pptx`. Các byte PDF đã xuất được phân tích bằng gói `pdf` độc lập của Blood.
3. **Bản dựng Windows native:** được biên dịch trên `windows-latest` qua đúng ngăn xếp `ui` của Blood, được kiểm tra có tài nguyên biểu tượng nhúng, và được thử qua bài kiểm tra khói của CLI (`--version`, `--help`, `--write-samples`, các phép chuyển đổi và mã thoát lỗi).
4. **Các kiểm tra tương tác độc lập:** `scripts/validate_samples.py` mở các tệp `.docx`, `.xlsx`, `.pptx`, `.pdf`, `.csv`, `.md` và JSON gốc đã tạo và đã chuyển đổi bằng `python-docx`, `openpyxl`, `python-pptx` và `pypdf`, xác nhận kiểu, đánh số, công thức, giá trị đệm, định dạng số, hình học slide và văn bản được trích xuất.
5. **Các kiểm tra trực quan và cửa sổ:** các bản chụp ngoài màn hình bằng `--headless-render` (những ảnh chụp ở trên) và bài kiểm thử vòng đời Win32 bao gồm tạo cửa sổ, chụp `PrintWindow` và thoát sạch bằng `WM_CLOSE`.

---

## Kiến trúc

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

Logic thuần túy, codec và các chuyển đổi trạng thái không khai báo `needs` của host nào, nên chúng chạy trên engine VM của Blood; I/O bị giới hạn trong shell (`gui.blood`, `app_files.blood`) và CLI. Đọc [docs/ARCHITECTURE.md](../ARCHITECTURE.md) để xem sơ đồ các lớp, chi tiết pipeline OOXML/PDF, bootstrap TLS của Windows và các đánh đổi thiết kế.

---

## Hỗ trợ định dạng

| Định dạng | Studio | Nhập | Xuất | Ghi chú |
|---|---|---|---|---|
| `.docx` | Writer | Có | Có | Kiểu, đánh số, căn lề, thuộc tính run, thuộc tính cốt lõi, bảng |
| `.pdf` | Writer | — | Có | PDF 1.4, A4, phông Type1 Helvetica/Courier, văn bản có thể trích xuất, lưới bảng |
| `.md`, `.txt` | Writer | Có | Có | Tiêu đề, trích dẫn, khối mã, danh sách, dấu nhấn mạnh, bảng pipe |
| `.html`, `.htm` | Writer | Có | — | Tiêu đề, đoạn văn, danh sách, trích dẫn, thực thể và bảng trở thành nội dung Writer |
| `.bdoc` | Writer | Có | Có | JSON gốc không mất dữ liệu |
| `.xlsx` | Calc | Có | Có | Chuỗi dùng chung, công thức kèm giá trị đệm, kiểu, nhiều trang tính |
| `.csv`, `.tsv` | Calc | Có | Có | Trích dẫn RFC 4180; xuất ghi các giá trị đã tính của trang tính đang hoạt động |
| `.bsheet` | Calc | Có | Có | JSON gốc không mất dữ liệu |
| `.pptx` | Slides | Có | Có | Master, bố cục, chủ đề, 16:9, hình khối chữ DrawingML |
| `.bslides` | Slides | Có | Có | JSON gốc không mất dữ liệu |

Các định dạng nhị phân cũ (`.doc`, `.xls`, `.ppt`) và kho lưu trữ được mã hóa không được hỗ trợ. Ma trận đầy đủ theo từng tính năng nằm trong [docs/COMPATIBILITY.md](../COMPATIBILITY.md).

---

## Tài liệu

| Tài liệu | Nội dung |
|---|---|
| [Hướng dẫn sử dụng](../USER_GUIDE.md) | Tham quan các studio, tài liệu tham khảo công thức, phím tắt, ví dụ CLI, khắc phục sự cố |
| [Kiến trúc](../ARCHITECTURE.md) | Các lớp, sơ đồ mô-đun, pipeline OOXML/PDF, bootstrap Windows, điểm mở rộng |
| [Ma trận tương thích](../COMPATIBILITY.md) | Trạng thái nhập/xuất/bảo toàn cho từng định dạng và tính năng |
| [Đóng góp](../../CONTRIBUTING.md) | Thiết lập phát triển, quy ước viết mã, cổng chất lượng, quy trình phát hành |
| [Nhật ký thay đổi](../../CHANGELOG.md) | Lịch sử phát hành theo định dạng Keep a Changelog |
| [Chính sách bảo mật](../../SECURITY.md) | Các phiên bản được hỗ trợ và báo cáo lỗ hổng một cách riêng tư |
| [Hỗ trợ](../../SUPPORT.md) | Nơi đặt câu hỏi và báo cáo sự cố |
| [Quy tắc ứng xử](../../CODE_OF_CONDUCT.md) | Kỳ vọng của cộng đồng (Contributor Covenant 2.1) |

---

## Phạm vi và giới hạn

Blood Office là một ứng dụng native đồ sộ, không phải bản sao Microsoft Office đầy đủ tính năng. Các ranh giới có chủ ý của mô hình và codec hiện tại:

- **Writer:** định dạng được lưu theo từng đoạn (một kiểu, cờ in đậm/in nghiêng/gạch chân, cỡ và màu); bảng lưu một cờ in đậm/căn lề cho từng ô. Ảnh nổi, đầu/trang chân trang, chú thích cuối trang, thay đổi được theo dõi và phông nhúng không được round-trip; các run nội tuyến từ tệp `.docx` bên ngoài bị làm phẳng khi nhập.
- **Calc:** công thức được tính theo từng ô theo yêu cầu với cơ chế chặn độ sâu vòng lặp; quy tắc định dạng có điều kiện được lưu giữ trong định dạng `.bsheet` gốc, chưa có trong bản xuất `.xlsx`. Tham chiếu chéo trang tính, tên đã định nghĩa, bảng pivot, biểu đồ và macro chưa được hiện thực. Chiều rộng cột cố định trên màn hình.
- **Slides:** slide được cấu trúc xung quanh chỗ giữ chỗ văn bản, ghi chú thuyết trình, nền và điểm nhấn; hình khối tự do, phương tiện nhúng và hoạt ảnh nằm ngoài phạm vi, và ghi chú thuyết trình không được ghi vào `.pptx`.
- **Nền tảng:** bản thân Blood vẫn đang ở giai đoạn pre-alpha, và `ui` trên Windows vẫn thử nghiệm ở thượng nguồn (D3D12 + DirectWrite).

---

## Đóng góp

Issue và pull request đều được hoan nghênh. Hãy bắt đầu với [CONTRIBUTING.md](../../CONTRIBUTING.md), dùng các biểu mẫu issue cho báo cáo lỗi và yêu cầu tính năng, và chạy các cổng chất lượng được liệt kê ở đó trước khi mở pull request. Vấn đề bảo mật cần tuân theo [SECURITY.md](../../SECURITY.md).

## Star History

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="../assets/star-history-dark.png">
    <source media="(prefers-color-scheme: light)" srcset="../assets/star-history-light.png">
    <img src="../assets/star-history-dark.png" width="1200" alt="Blood Office GitHub star history">
  </picture>
</p>

---

## Giấy phép và ghi nhận

[Giấy phép MIT](../../LICENSE).

Được xây dựng cho hệ sinh thái ngôn ngữ [Blood](https://github.com/anomalyco/blood) (Blood theo giấy phép MIT, `anomalyco/blood`, trình biên dịch và các gói `v0.0.30`). Sử dụng các gói runtime chính thức của Blood gồm `ui`, `ui.app`, `ui.desktop`, `zip` và `xml`, cùng gói `pdf` để xác minh kiểm thử.
