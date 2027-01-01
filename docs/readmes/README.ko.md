<div align="center">

<img src="../../assets/icon/blood-office.png" width="120" height="120" alt="Blood Office 아이콘">

# Blood Office

[![CI](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml/badge.svg?branch=main)](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml)
[![릴리스](../assets/badges/release.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Windows](../assets/badges/windows.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Linux](../assets/badges/linux.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![macOS](../assets/badges/macos.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![다운로드 수](../assets/badges/downloads.svg)](https://github.com/saboorsarem/Blood-Office/releases)
[![스타](../assets/badges/stars.svg)](https://github.com/saboorsarem/Blood-Office/stargazers)
[![라이선스: MIT](../assets/badges/license.svg)](../../LICENSE)
[![Blood 0.0.30](../assets/badges/blood.svg)](https://github.com/anomalyco/blood)
[![프로젝트 사이트](../assets/badges/site.svg)](https://saboorsarem.com)
[![Featured on blood.so](../assets/badges/bloodso.svg)](https://blood.so/)

**[Blood](https://github.com/anomalyco/blood) 프로그래밍 언어로 작성된 네이티브 데스크톱 오피스 스위트 — Writer, Calc, Slides.**

</div>

## 언어 전환

<strong>English</strong> · <a href="README.es.md">Español</a> · <a href="README.pt.md">Português</a> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <strong>한국어</strong> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a> · <a href="README.prs.md">دری</a>

<p align="center">
  <a href="https://x.com/saborsarem"><img src="../assets/badges/x-follow-us.svg" alt="X에서 팔로우하기"></a>
</p>

Blood Office는 Blood 고유의 `ui` / `ui.app` / `ui.desktop` 패키지 위에서 세 개의 완전한 문서 스튜디오를 GPU 가속 창 하나 안에서 실행합니다(Windows에서는 Win32 + Direct3D 12 + DirectWrite). 문서 모델, 스프레드시트 수식 엔진, OpenXML 코덱, CSV/Markdown 지원, PDF 1.4 작성기는 모두 순수한 Blood 소스 파일입니다. Electron도 브라우저 엔진도 없고, 앱 안에 C#이나 Python 런타임도 없습니다.

> **언어 상태:** Blood는 프리알파 단계입니다. Blood Office는 `package.blood`와 `package.lock`에서 컴파일러와 패키지를 **`0.0.30`**로 고정합니다.


---

## 목차

- [스크린샷](#스크린샷)
- [스튜디오](#스튜디오)
- [다운로드 및 빠른 시작](#다운로드-및-빠른-시작)
- [명령줄 인터페이스](#명령줄-인터페이스)
- [소스에서 빌드하기](#소스에서-빌드하기)
- [테스트 및 검증](#테스트-및-검증)
- [아키텍처](#아키텍처)
- [지원 포맷](#지원-포맷)
- [문서](#문서)
- [범위 및 제한 사항](#범위-및-제한-사항)
- [기여하기](#기여하기)
- [Star History](#star-history)
- [라이선스 및 크레딧](#라이선스-및-크레딧)

---

## 스크린샷

아래 스크린샷은 Blood Office의 네이티브 Direct3D 12 + DirectWrite 파이프라인으로 렌더링된 것입니다(1440×900 창, 2× 배율):

| Writer | Calc |
|---|---|
| ![Blood Office Writer](../screenshots/writer.png) | ![Blood Office Calc](../screenshots/calc.png) |

| Slides | Present 모드 |
|---|---|
| ![Blood Office Slides](../screenshots/slides.png) | ![Blood Office Present 모드](../screenshots/present.png) |

---

## 스튜디오

### Writer — `src/model.blood`, `src/docx.blood`, `src/pdfout.blood`

- 단락 스타일(Normal, Title, Subtitle, Heading 1–3, Quote, Code), 정렬(왼쪽, 가운데, 오른쪽, 양쪽 맞춤), 굵게, 기울임꼴, 밑줄, 글꼴 크기, 글자 색, 글머리 기호 및 번호 매기기 목록.
- 페이지에서 바로 편집하기, 문서 개요 탐색기, 찾기 및 바꾸기, 단어/문자/단락/페이지 수 실시간 통계.
- 편집 가능한 행과 열을 갖춘 표, 헤더 행 토글, 셀별 굵게와 정렬, 셀 선택을 지원합니다. 표는 실제 Word 표로 내보내지고, PDF에서는 그리드로 렌더링되며, Markdown 파이프 테이블을 통해 왕복됩니다.
- 명명된 스타일, 번호 매기기 정의, run 속성, 문서 속성을 갖춘 **`.docx`(WordprocessingML)** 읽기/쓰기를 지원합니다. 그 외에 **Markdown**, 일반 텍스트, 네이티브 **`.bdoc`**, 여러 페이지 **PDF 1.4** 내보내기(Helvetica/Courier Type1 글꼴, WinAnsi 인코딩, xref 테이블, 페이지 번호)도 지원합니다.

### Calc — `src/calc_model.blood`, `src/formula.blood`, `src/xlsx.blood`, `src/csvcodec.blood`

- 시트 탭(추가, 이름 바꾸기, 제거, 전환)이 있는 다중 시트 통합 문서, 행 삽입/삭제, 숫자 인식 정렬, 자동 합계(AutoSum), 굵게, 채우기, 정렬, 5가지 숫자 서식.
- 실시간 결과를 보여 주는 수식 입력줄, 방향키 탐색, 클릭 선택을 지원하며, 재귀 하강 방식의 수식 엔진이 참조(`A1`, `$B$2`), 범위, 산술 연산, `%`, 비교 연산, `&` 문자열 연결과 30개 이상의 함수(`SUM`, `AVERAGE`, `IF`, `IFERROR`, `AND`, `OR`, `NOT`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `ROUND`, `MOD`, `POWER`, `SQRT`, `CONCAT`, `LEFT`, `RIGHT`, `MID`, `FIND`, `SEARCH`, `SUBSTITUTE`, `VALUE`, `ISNUMBER`, `ISTEXT` 등)를 다루고 `#DIV/0!`, `#NAME?`, `#REF!`, `#CYCLE!`, `#NUM!`, `#VALUE!` 오류를 처리합니다.
- 열별 조건부 서식 규칙(숫자보다 큼/작음/같음, 색상 선택기 포함)이 셀의 계산된 값을 기준으로 일치하는 셀을 강조 표시합니다. 규칙은 네이티브 `.bsheet` 형식에 저장됩니다.
- 공유 문자열, 캐시된 결과가 있는 수식 셀, 다중 시트 파트, 스타일 왕복(`numFmt`, 정렬, 굵게)을 갖춘 **`.xlsx`(SpreadsheetML)** 읽기/쓰기를 지원합니다. 그 외에 **CSV/TSV**(RFC 4180 따옴표 처리, 여러 줄 필드, BOM 처리)와 네이티브 **`.bsheet`**도 지원합니다.

### Slides — `src/slides_model.blood`, `src/pptx.blood`

- 6가지 레이아웃(Title Slide, Title + Content, Two Column, Section, Quote, Blank), 5가지 테마 프리셋, 발표자 노트, 삽입/복제/삭제/순서 변경이 가능한 슬라이드 레일, 16:9 캔버스에서의 인라인 편집.
- 키보드 탐색(`←` `→` `Enter` `PageUp` `PageDown` `Esc`)을 지원하는 전체 화면 **Present** 모드.
- 슬라이드 마스터, 레이아웃, 테마, 16:9 슬라이드 크기, DrawingML 텍스트 도형과 글머리 기호, 대비 인식 색상, 단색 배경을 갖춘 **`.pptx`(PresentationML)** 읽기/쓰기를 지원합니다. 그 외에 네이티브 **`.bslides`**도 지원합니다.

### 공유 셸 — `src/gui.blood`, `src/app_state.blood`, `src/app_files.blood`, `src/cli.blood`

- 세 문서를 모두 동시에 열어 둘 수 있으며, Writer / Calc / Slides를 전환해도 작업 내용이 사라지지 않습니다.
- 상단 표시줄의 실행 취소/다시 실행 버튼, 스튜디오별로 독립적인 실행 취소/다시 실행 기록, `ui.desktop`을 통한 네이티브 Win32 열기/저장 대화 상자, 바로 가기 키(`Ctrl+S`, `Ctrl+Shift+S`, `Ctrl+O`, `Ctrl+N`, `Ctrl+Z`, `Ctrl+Y`, `Esc`), 상태 표시줄, 모달 대화 상자, 시작 템플릿, CLI 일괄 변환.
- 네이티브 애플리케이션 아이콘(투명한 둥근 모서리 정사각형 Blood Office 로고)을 Windows 아이콘 리소스로 포함하여 실행 시 창, 작업 표시줄, Alt+Tab 전환기에 적용합니다.

---

## 다운로드 및 빠른 시작

### 사전 빌드된 Windows 패키지

1. [최신 릴리스](https://github.com/saboorsarem/Blood-Office/releases/latest)에서 **`blood-office-windows-x86_64.zip`**을 다운로드합니다.
2. 필요한 경우 같은 릴리스의 `SHA256SUMS.txt`로 검증할 수 있습니다:

   ```powershell
   certutil -hashfile blood-office-windows-x86_64.zip SHA256
   ```

3. 압축을 풀고 `blood-office.exe`를 실행합니다. 패키지에는 `README.md`, `LICENSE`, `CHANGELOG.md`, 샘플 문서가 포함되어 있습니다.

**요구 사항:** Direct3D 12를 갖춘 Windows 10/11 x86-64 — 하드웨어 GPU든 내장 WARP 소프트웨어 어댑터든 모두 작동합니다.

---

## 명령줄 인터페이스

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

| 스튜디오 | 변환 입력 | 변환 출력 |
|---|---|---|
| Writer | `.docx`, `.md`, `.markdown`, `.txt`, `.bdoc` | `.docx`, `.pdf`, `.md`, `.txt`, `.bdoc` |
| Calc | `.xlsx`, `.csv`, `.tsv`, `.bsheet` | `.xlsx`, `.csv`, `.tsv`, `.bsheet` |
| Slides | `.pptx`, `.bslides` | `.pptx`, `.bslides` |

종료 코드: `0` 성공, `1` 변환 또는 I/O 실패, `2` 잘못된 사용법. 예제와 워크플로는 [사용자 가이드](../USER_GUIDE.md)를 참고하세요.

---

## 소스에서 빌드하기

Blood의 패키지 관리자는 `anomalyco/blood`의 `v0.0.30` 태그에서 `ui`, `ui.app`, `ui.desktop`, `zip`, `xml`을 가져옵니다(`source: .Blood`, `package.lock`에 고정). `pdf`는 내보낸 PDF를 교차 검증하는 테스트 전용 의존성입니다.

### Windows — Visual Studio C++ Build Tools(표준 방식)

Clang 16+와 `lld-link.exe`가 `PATH`에 있는 **x64 Native Tools Command Prompt for VS 2022**를 엽니다:

```bat
blood pkg lock
blood check
blood lint src/
blood test --engine vm --all-reaching
blood build office.main -o blood-office.exe
blood-office.exe
```

### Windows — 독립형 LLVM + Windows SDK(Visual Studio CRT 없음)

머신에 Clang/LLVM과 Windows 10/11 SDK는 있지만 MSVC CRT 헤더나 가져오기 라이브러리가 없다면, `build-support/win/`의 자체 포함 부트스트랩과 `scripts/windows_toolchain.py`를 사용하세요:

```sh
python scripts/windows_toolchain.py setup     # build CRT import/startup libs into .blood-win/crt-libs
python scripts/windows_toolchain.py check     # blood check --all-errors
python scripts/windows_toolchain.py lint src/
python scripts/windows_toolchain.py test      # blood test --engine vm --all-reaching
python scripts/windows_toolchain.py build     # native office.main -> .blood-win/blood-office.exe (+ PE TLS fixup)
python scripts/windows_toolchain.py run -- --write-samples examples
```

이 부트스트랩은 CRT 헤더 심(MSVC 인라인 어셈블리 헤더 없이도 SDK 26100의 `wchar.h`가 AVX2 형식을 볼 수 있도록 Clang 자체의 `immintrin.h`로 전달되는 `intrin.h` 포함), `.CRT$XCA`…`.CRT$XCZ` 이니셜라이저를 실행하는 `mainCRTStartup`, 실제 페이지를 검사하는 `__chkstk`, TLS 앵커, ucrt 26100 `dllimport` 호출 지점을 위한 `wmemchr` 스텁, 시스템 DLL 내보내기에서 생성한 깔끔한 가져오기 라이브러리, 연결된 `.tls` 경계를 가리키도록 `_tls_used`를 설정하는 링크 후 PE 수정을 제공합니다. 이 스크립트는 또한 Clang의 리소스 포함 트리 안에 헤더 심을 설치하고, Blood가 외부 패키지 C 검사를 수행하기 전에 `-I`로 이를 앞단에 추가하는 작은 CRT 없는 런처(`scripts/cc_include_shim.c`)를 빌드합니다. `windows-latest`의 CI는 동일한 `python scripts/windows_toolchain.py build -o blood-office.exe` 경로를 사용합니다. PowerShell 래퍼는 `scripts/build-windows.ps1`과 `scripts/test-windows.ps1`로 제공됩니다. 기술적 근거는 [docs/ARCHITECTURE.md](../ARCHITECTURE.md#5-windows-native-bootstrap)를 참고하세요.

실행 파일의 아이콘과 런타임 창 아이콘 헬퍼는 패키지 자체의 일부입니다: `package.blood`는 `assets/icon/blood-office.res.lib`(`blood-office.rc` + `blood-office.ico`에서 컴파일)을 링크하고 `build-support/icon/window_icon.c`를 컴파일합니다. 로고를 변경한 후에는 `python scripts/build_icon_res.py --web`으로 ICO, 리소스 파일, 웹 브랜딩을 다시 생성하세요.

### macOS 및 Linux

표준 Blood 흐름(`blood pkg lock && blood test --engine vm --all-reaching && blood build office.main -o blood-office`)을 업스트림 `pkg/ui` 요구 사항과 함께 사용합니다:

- **macOS 15+ Apple Silicon:** Xcode Command Line Tools 16.3+.
- **Linux x86-64:** Clang 19+, Vulkan 드라이버, `wgpu-native` v29, Wayland, XCB, xkbcommon, FreeType, HarfBuzz, Fontconfig 개발 패키지.

`ui.desktop`을 통한 네이티브 파일 대화 상자는 Windows와 macOS에서 구현되어 있습니다. Linux에서는 업스트림 `ui.desktop`이 대화 상자에 `Unsupported`를 반환하므로, 그곳에서는 `--convert`와 `--write-samples`을 사용하세요.

---

## 테스트 및 검증

```sh
blood test --engine vm --all-reaching     # 30 unit, roundtrip, formula, codec, and state tests
blood lint src/                           # static lint (exit 0, no warnings)
python scripts/validate_samples.py <dir>  # independent parser validation of generated files
```

모든 푸시와 풀 리퀘스트에서 검증되는 항목([`.github/workflows/windows.yml`](../../.github/workflows/windows.yml)):

1. **정적 분석:** `blood pkg lock`, `blood check`, `blood lint src/`.
2. **Blood VM 테스트 스위트(30개 테스트):** 문서 모델, Markdown/CSV/JSON 왕복, 실행 취소/다시 실행 및 순수 GUI 상태 전환, 수식 우선순위/함수/순환 참조/오류 처리, `.docx`/`.xlsx`/`.pptx` 인코딩→디코딩 왕복. 내보낸 PDF 바이트는 Blood의 독립적인 `pdf` 패키지로 파싱됩니다.
3. **네이티브 Windows 빌드:** `windows-latest`에서 Blood의 실제 `ui` 스택을 통해 컴파일하고, 아이콘 리소스 포함 여부를 확인하며, CLI 스모크 테스트(`--version`, `--help`, `--write-samples`, 변환, 오류 종료 코드)를 수행합니다.
4. **독립적인 상호 운용성 검사:** `scripts/validate_samples.py`가 생성 및 변환된 `.docx`, `.xlsx`, `.pptx`, `.pdf`, `.csv`, `.md`, 네이티브 JSON 파일을 `python-docx`, `openpyxl`, `python-pptx`, `pypdf`로 열어 스타일, 번호 매기기, 수식, 캐시된 값, 숫자 서식, 슬라이드 지오메트리, 추출된 텍스트를 검증합니다.
5. **시각 및 창 검사:** 오프스크린 `--headless-render` 캡처(위의 스크린샷)와 창 생성, `PrintWindow` 캡처, 깔끔한 `WM_CLOSE` 종료를 다루는 Win32 수명 주기 테스트.

---

## 아키텍처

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

순수 로직, 코덱, 상태 전환은 호스트 `needs`를 선언하지 않으므로 Blood의 VM 엔진에서 실행됩니다. I/O는 셸(`gui.blood`, `app_files.blood`)과 CLI로 한정됩니다. 레이어 다이어그램, OOXML/PDF 파이프라인 세부 사항, Windows TLS 부트스트랩, 설계 절충안은 [docs/ARCHITECTURE.md](../ARCHITECTURE.md)를 읽어 보세요.

---

## 지원 포맷

| 포맷 | 스튜디오 | 가져오기 | 내보내기 | 비고 |
|---|---|---|---|---|
| `.docx` | Writer | 예 | 예 | 스타일, 번호 매기기, 정렬, run 속성, 핵심 속성, 표 |
| `.pdf` | Writer | — | 예 | PDF 1.4, A4, Helvetica/Courier Type1 글꼴, 텍스트 추출 가능, 표 그리드 |
| `.md`, `.txt` | Writer | 예 | 예 | 제목, 인용, 코드 펜스, 목록, 강조 표시, 파이프 테이블 |
| `.html`, `.htm` | Writer | 예 | — | 제목, 단락, 목록, 인용, 엔터티, 표가 Writer 콘텐츠가 됩니다 |
| `.bdoc` | Writer | 예 | 예 | 무손실 네이티브 JSON |
| `.xlsx` | Calc | 예 | 예 | 공유 문자열, 캐시된 값이 있는 수식, 스타일, 여러 시트 |
| `.csv`, `.tsv` | Calc | 예 | 예 | RFC 4180 따옴표 처리; 내보내기는 활성 시트의 계산된 값을 기록 |
| `.bsheet` | Calc | 예 | 예 | 무손실 네이티브 JSON |
| `.pptx` | Slides | 예 | 예 | 마스터, 레이아웃, 테마, 16:9, DrawingML 텍스트 도형 |
| `.bslides` | Slides | 예 | 예 | 무손실 네이티브 JSON |

구형 바이너리 포맷(`.doc`, `.xls`, `.ppt`)과 암호화된 아카이브는 지원하지 않습니다. 기능별 전체 매트릭스는 [docs/COMPATIBILITY.md](../COMPATIBILITY.md)에 있습니다.

---

## 문서

| 문서 | 내용 |
|---|---|
| [사용자 가이드](../USER_GUIDE.md) | 스튜디오 둘러보기, 수식 참조, 바로 가기 키, CLI 예제, 문제 해결 |
| [아키텍처](../ARCHITECTURE.md) | 레이어, 모듈 맵, OOXML/PDF 파이프라인, Windows 부트스트랩, 확장 지점 |
| [호환성 매트릭스](../COMPATIBILITY.md) | 모든 포맷과 기능의 가져오기/내보내기/보존 상태 |
| [기여 가이드](../../CONTRIBUTING.md) | 개발 환경 설정, 코딩 규칙, 품질 게이트, 릴리스 프로세스 |
| [변경 로그](../../CHANGELOG.md) | Keep a Changelog 형식의 릴리스 기록 |
| [보안 정책](../../SECURITY.md) | 지원 버전 및 비공개 취약점 보고 |
| [지원](../../SUPPORT.md) | 질문과 문제 보고처 |
| [행동 강령](../../CODE_OF_CONDUCT.md) | 커뮤니티 기대 사항(Contributor Covenant 2.1) |

---

## 범위 및 제한 사항

Blood Office는 상당한 규모의 네이티브 애플리케이션이지 기능이 모두 갖춰진 Microsoft Office 복제품은 아닙니다. 현재 모델과 코덱이 의도적으로 설정한 경계는 다음과 같습니다:

- **Writer:** 서식은 단락 단위로 저장됩니다(스타일 하나, 굵게/기울임꼴/밑줄 플래그, 크기, 색). 표는 셀마다 굵게/정렬 플래그를 하나씩 저장합니다. 플로팅 이미지, 머리글/바닥글, 각주, 변경 내용 추적, 포함된 글꼴은 왕복되지 않으며, 외부 `.docx` 파일의 인라인 run은 가져올 때 평탄화됩니다.
- **Calc:** 수식은 셀 단위로 필요할 때 평가되며 순환 참조 깊이 제한이 있습니다. 조건부 서식 규칙은 네이티브 `.bsheet` 형식에는 저장되지만 `.xlsx` 내보내기에는 아직 저장되지 않습니다. 시트 간 참조, 정의된 이름, 피벗 테이블, 차트, 매크로는 구현되지 않았습니다. 열 너비는 화면에서 고정입니다.
- **Slides:** 슬라이드는 텍스트 자리 표시자, 발표자 노트, 배경, 강조색을 중심으로 구성됩니다. 자유 형식 도형, 포함된 미디어, 애니메이션은 범위 밖이며, 발표자 노트는 `.pptx`에 기록되지 않습니다.
- **플랫폼:** Blood 자체가 프리알파이고 Windows용 `ui`는 업스트림에서도 실험적입니다(D3D12 + DirectWrite).

---

## 기여하기

이슈와 풀 리퀘스트를 환영합니다. [CONTRIBUTING.md](../../CONTRIBUTING.md)부터 시작하고, 버그 보고와 기능 요청에는 이슈 폼을 사용하며, 풀 리퀘스트를 열기 전에 거기에 나열된 품질 게이트를 실행하세요. 보안 문제는 [SECURITY.md](../../SECURITY.md)를 따라야 합니다.

## Star History

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="../assets/star-history-dark.png">
    <source media="(prefers-color-scheme: light)" srcset="../assets/star-history-light.png">
    <img src="../assets/star-history-dark.png" width="1200" alt="Blood Office GitHub star history">
  </picture>
</p>

---

## 라이선스 및 크레딧

[MIT 라이선스](../../LICENSE).

[Blood](https://github.com/anomalyco/blood) 언어 생태계를 위해 만들어졌습니다(Blood는 MIT 라이선스, `anomalyco/blood`, 컴파일러와 패키지 `v0.0.30`). Blood의 공식 `ui`, `ui.app`, `ui.desktop`, `zip`, `xml` 런타임 패키지와 테스트 검증용 `pdf` 패키지를 사용합니다.
