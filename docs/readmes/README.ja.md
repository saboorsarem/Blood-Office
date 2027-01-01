<div align="center">

<img src="../../assets/icon/blood-office.png" width="120" height="120" alt="Blood Office アイコン">

# Blood Office

[![CI](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml/badge.svg?branch=main)](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml)
[![リリース](../assets/badges/release.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Windows](../assets/badges/windows.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Linux](../assets/badges/linux.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![macOS](../assets/badges/macos.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![ダウンロード数](../assets/badges/downloads.svg)](https://github.com/saboorsarem/Blood-Office/releases)
[![スター](../assets/badges/stars.svg)](https://github.com/saboorsarem/Blood-Office/stargazers)
[![ライセンス: MIT](../assets/badges/license.svg)](../../LICENSE)
[![Blood 0.0.30](../assets/badges/blood.svg)](https://github.com/anomalyco/blood)
[![プロジェクトサイト](../assets/badges/site.svg)](https://saboorsarem.com)
[![Featured on blood.so](../assets/badges/bloodso.svg)](https://blood.so/)

**[Blood](https://github.com/anomalyco/blood) プログラミング言語で書かれたネイティブデスクトップオフィススイート —— Writer、Calc、Slides。**

</div>

## 言語切替

<strong>English</strong> · <a href="README.es.md">Español</a> · <a href="README.pt.md">Português</a> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <strong>日本語</strong> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a> · <a href="README.prs.md">دری</a>

<p align="center">
  <a href="https://x.com/saborsarem"><img src="../assets/badges/x-follow-us.svg" alt="Xでフォローする"></a>
</p>

Blood Office は、Blood 独自の `ui` / `ui.app` / `ui.desktop` パッケージの上で、3 つのフルドキュメントスタジオを GPU アクセラレーション対応の 1 つのウィンドウで実行します（Windows では Win32 + Direct3D 12 + DirectWrite）。ドキュメントモデル、表計算の数式エンジン、OpenXML コーデック、CSV/Markdown サポート、PDF 1.4 書き出し機能はすべて純粋な Blood ソースファイルです。Electron もブラウザエンジンも使わず、アプリ内に C# や Python のランタイムもありません。

> **言語ステータス:** Blood はプレアルファ段階です。Blood Office は `package.blood` と `package.lock` で、コンパイラとパッケージを **`0.0.30`** に固定しています。


---

## 目次

- [スクリーンショット](#スクリーンショット)
- [スタジオ](#スタジオ)
- [ダウンロードとクイックスタート](#ダウンロードとクイックスタート)
- [コマンドラインインターフェース](#コマンドラインインターフェース)
- [ソースからのビルド](#ソースからのビルド)
- [テストと検証](#テストと検証)
- [アーキテクチャ](#アーキテクチャ)
- [対応フォーマット](#対応フォーマット)
- [ドキュメント](#ドキュメント)
- [範囲と制限事項](#範囲と制限事項)
- [コントリビューション](#コントリビューション)
- [Star History](#star-history)
- [ライセンスとクレジット](#ライセンスとクレジット)

---

## スクリーンショット

以下のスクリーンショットは、Blood Office のネイティブな Direct3D 12 + DirectWrite パイプラインによるものです（1440×900 のウィンドウ、2× スケール）:

| Writer | Calc |
|---|---|
| ![Blood Office Writer](../screenshots/writer.png) | ![Blood Office Calc](../screenshots/calc.png) |

| Slides | Present モード |
|---|---|
| ![Blood Office Slides](../screenshots/slides.png) | ![Blood Office Present モード](../screenshots/present.png) |

---

## スタジオ

### Writer — `src/model.blood`, `src/docx.blood`, `src/pdfout.blood`

- 段落スタイル（Normal、Title、Subtitle、Heading 1–3、Quote、Code）、配置（左揃え、中央揃え、右揃え、両端揃え）、太字、斜体、下線、フォントサイズ、文字色、箇条書きと番号付きリスト。
- ページ上で直接編集できるインライン編集、ドキュメントアウトラインナビゲーター、検索と置換、単語数/文字数/段落数/ページ数のライブ統計。
- 行と列を編集できる表、ヘッダー行の切り替え、セルごとの太字と配置、セル選択に対応します。表は実際の Word 表として書き出され、PDF ではグリッドとして描画され、Markdown のパイプテーブルを通じてラウンドトリップします。
- 名前付きスタイル、番号付け定義、run プロパティ、ドキュメントプロパティを備えた **`.docx`（WordprocessingML）** の読み書きに対応。ほかに **Markdown**、プレーンテキスト、ネイティブの **`.bdoc`**、複数ページの **PDF 1.4** 書き出し（Helvetica/Courier の Type1 フォント、WinAnsi エンコーディング、xref テーブル、ページ番号）にも対応します。

### Calc — `src/calc_model.blood`, `src/formula.blood`, `src/xlsx.blood`, `src/csvcodec.blood`

- シートタブ（追加、名前変更、削除、切り替え）付きの複数シートワークブック、行の挿入/削除、数値を考慮した並べ替え、オートSUM、太字、塗りつぶし、配置、5 種類の表示形式。
- 計算結果をリアルタイムに表示する数式バー、矢印キーによる移動、クリック選択に対応し、再帰下降型の数式エンジンが参照（`A1`、`$B$2`）、範囲、算術演算、`%`、比較演算、`&` による文字列連結、さらに 30 以上の関数（`SUM`、`AVERAGE`、`IF`、`IFERROR`、`AND`、`OR`、`NOT`、`MIN`、`MAX`、`COUNT`、`COUNTA`、`ROUND`、`MOD`、`POWER`、`SQRT`、`CONCAT`、`LEFT`、`RIGHT`、`MID`、`FIND`、`SEARCH`、`SUBSTITUTE`、`VALUE`、`ISNUMBER`、`ISTEXT` など）をカバーし、`#DIV/0!`、`#NAME?`、`#REF!`、`#CYCLE!`、`#NUM!`、`#VALUE!` の各エラーを処理します。
- 列ごとの条件付き書式ルール（数値より上/より下/等しい、カラーピッカー付き）で、計算後の値に基づいて一致するセルを強調表示します。ルールはネイティブの `.bsheet` 形式に保存されます。
- 共有文字列、キャッシュされた結果を持つ数式セル、複数シートのパーツ、スタイルのラウンドトリップ（`numFmt`、配置、太字）を備えた **`.xlsx`（SpreadsheetML）** の読み書きに対応。ほかに **CSV/TSV**（RFC 4180 の引用符処理、複数行フィールド、BOM 処理）とネイティブの **`.bsheet`** にも対応します。

### Slides — `src/slides_model.blood`, `src/pptx.blood`

- 6 種類のレイアウト（Title Slide、Title + Content、Two Column、Section、Quote、Blank）、5 種類のテーマプリセット、スピーカーノート、挿入/複製/削除/並べ替えができるスライドレール、16:9 キャンバス上でのインライン編集。
- キーボード操作（`←` `→` `Enter` `PageUp` `PageDown` `Esc`）に対応したフルスクリーンの **Present** モード。
- スライドマスター、レイアウト、テーマ、16:9 のスライドサイズ、DrawingML のテキスト図形と箇条書き、コントラストを考慮した配色、単色の背景を備えた **`.pptx`（PresentationML）** の読み書きに対応。ほかにネイティブの **`.bslides`** にも対応します。

### 共通シェル — `src/gui.blood`, `src/app_state.blood`, `src/app_files.blood`, `src/cli.blood`

- 3 つのドキュメントをすべて同時に開いたままにでき、Writer / Calc / Slides を切り替えても作業内容は失われません。
- 上部バーの元に戻す/やり直しボタン、スタジオごとに独立した元に戻す/やり直し履歴、`ui.desktop` 経由のネイティブ Win32 開く/保存ダイアログ、ショートカット（`Ctrl+S`、`Ctrl+Shift+S`、`Ctrl+O`、`Ctrl+N`、`Ctrl+Z`、`Ctrl+Y`、`Esc`）、ステータスバー、モーダルダイアログ、スターターテンプレート、CLI による一括変換。
- ネイティブアプリケーションアイコン（透明な角の丸い正方形の Blood Office ロゴ）を Windows アイコンリソースとして埋め込み、実行時にウィンドウ、タスクバー、Alt+Tab 切り替えへ適用します。

---

## ダウンロードとクイックスタート

### ビルド済み Windows 版

1. [最新リリース](https://github.com/saboorsarem/Blood-Office/releases/latest)から **`blood-office-windows-x86_64.zip`** をダウンロードします。
2. 必要に応じて、同じリリースに含まれる `SHA256SUMS.txt` と照合して検証します:

   ```powershell
   certutil -hashfile blood-office-windows-x86_64.zip SHA256
   ```

3. アーカイブを展開して `blood-office.exe` を実行します。パッケージには `README.md`、`LICENSE`、`CHANGELOG.md`、サンプルドキュメントが同梱されています。

**必要要件:** Direct3D 12 対応の Windows 10/11 x86-64 —— ハードウェア GPU でも内蔵の WARP ソフトウェアアダプターでも動作します。

---

## コマンドラインインターフェース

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

| スタジオ | 変換入力 | 変換出力 |
|---|---|---|
| Writer | `.docx`, `.md`, `.markdown`, `.txt`, `.bdoc` | `.docx`, `.pdf`, `.md`, `.txt`, `.bdoc` |
| Calc | `.xlsx`, `.csv`, `.tsv`, `.bsheet` | `.xlsx`, `.csv`, `.tsv`, `.bsheet` |
| Slides | `.pptx`, `.bslides` | `.pptx`, `.bslides` |

終了コード: `0` は成功、`1` は変換または I/O の失敗、`2` は使用方法の誤りです。例やワークフローについては[ユーザーガイド](../USER_GUIDE.md)を参照してください。

---

## ソースからのビルド

Blood のパッケージマネージャーは、`anomalyco/blood` のタグ `v0.0.30` から `ui`、`ui.app`、`ui.desktop`、`zip`、`xml` を取得します（`source: .Blood`、`package.lock` にロック）。`pdf` は、書き出した PDF を相互検証するためのテスト専用の依存パッケージです。

### Windows — Visual Studio C++ Build Tools（標準フロー）

Clang 16+ と `lld-link.exe` が `PATH` 上にある **x64 Native Tools Command Prompt for VS 2022** を開きます:

```bat
blood pkg lock
blood check
blood lint src/
blood test --engine vm --all-reaching
blood build office.main -o blood-office.exe
blood-office.exe
```

### Windows — スタンドアロンの LLVM + Windows SDK（Visual Studio CRT なし）

お使いのマシンに Clang/LLVM と Windows 10/11 SDK はあるものの、MSVC CRT のヘッダーやインポートライブラリがない場合は、`build-support/win/` のセルフコンテインドなブートストラップと `scripts/windows_toolchain.py` を使用してください:

```sh
python scripts/windows_toolchain.py setup     # build CRT import/startup libs into .blood-win/crt-libs
python scripts/windows_toolchain.py check     # blood check --all-errors
python scripts/windows_toolchain.py lint src/
python scripts/windows_toolchain.py test      # blood test --engine vm --all-reaching
python scripts/windows_toolchain.py build     # native office.main -> .blood-win/blood-office.exe (+ PE TLS fixup)
python scripts/windows_toolchain.py run -- --write-samples examples
```

このブートストラップは、CRT ヘッダーシム（Clang 独自の `immintrin.h` へ転送する `intrin.h` を含み、MSVC のインラインアセンブリヘッダーがなくても SDK 26100 の `wchar.h` が AVX2 型を認識できるようにします）、`.CRT$XCA`…`.CRT$XCZ` の初期化子を実行する `mainCRTStartup`、実際にページをプローブする `__chkstk`、TLS アンカー、ucrt 26100 の `dllimport` 呼び出し箇所向けの `wmemchr` スタブ、システム DLL のエクスポートから生成したクリーンなインポートライブラリ、そして `_tls_used` をリンク済み `.tls` の境界へ向けるリンク後の PE 修正を提供します。このスクリプトはさらに、ヘッダーシムを Clang のリソース include ツリー内にインストールし、Blood が外部パッケージの C スキャンを行う前に `-I` でそれらを先頭に追加する小さな CRT フリーのランチャー（`scripts/cc_include_shim.c`）をビルドします。`windows-latest` の CI は、まったく同じ `python scripts/windows_toolchain.py build -o blood-office.exe` の経路を使用します。PowerShell ラッパーは `scripts/build-windows.ps1` と `scripts/test-windows.ps1` として利用できます。技術的な背景は [docs/ARCHITECTURE.md](../ARCHITECTURE.md#5-windows-native-bootstrap) を参照してください。

実行ファイルのアイコンと実行時のウィンドウアイコンヘルパーは、パッケージ自体の一部です: `package.blood` は `assets/icon/blood-office.res.lib`（`blood-office.rc` + `blood-office.ico` からコンパイル）をリンクし、`build-support/icon/window_icon.c` をコンパイルします。ロゴを変更した後は、`python scripts/build_icon_res.py --web` で ICO、リソースファイル、Web ブランディングを再生成してください。

### macOS と Linux

標準的な Blood のフロー（`blood pkg lock && blood test --engine vm --all-reaching && blood build office.main -o blood-office`）に、上流 `pkg/ui` の要件を併せて使用します:

- **macOS 15+ Apple Silicon:** Xcode Command Line Tools 16.3+。
- **Linux x86-64:** Clang 19+、Vulkan ドライバー、`wgpu-native` v29、および Wayland、XCB、xkbcommon、FreeType、HarfBuzz、Fontconfig の開発パッケージ。

`ui.desktop` によるネイティブのファイルダイアログは、Windows と macOS で実装されています。Linux では上流の `ui.desktop` がダイアログに対して `Unsupported` を返すため、そちらでは `--convert` と `--write-samples` を使用してください。

---

## テストと検証

```sh
blood test --engine vm --all-reaching     # 30 unit, roundtrip, formula, codec, and state tests
blood lint src/                           # static lint (exit 0, no warnings)
python scripts/validate_samples.py <dir>  # independent parser validation of generated files
```

プッシュおよびプルリクエストのたびに、以下を検証します（[`.github/workflows/windows.yml`](../../.github/workflows/windows.yml)）:

1. **静的解析:** `blood pkg lock`、`blood check`、`blood lint src/`。
2. **Blood VM テストスイート（30 テスト）:** ドキュメントモデル、Markdown/CSV/JSON のラウンドトリップ、元に戻す/やり直しと純粋な GUI 状態遷移、数式の優先順位/関数/循環参照/エラー処理、`.docx`/`.xlsx`/`.pptx` のエンコード→デコード ラウンドトリップ。書き出された PDF バイトは、Blood の独立した `pdf` パッケージで解析されます。
3. **ネイティブ Windows ビルド:** `windows-latest` 上で Blood の実際の `ui` スタックを通じてコンパイルし、アイコンリソースの埋め込みを確認したうえで、CLI スモークテスト（`--version`、`--help`、`--write-samples`、変換、エラー終了コード）を実行します。
4. **独立した相互運用性チェック:** `scripts/validate_samples.py` が、生成・変換された `.docx`、`.xlsx`、`.pptx`、`.pdf`、`.csv`、`.md`、ネイティブ JSON の各ファイルを `python-docx`、`openpyxl`、`python-pptx`、`pypdf` で開き、スタイル、番号付け、数式、キャッシュ値、表示形式、スライドのジオメトリ、抽出テキストを検証します。
5. **ビジュアルとウィンドウのチェック:** オフスクリーンの `--headless-render` キャプチャ（上のスクリーンショット）と、ウィンドウ作成、`PrintWindow` キャプチャ、クリーンな `WM_CLOSE` 終了をカバーする Win32 ライフサイクルテスト。

---

## アーキテクチャ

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

純粋なロジック、コーデック、状態遷移はホストの `needs` を宣言しないため、Blood の VM エンジンで実行されます。I/O はシェル（`gui.blood`、`app_files.blood`）と CLI に限定されます。レイヤー図、OOXML/PDF パイプラインの詳細、Windows TLS ブートストラップ、設計上のトレードオフについては、[docs/ARCHITECTURE.md](../ARCHITECTURE.md) を参照してください。

---

## 対応フォーマット

| フォーマット | スタジオ | インポート | エクスポート | 備考 |
|---|---|---|---|---|
| `.docx` | Writer | はい | はい | スタイル、番号付け、配置、run プロパティ、コア プロパティ、表 |
| `.pdf` | Writer | — | はい | PDF 1.4、A4、Helvetica/Courier Type1 フォント、テキスト抽出可能、表グリッド |
| `.md`, `.txt` | Writer | はい | はい | 見出し、引用、コードフェンス、リスト、強調マーカー、パイプテーブル |
| `.html`, `.htm` | Writer | はい | — | 見出し、段落、リスト、引用、エンティティ、表が Writer のコンテンツになります |
| `.bdoc` | Writer | はい | はい | 可逆なネイティブ JSON |
| `.xlsx` | Calc | はい | はい | 共有文字列、キャッシュ値付きの数式、スタイル、複数シート |
| `.csv`, `.tsv` | Calc | はい | はい | RFC 4180 の引用符処理。エクスポートはアクティブシートの計算後の値を書き出します |
| `.bsheet` | Calc | はい | はい | 可逆なネイティブ JSON |
| `.pptx` | Slides | はい | はい | マスター、レイアウト、テーマ、16:9、DrawingML テキスト図形 |
| `.bslides` | Slides | はい | はい | 可逆なネイティブ JSON |

旧式のバイナリ形式（`.doc`、`.xls`、`.ppt`）と暗号化されたアーカイブはサポートしていません。機能ごとの完全な対応表は [docs/COMPATIBILITY.md](../COMPATIBILITY.md) にあります。

---

## ドキュメント

| ドキュメント | 内容 |
|---|---|
| [ユーザーガイド](../USER_GUIDE.md) | スタジオツアー、数式リファレンス、ショートカット、CLI の例、トラブルシューティング |
| [アーキテクチャ](../ARCHITECTURE.md) | レイヤー、モジュールマップ、OOXML/PDF パイプライン、Windows ブートストラップ、拡張ポイント |
| [互換性マトリクス](../COMPATIBILITY.md) | すべての形式と機能のインポート/エクスポート/保持状況 |
| [コントリビューションガイド](../../CONTRIBUTING.md) | 開発環境のセットアップ、コーディング規約、品質ゲート、リリースプロセス |
| [変更履歴](../../CHANGELOG.md) | Keep a Changelog 形式のリリース履歴 |
| [セキュリティポリシー](../../SECURITY.md) | サポート対象バージョンと非公開の脆弱性報告 |
| [サポート](../../SUPPORT.md) | 質問や問題の報告先 |
| [行動規範](../../CODE_OF_CONDUCT.md) | コミュニティの期待（Contributor Covenant 2.1） |

---

## 範囲と制限事項

Blood Office は本格的なネイティブアプリケーションであり、機能面で完全な Microsoft Office のクローンではありません。現在のモデルとコーデックが意図的に設けている境界は以下のとおりです:

- **Writer:** 書式設定は段落ごとに保存されます（スタイル 1 つ、太字/斜体/下線フラグ、サイズ、色）。表ではセルごとに太字/配置フラグが 1 つ保存されます。フローティング画像、ヘッダー/フッター、脚注、変更履歴、埋め込みフォントはラウンドトリップされず、外部 `.docx` ファイルのインライン run はインポート時にフラット化されます。
- **Calc:** 数式はセルごとに必要に応じて評価され、循環参照の深さガードが付いています。条件付き書式ルールはネイティブの `.bsheet` 形式には保存されますが、`.xlsx` の書き出しにはまだ保存されません。シート間参照、定義名、ピボットテーブル、チャート、マクロは未実装です。列幅は画面上で固定です。
- **Slides:** スライドはテキストプレースホルダー、スピーカーノート、背景、アクセントを中心に構成されます。自由形式の図形、埋め込みメディア、アニメーションは対象外で、スピーカーノートは `.pptx` には書き込まれません。
- **プラットフォーム:** Blood 自体がプレアルファであり、Windows 上の `ui` は上流でも実験的です（D3D12 + DirectWrite）。

---

## コントリビューション

Issue やプルリクエストを歓迎します。まず [CONTRIBUTING.md](../../CONTRIBUTING.md) に目を通し、バグ報告や機能リクエストには issue フォームを使用し、プルリクエストを作成する前にそこに記載された品質ゲートを実行してください。セキュリティ上の問題は [SECURITY.md](../../SECURITY.md) に従ってください。

## Star History

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="../assets/star-history-dark.png">
    <source media="(prefers-color-scheme: light)" srcset="../assets/star-history-light.png">
    <img src="../assets/star-history-dark.png" width="1200" alt="Blood Office GitHub star history">
  </picture>
</p>

---

## ライセンスとクレジット

[MIT ライセンス](../../LICENSE)。

[Blood](https://github.com/anomalyco/blood) 言語エコシステム向けに構築されています（Blood は MIT ライセンス、`anomalyco/blood`、コンパイラとパッケージは `v0.0.30`）。Blood の公式 `ui`、`ui.app`、`ui.desktop`、`zip`、`xml` ランタイムパッケージと、テスト検証のための `pdf` パッケージを使用しています。
