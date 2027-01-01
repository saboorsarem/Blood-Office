<div align="center">

<img src="../../assets/icon/blood-office.png" width="120" height="120" alt="Ícone do Blood Office">

# Blood Office

[![CI](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml/badge.svg?branch=main)](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml)
[![Lançamento](../assets/badges/release.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Windows](../assets/badges/windows.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Linux](../assets/badges/linux.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![macOS](../assets/badges/macos.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Downloads](../assets/badges/downloads.svg)](https://github.com/saboorsarem/Blood-Office/releases)
[![estrelas](../assets/badges/stars.svg)](https://github.com/saboorsarem/Blood-Office/stargazers)
[![Licença: MIT](../assets/badges/license.svg)](../../LICENSE)
[![Blood 0.0.30](../assets/badges/blood.svg)](https://github.com/anomalyco/blood)
[![Site do projeto](../assets/badges/site.svg)](https://saboorsarem.com)
[![Featured on blood.so](../assets/badges/bloodso.svg)](https://blood.so/)

**Uma suíte de escritório nativa para desktop — Writer, Calc e Slides — escrita na linguagem de programação [Blood](https://github.com/anomalyco/blood).**

</div>

## Seletor de idioma

<a href="../../README.md">English</a> · <a href="README.es.md">Español</a> · <strong>Português</strong> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a> · <a href="README.prs.md">دری</a>

<p align="center">
  <a href="https://x.com/saborsarem"><img src="../assets/badges/x-follow-us.svg" alt="Siga-nos no X"></a>
</p>

O Blood Office executa três estúdios completos de documentos em uma única janela com aceleração de GPU, sobre os pacotes `ui` / `ui.app` / `ui.desktop` do próprio Blood (Win32 + Direct3D 12 + DirectWrite no Windows). Os modelos de documentos, o mecanismo de fórmulas da planilha, os codecs OpenXML, o suporte a CSV/Markdown e o gerador de PDF 1.4 são arquivos-fonte Blood puros — sem Electron, sem mecanismo de navegador, sem runtime de C# ou Python no aplicativo.

> **Status da linguagem:** Blood está em pré-alpha. O Blood Office fixa o compilador e os pacotes em **`0.0.30`** em `package.blood` e `package.lock`.


---

## Sumário

- [Capturas de tela](#capturas-de-tela)
- [Estúdios](#estúdios)
- [Download e início rápido](#download-e-início-rápido)
- [Interface de linha de comando](#interface-de-linha-de-comando)
- [Compilação a partir do código-fonte](#compilação-a-partir-do-código-fonte)
- [Testes e verificação](#testes-e-verificação)
- [Arquitetura](#arquitetura)
- [Suporte a formatos](#suporte-a-formatos)
- [Documentação](#documentação)
- [Escopo e limitações](#escopo-e-limitações)
- [Como contribuir](#como-contribuir)
- [Star History](#star-history)
- [Licença e créditos](#licença-e-créditos)

---

## Capturas de tela

Renderizado pelo pipeline nativo Direct3D 12 + DirectWrite do Blood Office (janela de 1440×900, escala 2×):

| Writer | Calc |
|---|---|
| ![Blood Office Writer](../screenshots/writer.png) | ![Blood Office Calc](../screenshots/calc.png) |

| Slides | Modo Present |
|---|---|
| ![Blood Office Slides](../screenshots/slides.png) | ![Modo Present do Blood Office](../screenshots/present.png) |

---

## Estúdios

### Writer — `src/model.blood`, `src/docx.blood`, `src/pdfout.blood`

- Estilos de parágrafo (Normal, Title, Subtitle, Heading 1–3, Quote, Code), alinhamento (esquerda, centro, direita, justificado), negrito, itálico, sublinhado, tamanho de fonte, cores do texto e listas com marcadores e numeradas.
- Edição direta na página, navegador de estrutura do documento, localizar e substituir, estatísticas ao vivo de palavras/caracteres/parágrafos/páginas.
- Tabelas com linhas e colunas editáveis, alternância de linha de cabeçalho, negrito e alinhamento por célula e seleção de células; elas são exportadas como tabelas reais do Word, renderizadas como grades no PDF e fazem roundtrip por meio de tabelas pipe do Markdown.
- Lê e escreve **`.docx` (WordprocessingML)** com estilos nomeados, definições de numeração, propriedades de run e propriedades do documento; também **Markdown**, texto simples, **`.bdoc`** nativo e exportação em **PDF 1.4** de várias páginas (fontes Type1 Helvetica/Courier, codificação WinAnsi, tabela xref, números de página).

### Calc — `src/calc_model.blood`, `src/formula.blood`, `src/xlsx.blood`, `src/csvcodec.blood`

- Pastas de trabalho com várias planilhas e abas de planilha (adicionar, renomear, remover, alternar), inserir/excluir linhas, classificação sensível a números, AutoSum, negrito, preenchimentos, alinhamento e cinco formatos numéricos.
- Barra de fórmulas com resultados ao vivo, navegação por setas, seleção por clique e um mecanismo de fórmulas de descida recursiva cobrindo referências (`A1`, `$B$2`), intervalos, aritmética, `%`, comparações, concatenação com `&` e mais de 30 funções (`SUM`, `AVERAGE`, `IF`, `IFERROR`, `AND`, `OR`, `NOT`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `ROUND`, `MOD`, `POWER`, `SQRT`, `CONCAT`, `LEFT`, `RIGHT`, `MID`, `FIND`, `SEARCH`, `SUBSTITUTE`, `VALUE`, `ISNUMBER`, `ISTEXT`, …) com tratamento de erros `#DIV/0!`, `#NAME?`, `#REF!`, `#CYCLE!`, `#NUM!` e `#VALUE!`.
- Regras de formatação condicional por coluna (acima / abaixo / igual a um número, com seletor de cores) que destacam as células correspondentes a partir do valor avaliado; as regras persistem no formato nativo `.bsheet`.
- Lê e escreve **`.xlsx` (SpreadsheetML)** com strings compartilhadas, células de fórmula com resultados em cache, partes de múltiplas planilhas e roundtrip de estilos (`numFmt`, alinhamento, negrito); também **CSV/TSV** (aspas RFC 4180, campos multilinha, tratamento de BOM) e **`.bsheet`** nativo.

### Slides — `src/slides_model.blood`, `src/pptx.blood`

- Seis layouts (Title Slide, Title + Content, Two Column, Section, Quote, Blank), cinco temas predefinidos, notas do apresentador, trilho de slides com inserir/duplicar/excluir/reordenar e edição em linha em uma tela 16:9.
- Modo **Present** em tela cheia com navegação por teclado (`←` `→` `Enter` `PageUp` `PageDown` `Esc`).
- Lê e escreve **`.pptx` (PresentationML)** com slide master, layout, tema, tamanho de slide 16:9, formas de texto e marcadores DrawingML, cores com contraste automático e planos de fundo sólidos; também **`.bslides`** nativo.

### Shell compartilhado — `src/gui.blood`, `src/app_state.blood`, `src/app_files.blood`, `src/cli.blood`

- Os três documentos ficam abertos ao mesmo tempo; alternar entre Writer / Calc / Slides nunca descarta o trabalho.
- Botões de desfazer/refazer na barra superior, histórico separado de desfazer/refazer por estúdio, diálogos nativos de abrir/salvar do Win32 via `ui.desktop`, atalhos (`Ctrl+S`, `Ctrl+Shift+S`, `Ctrl+O`, `Ctrl+N`, `Ctrl+Z`, `Ctrl+Y`, `Esc`), barra de status, diálogos modais, modelos iniciais e conversão em lote pela CLI.
- Ícone nativo do aplicativo (o logotipo quadrado arredondado e transparente do Blood Office) embutido como recurso de ícone do Windows e aplicado à janela, à barra de tarefas e ao seletor Alt+Tab em tempo de execução.

---

## Download e início rápido

### Build pré-compilado para Windows

1. Baixe **`blood-office-windows-x86_64.zip`** da [release mais recente](https://github.com/saboorsarem/Blood-Office/releases/latest).
2. Opcionalmente, verifique-o contra o `SHA256SUMS.txt` da mesma release:

   ```powershell
   certutil -hashfile blood-office-windows-x86_64.zip SHA256
   ```

3. Extraia o arquivo e execute `blood-office.exe`. O pacote inclui `README.md`, `LICENSE`, `CHANGELOG.md` e documentos de exemplo.

**Requisitos:** Windows 10/11 x86-64 com Direct3D 12 — uma GPU de hardware ou o adaptador de software WARP embutido funcionam igualmente.

---

## Interface de linha de comando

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

| Estúdio | Entradas de conversão | Saídas de conversão |
|---|---|---|
| Writer | `.docx`, `.md`, `.markdown`, `.txt`, `.bdoc` | `.docx`, `.pdf`, `.md`, `.txt`, `.bdoc` |
| Calc | `.xlsx`, `.csv`, `.tsv`, `.bsheet` | `.xlsx`, `.csv`, `.tsv`, `.bsheet` |
| Slides | `.pptx`, `.bslides` | `.pptx`, `.bslides` |

Códigos de saída: `0` sucesso, `1` falha de conversão ou de E/S, `2` uso inválido. Veja o [Guia do usuário](../USER_GUIDE.md) para exemplos e fluxos de trabalho.

---

## Compilação a partir do código-fonte

O gerenciador de pacotes do Blood busca `ui`, `ui.app`, `ui.desktop`, `zip` e `xml` de `anomalyco/blood` na tag `v0.0.30` (`source: .Blood`, fixado em `package.lock`). `pdf` é uma dependência somente para testes, usada para verificar de forma cruzada os PDFs exportados.

### Windows — Visual Studio C++ Build Tools (fluxo padrão)

Abra um **x64 Native Tools Command Prompt for VS 2022** com Clang 16+ e `lld-link.exe` no `PATH`:

```bat
blood pkg lock
blood check
blood lint src/
blood test --engine vm --all-reaching
blood build office.main -o blood-office.exe
blood-office.exe
```

### Windows — LLVM autônomo + Windows SDK (sem o CRT do Visual Studio)

Se a sua máquina tem Clang/LLVM e o Windows 10/11 SDK, mas não tem os cabeçalhos do CRT nem as bibliotecas de importação do MSVC, use o bootstrap autocontido em `build-support/win/` e o `scripts/windows_toolchain.py`:

```sh
python scripts/windows_toolchain.py setup     # build CRT import/startup libs into .blood-win/crt-libs
python scripts/windows_toolchain.py check     # blood check --all-errors
python scripts/windows_toolchain.py lint src/
python scripts/windows_toolchain.py test      # blood test --engine vm --all-reaching
python scripts/windows_toolchain.py build     # native office.main -> .blood-win/blood-office.exe (+ PE TLS fixup)
python scripts/windows_toolchain.py run -- --write-samples examples
```

O bootstrap fornece shims de cabeçalhos do CRT (incluindo um `intrin.h` que encaminha para o `immintrin.h` do próprio Clang, para que o `wchar.h` do SDK 26100 enxergue os tipos AVX2 sem os cabeçalhos de inline-asm do MSVC), um `mainCRTStartup` que executa os inicializadores `.CRT$XCA`…`.CRT$XCZ`, um `__chkstk` real que sonda páginas, âncoras TLS, um stub de `wmemchr` para os pontos de chamada `dllimport` do ucrt 26100, bibliotecas de importação limpas geradas a partir das exportações das DLLs do sistema e um fixup de PE pós-link que aponta `_tls_used` para os limites do `.tls` vinculado. O script também instala os shims de cabeçalhos dentro da árvore de inclusão de recursos do Clang e compila um pequeno launcher livre de CRT (`scripts/cc_include_shim.c`) que os antepõe via `-I` antes da varredura C dos pacotes externos do Blood. O CI em `windows-latest` usa exatamente este mesmo caminho `python scripts/windows_toolchain.py build -o blood-office.exe`. Wrappers em PowerShell estão disponíveis como `scripts/build-windows.ps1` e `scripts/test-windows.ps1`. Veja [docs/ARCHITECTURE.md](../ARCHITECTURE.md#5-windows-native-bootstrap) para a justificativa técnica.

O ícone do executável e o auxiliar de ícone de janela em tempo de execução fazem parte do próprio pacote: `package.blood` vincula `assets/icon/blood-office.res.lib` (compilado a partir de `blood-office.rc` + `blood-office.ico`) e compila `build-support/icon/window_icon.c`. Depois de alterar o logotipo, gere novamente o ICO, o arquivo de recursos e a identidade visual da web com `python scripts/build_icon_res.py --web`.

### macOS e Linux

Use o fluxo padrão do Blood (`blood pkg lock && blood test --engine vm --all-reaching && blood build office.main -o blood-office`) com os requisitos upstream de `pkg/ui`:

- **macOS 15+ Apple Silicon:** Xcode Command Line Tools 16.3+.
- **Linux x86-64:** Clang 19+, um driver Vulkan, `wgpu-native` v29 e pacotes de desenvolvimento para Wayland, XCB, xkbcommon, FreeType, HarfBuzz e Fontconfig.

Diálogos nativos de arquivos via `ui.desktop` estão implementados no Windows e no macOS. No Linux, o `ui.desktop` upstream retorna `Unsupported` para diálogos, então use `--convert` e `--write-samples` nele.

---

## Testes e verificação

```sh
blood test --engine vm --all-reaching     # 30 unit, roundtrip, formula, codec, and state tests
blood lint src/                           # static lint (exit 0, no warnings)
python scripts/validate_samples.py <dir>  # independent parser validation of generated files
```

O que é verificado a cada push e pull request ([`.github/workflows/windows.yml`](../../.github/workflows/windows.yml)):

1. **Análise estática:** `blood pkg lock`, `blood check` e `blood lint src/`.
2. **Suíte de testes da VM do Blood (30 testes):** modelos de documentos, roundtrips de Markdown/CSV/JSON, transições de estado puras de desfazer/refazer e da GUI, precedência/funções/ciclos/tratamento de erros de fórmulas e roundtrips de codificação→decodificação de `.docx`/`.xlsx`/`.pptx`. Os bytes dos PDFs exportados são analisados pelo pacote `pdf` independente do Blood.
3. **Build nativo para Windows:** compilado em `windows-latest` por meio da pilha `ui` real do Blood, verificado quanto ao recurso de ícone embutido e exercitado pelo teste de fumaça da CLI (`--version`, `--help`, `--write-samples`, conversões e códigos de saída de erro).
4. **Verificações independentes de interoperabilidade:** `scripts/validate_samples.py` abre os arquivos `.docx`, `.xlsx`, `.pptx`, `.pdf`, `.csv`, `.md` e JSON nativos gerados e convertidos com `python-docx`, `openpyxl`, `python-pptx` e `pypdf`, conferindo estilos, numeração, fórmulas, valores em cache, formatos numéricos, geometria dos slides e texto extraído.
5. **Verificações visuais e de janela:** capturas offscreen com `--headless-render` (as capturas de tela acima) e um teste de ciclo de vida Win32 cobrindo a criação da janela, a captura via `PrintWindow` e uma saída limpa com `WM_CLOSE`.

---

## Arquitetura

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

Lógica pura, codecs e transições de estado não declaram `needs` de host, então rodam no motor de VM do Blood; a E/S fica confinada ao shell (`gui.blood`, `app_files.blood`) e à CLI. Leia [docs/ARCHITECTURE.md](../ARCHITECTURE.md) para ver diagramas de camadas, detalhes dos pipelines OOXML/PDF, o bootstrap de TLS do Windows e os trade-offs de design.

---

## Suporte a formatos

| Formato | Estúdio | Importação | Exportação | Observações |
|---|---|---|---|---|
| `.docx` | Writer | Sim | Sim | Estilos, numeração, alinhamento, propriedades de run, propriedades principais, tabelas |
| `.pdf` | Writer | — | Sim | PDF 1.4, A4, fontes Type1 Helvetica/Courier, texto extraível, grades de tabelas |
| `.md`, `.txt` | Writer | Sim | Sim | Títulos, citações, blocos de código, listas, marcadores de ênfase, tabelas pipe |
| `.html`, `.htm` | Writer | Sim | — | Títulos, parágrafos, listas, citações, entidades e tabelas tornam-se conteúdo do Writer |
| `.bdoc` | Writer | Sim | Sim | JSON nativo sem perdas |
| `.xlsx` | Calc | Sim | Sim | Strings compartilhadas, fórmulas com valores em cache, estilos, várias planilhas |
| `.csv`, `.tsv` | Calc | Sim | Sim | Aspas RFC 4180; a exportação grava os valores calculados da planilha ativa |
| `.bsheet` | Calc | Sim | Sim | JSON nativo sem perdas |
| `.pptx` | Slides | Sim | Sim | Master, layout, tema, 16:9, formas de texto DrawingML |
| `.bslides` | Slides | Sim | Sim | JSON nativo sem perdas |

Formatos binários legados (`.doc`, `.xls`, `.ppt`) e arquivos criptografados não são suportados. A matriz completa recurso por recurso está em [docs/COMPATIBILITY.md](../COMPATIBILITY.md).

---

## Documentação

| Documento | Conteúdo |
|---|---|
| [Guia do usuário](../USER_GUIDE.md) | Tours pelos estúdios, referência de fórmulas, atalhos, exemplos de CLI, solução de problemas |
| [Arquitetura](../ARCHITECTURE.md) | Camadas, mapa de módulos, pipelines OOXML/PDF, bootstrap do Windows, pontos de extensão |
| [Matriz de compatibilidade](../COMPATIBILITY.md) | Status de importação/exportação/preservação para cada formato e recurso |
| [Como contribuir](../../CONTRIBUTING.md) | Configuração do ambiente de desenvolvimento, convenções de código, gates de qualidade, processo de release |
| [Changelog](../../CHANGELOG.md) | Histórico de releases no formato Keep a Changelog |
| [Política de segurança](../../SECURITY.md) | Versões suportadas e relato privado de vulnerabilidades |
| [Suporte](../../SUPPORT.md) | Onde fazer perguntas e reportar problemas |
| [Código de conduta](../../CODE_OF_CONDUCT.md) | Expectativas da comunidade (Contributor Covenant 2.1) |

---

## Escopo e limitações

O Blood Office é um aplicativo nativo considerável, não um clone do Microsoft Office completo em recursos. Limites intencionais dos modelos e codecs atuais:

- **Writer:** a formatação é armazenada por parágrafo (um estilo, sinalizador de negrito/itálico/sublinhado, tamanho e cor); as tabelas armazenam um sinalizador de negrito/alinhamento por célula. Imagens flutuantes, cabeçalhos/rodapés, notas de rodapé, alterações controladas e fontes embutidas não fazem roundtrip; runs em linha de arquivos `.docx` externos são achatados na importação.
- **Calc:** as fórmulas são avaliadas por célula sob demanda, com um limite de profundidade de ciclos; as regras de formatação condicional persistem no formato nativo `.bsheet`, mas ainda não nas exportações `.xlsx`. Referências entre planilhas, nomes definidos, tabelas dinâmicas, gráficos e macros não são implementados. As larguras de coluna são fixas na tela.
- **Slides:** os slides são estruturados em torno de espaços reservados para texto, notas do apresentador, planos de fundo e destaques; formas livres, mídia embutida e animações estão fora do escopo, e as notas do apresentador não são gravadas no `.pptx`.
- **Plataforma:** o próprio Blood está em pré-alpha, e o `ui` no Windows é experimental no upstream (D3D12 + DirectWrite).

---

## Como contribuir

Issues e pull requests são bem-vindos. Comece pelo [CONTRIBUTING.md](../../CONTRIBUTING.md), use os formulários de issue para relatos de bugs e solicitações de recursos e execute os gates de qualidade listados lá antes de abrir um pull request. Problemas de segurança devem seguir o [SECURITY.md](../../SECURITY.md).

## Star History

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="../assets/star-history-dark.png">
    <source media="(prefers-color-scheme: light)" srcset="../assets/star-history-light.png">
    <img src="../assets/star-history-dark.png" width="1200" alt="Blood Office GitHub star history">
  </picture>
</p>

---

## Licença e créditos

[Licença MIT](../../LICENSE).

Construído para o ecossistema da linguagem [Blood](https://github.com/anomalyco/blood) (Blood é licenciado sob MIT, `anomalyco/blood`, compilador e pacotes `v0.0.30`). Usa os pacotes de runtime oficiais do Blood `ui`, `ui.app`, `ui.desktop`, `zip` e `xml`, além do pacote `pdf` para verificação nos testes.
