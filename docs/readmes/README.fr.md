<div align="center">

<img src="../../assets/icon/blood-office.png" width="120" height="120" alt="Icône de Blood Office">

# Blood Office

[![CI](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml/badge.svg?branch=main)](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml)
[![Publication](../assets/badges/release.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Windows](../assets/badges/windows.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Linux](../assets/badges/linux.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![macOS](../assets/badges/macos.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Téléchargements](../assets/badges/downloads.svg)](https://github.com/saboorsarem/Blood-Office/releases)
[![étoiles](../assets/badges/stars.svg)](https://github.com/saboorsarem/Blood-Office/stargazers)
[![Licence : MIT](../assets/badges/license.svg)](../../LICENSE)
[![Blood 0.0.30](../assets/badges/blood.svg)](https://github.com/anomalyco/blood)
[![Site du projet](../assets/badges/site.svg)](https://saboorsarem.com)
[![Featured on blood.so](../assets/badges/bloodso.svg)](https://blood.so/)

**Une suite bureautique native pour le bureau — Writer, Calc et Slides — écrite dans le langage de programmation [Blood](https://github.com/anomalyco/blood).**

</div>

## Sélecteur de langue

<a href="../../README.md">English</a> · <a href="README.es.md">Español</a> · <a href="README.pt.md">Português</a> · <a href="README.de.md">Deutsch</a> · <strong>Français</strong> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a> · <a href="README.prs.md">دری</a>

<p align="center">
  <a href="https://x.com/saborsarem"><img src="../assets/badges/x-follow-us.svg" alt="Suivez-nous sur X"></a>
</p>

Blood Office exécute trois studios complets de création de documents dans une seule fenêtre à accélération GPU, sur les paquets `ui` / `ui.app` / `ui.desktop` de Blood lui-même (Win32 + Direct3D 12 + DirectWrite sous Windows). Les modèles de documents, le moteur de formules du tableur, les codecs OpenXML, la prise en charge de CSV/Markdown et le générateur PDF 1.4 sont des fichiers sources Blood purs — pas d'Electron, pas de moteur de navigateur, pas de runtime C# ou Python dans l'application.

> **Statut du langage :** Blood est en pré-alpha. Blood Office épingle le compilateur et les paquets sur **`0.0.30`** dans `package.blood` et `package.lock`.


---

## Sommaire

- [Captures d'écran](#captures-décran)
- [Studios](#studios)
- [Téléchargement et démarrage rapide](#téléchargement-et-démarrage-rapide)
- [Interface en ligne de commande](#interface-en-ligne-de-commande)
- [Compilation à partir des sources](#compilation-à-partir-des-sources)
- [Tests et vérification](#tests-et-vérification)
- [Architecture](#architecture)
- [Prise en charge des formats](#prise-en-charge-des-formats)
- [Documentation](#documentation)
- [Périmètre et limites](#périmètre-et-limites)
- [Contribuer](#contribuer)
- [Star History](#star-history)
- [Licence et crédits](#licence-et-crédits)

---

## Captures d'écran

Rendu par le pipeline natif Direct3D 12 + DirectWrite de Blood Office (fenêtre de 1440×900, échelle 2×) :

| Writer | Calc |
|---|---|
| ![Blood Office Writer](../screenshots/writer.png) | ![Blood Office Calc](../screenshots/calc.png) |

| Slides | Mode Present |
|---|---|
| ![Blood Office Slides](../screenshots/slides.png) | ![Blood Office en mode Present](../screenshots/present.png) |

---

## Studios

### Writer — `src/model.blood`, `src/docx.blood`, `src/pdfout.blood`

- Styles de paragraphe (Normal, Title, Subtitle, Heading 1–3, Quote, Code), alignement (gauche, centre, droite, justifié), gras, italique, soulignement, taille de police, couleurs du texte et listes à puces et numérotées.
- Édition directe sur la page, navigateur de plan du document, recherche et remplacement, statistiques en direct sur les mots/caractères/paragraphes/pages.
- Tableaux avec lignes et colonnes modifiables, bascule de la ligne d'en-tête, gras et alignement par cellule et sélection de cellules ; ils sont exportés comme de vrais tableaux Word, rendus sous forme de grilles dans le PDF et font l'aller-retour via des tableaux pipe Markdown.
- Lit et écrit **`.docx` (WordprocessingML)** avec styles nommés, définitions de numérotation, propriétés de run et propriétés du document ; également **Markdown**, texte brut, **`.bdoc`** natif et export **PDF 1.4** multipage (polices Type1 Helvetica/Courier, encodage WinAnsi, table xref, numéros de page).

### Calc — `src/calc_model.blood`, `src/formula.blood`, `src/xlsx.blood`, `src/csvcodec.blood`

- Classeurs multi-feuilles avec onglets de feuille (ajouter, renommer, supprimer, changer), insertion/suppression de lignes, tri tenant compte des nombres, AutoSum, gras, remplissages, alignement et cinq formats de nombres.
- Barre de formules avec résultats en direct, navigation par touches fléchées, sélection au clic et un moteur de formules à descente récursive couvrant les références (`A1`, `$B$2`), les plages, l'arithmétique, `%`, les comparaisons, la concaténation `&` et plus de 30 fonctions (`SUM`, `AVERAGE`, `IF`, `IFERROR`, `AND`, `OR`, `NOT`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `ROUND`, `MOD`, `POWER`, `SQRT`, `CONCAT`, `LEFT`, `RIGHT`, `MID`, `FIND`, `SEARCH`, `SUBSTITUTE`, `VALUE`, `ISNUMBER`, `ISTEXT`, …) avec gestion des erreurs `#DIV/0!`, `#NAME?`, `#REF!`, `#CYCLE!`, `#NUM!` et `#VALUE!`.
- Règles de mise en forme conditionnelle par colonne (supérieur / inférieur / égal à un nombre, avec sélecteur de couleur) qui mettent en évidence les cellules correspondantes à partir de leur valeur évaluée ; les règles persistent dans le format natif `.bsheet`.
- Lit et écrit **`.xlsx` (SpreadsheetML)** avec chaînes partagées, cellules de formules et résultats en cache, parties multi-feuilles et aller-retour des styles (`numFmt`, alignement, gras) ; également **CSV/TSV** (guillemets RFC 4180, champs multilignes, gestion du BOM) et **`.bsheet`** natif.

### Slides — `src/slides_model.blood`, `src/pptx.blood`

- Six mises en page (Title Slide, Title + Content, Two Column, Section, Quote, Blank), cinq thèmes prédéfinis, notes du présentateur, barre de diapositives avec insertion/duplication/suppression/réorganisation et édition en ligne sur une zone de travail 16:9.
- Mode **Present** plein écran avec navigation au clavier (`←` `→` `Enter` `PageUp` `PageDown` `Esc`).
- Lit et écrit **`.pptx` (PresentationML)** avec masque de diapositives, mise en page, thème, taille de diapositive 16:9, formes de texte et puces DrawingML, couleurs tenant compte du contraste et arrière-plans unis ; également **`.bslides`** natif.

### Shell partagé — `src/gui.blood`, `src/app_state.blood`, `src/app_files.blood`, `src/cli.blood`

- Les trois documents restent ouverts simultanément ; passer de Writer / Calc / Slides ne perd jamais le travail.
- Boutons Annuler / Rétablir dans la barre supérieure, historique annuler/rétablir séparé pour chaque studio, boîtes de dialogue natives Ouvrir/Enregistrer de Win32 via `ui.desktop`, raccourcis (`Ctrl+S`, `Ctrl+Shift+S`, `Ctrl+O`, `Ctrl+N`, `Ctrl+Z`, `Ctrl+Y`, `Esc`), barre d'état, dialogues modaux, modèles de démarrage et conversion en lot par la CLI.
- Icône native de l'application (le logo carré arrondi transparent de Blood Office) intégrée comme ressource d'icône Windows et appliquée à la fenêtre, à la barre des tâches et au sélecteur Alt+Tab à l'exécution.

---

## Téléchargement et démarrage rapide

### Build Windows précompilé

1. Téléchargez **`blood-office-windows-x86_64.zip`** depuis la [dernière version](https://github.com/saboorsarem/Blood-Office/releases/latest).
2. Vérifiez-le éventuellement par rapport au `SHA256SUMS.txt` de la même version :

   ```powershell
   certutil -hashfile blood-office-windows-x86_64.zip SHA256
   ```

3. Extrayez l'archive et lancez `blood-office.exe`. Le paquet regroupe `README.md`, `LICENSE`, `CHANGELOG.md` et des documents d'exemple.

**Prérequis :** Windows 10/11 x86-64 avec Direct3D 12 — un GPU matériel ou l'adaptateur logiciel WARP intégré fonctionnent tous les deux.

---

## Interface en ligne de commande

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

| Studio | Entrées de conversion | Sorties de conversion |
|---|---|---|
| Writer | `.docx`, `.md`, `.markdown`, `.txt`, `.bdoc` | `.docx`, `.pdf`, `.md`, `.txt`, `.bdoc` |
| Calc | `.xlsx`, `.csv`, `.tsv`, `.bsheet` | `.xlsx`, `.csv`, `.tsv`, `.bsheet` |
| Slides | `.pptx`, `.bslides` | `.pptx`, `.bslides` |

Codes de sortie : `0` succès, `1` échec de conversion ou d'E/S, `2` utilisation invalide. Consultez le [Guide de l'utilisateur](../USER_GUIDE.md) pour des exemples et des workflows.

---

## Compilation à partir des sources

Le gestionnaire de paquets de Blood récupère `ui`, `ui.app`, `ui.desktop`, `zip` et `xml` depuis `anomalyco/blood` à l'étiquette `v0.0.30` (`source: .Blood`, verrouillé dans `package.lock`). `pdf` est une dépendance réservée aux tests, utilisée pour recouper les PDF exportés.

### Windows — Visual Studio C++ Build Tools (flux standard)

Ouvrez un **x64 Native Tools Command Prompt for VS 2022** avec Clang 16+ et `lld-link.exe` dans le `PATH` :

```bat
blood pkg lock
blood check
blood lint src/
blood test --engine vm --all-reaching
blood build office.main -o blood-office.exe
blood-office.exe
```

### Windows — LLVM autonome + Windows SDK (sans le CRT de Visual Studio)

Si votre machine dispose de Clang/LLVM et du Windows 10/11 SDK mais pas des en-têtes CRT ni des bibliothèques d'importation MSVC, utilisez l'amorçage autonome dans `build-support/win/` et `scripts/windows_toolchain.py` :

```sh
python scripts/windows_toolchain.py setup     # build CRT import/startup libs into .blood-win/crt-libs
python scripts/windows_toolchain.py check     # blood check --all-errors
python scripts/windows_toolchain.py lint src/
python scripts/windows_toolchain.py test      # blood test --engine vm --all-reaching
python scripts/windows_toolchain.py build     # native office.main -> .blood-win/blood-office.exe (+ PE TLS fixup)
python scripts/windows_toolchain.py run -- --write-samples examples
```

L'amorçage fournit des shims d'en-têtes CRT (dont un `intrin.h` qui redirige vers le `immintrin.h` de Clang lui-même, afin que le `wchar.h` du SDK 26100 voie les types AVX2 sans les en-têtes d'asm en ligne de MSVC), un `mainCRTStartup` qui exécute les initialiseurs `.CRT$XCA`…`.CRT$XCZ`, un vrai `__chkstk` qui sonde les pages, des ancres TLS, un stub `wmemchr` pour les sites d'appel `dllimport` du ucrt 26100, des bibliothèques d'importation propres générées à partir des exports des DLL système, et une correction PE post-édition de liens qui fait pointer `_tls_used` vers les bornes du `.tls` lié. Le script installe aussi les shims d'en-têtes dans l'arborescence d'inclusion des ressources de Clang et construit un petit lanceur sans CRT (`scripts/cc_include_shim.c`) qui les préfixe via `-I` avant l'analyse C des paquets externes de Blood. La CI sur `windows-latest` emprunte exactement le même chemin `python scripts/windows_toolchain.py build -o blood-office.exe`. Des wrappers PowerShell sont disponibles sous `scripts/build-windows.ps1` et `scripts/test-windows.ps1`. Voir [docs/ARCHITECTURE.md](../ARCHITECTURE.md#5-windows-native-bootstrap) pour la justification technique.

L'icône de l'exécutable et l'assistant d'icône de fenêtre à l'exécution font partie du paquet lui-même : `package.blood` lie `assets/icon/blood-office.res.lib` (compilé à partir de `blood-office.rc` + `blood-office.ico`) et compile `build-support/icon/window_icon.c`. Après modification du logo, régénérez l'ICO, le fichier de ressources et l'identité web avec `python scripts/build_icon_res.py --web`.

### macOS et Linux

Utilisez le flux standard de Blood (`blood pkg lock && blood test --engine vm --all-reaching && blood build office.main -o blood-office`) avec les exigences amont de `pkg/ui` :

- **macOS 15+ Apple Silicon :** Xcode Command Line Tools 16.3+.
- **Linux x86-64 :** Clang 19+, un pilote Vulkan, `wgpu-native` v29 et les paquets de développement pour Wayland, XCB, xkbcommon, FreeType, HarfBuzz et Fontconfig.

Les boîtes de dialogue de fichiers natives via `ui.desktop` sont implémentées sous Windows et macOS. Sous Linux, le `ui.desktop` amont renvoie `Unsupported` pour les dialogues ; utilisez donc `--convert` et `--write-samples` à cet endroit.

---

## Tests et vérification

```sh
blood test --engine vm --all-reaching     # 30 unit, roundtrip, formula, codec, and state tests
blood lint src/                           # static lint (exit 0, no warnings)
python scripts/validate_samples.py <dir>  # independent parser validation of generated files
```

Ce qui est vérifié à chaque push et pull request ([`.github/workflows/windows.yml`](../../.github/workflows/windows.yml)) :

1. **Analyse statique :** `blood pkg lock`, `blood check` et `blood lint src/`.
2. **Suite de tests de la VM Blood (30 tests) :** modèles de documents, aller-retours Markdown/CSV/JSON, transitions d'état pures d'annulation/rétablissement et de l'interface graphique, précédence/fonctions/cycles/gestion d'erreurs des formules, et aller-retours d'encodage→décodage `.docx`/`.xlsx`/`.pptx`. Les octets des PDF exportés sont analysés par le paquet `pdf` indépendant de Blood.
3. **Build Windows natif :** compilé sur `windows-latest` via la véritable pile `ui` de Blood, vérifié pour une ressource d'icône intégrée et exercé par le test de fumée de la CLI (`--version`, `--help`, `--write-samples`, conversions et codes de sortie d'erreur).
4. **Vérifications d'interopérabilité indépendantes :** `scripts/validate_samples.py` ouvre les fichiers `.docx`, `.xlsx`, `.pptx`, `.pdf`, `.csv`, `.md` et JSON natifs générés et convertis avec `python-docx`, `openpyxl`, `python-pptx` et `pypdf`, en contrôlant les styles, la numérotation, les formules, les valeurs en cache, les formats de nombres, la géométrie des diapositives et le texte extrait.
5. **Vérifications visuelles et de fenêtre :** captures hors écran via `--headless-render` (les captures d'écran ci-dessus) et un test de cycle de vie Win32 couvrant la création de la fenêtre, la capture `PrintWindow` et une sortie propre par `WM_CLOSE`.

---

## Architecture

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

La logique pure, les codecs et les transitions d'état ne déclarent aucun `needs` de l'hôte et s'exécutent donc sur le moteur VM de Blood ; les E/S restent confinées au shell (`gui.blood`, `app_files.blood`) et à la CLI. Lisez [docs/ARCHITECTURE.md](../ARCHITECTURE.md) pour les diagrammes de couches, les détails des chaînes OOXML/PDF, l'amorçage TLS de Windows et les compromis de conception.

---

## Prise en charge des formats

| Format | Studio | Import | Export | Remarques |
|---|---|---|---|---|
| `.docx` | Writer | Oui | Oui | Styles, numérotation, alignement, propriétés de run, propriétés principales, tableaux |
| `.pdf` | Writer | — | Oui | PDF 1.4, A4, polices Type1 Helvetica/Courier, texte extractible, grilles de tableaux |
| `.md`, `.txt` | Writer | Oui | Oui | Titres, citations, blocs de code, listes, marques d'emphase, tableaux pipe |
| `.html`, `.htm` | Writer | Oui | — | Titres, paragraphes, listes, citations, entités et tableaux deviennent du contenu Writer |
| `.bdoc` | Writer | Oui | Oui | JSON natif sans perte |
| `.xlsx` | Calc | Oui | Oui | Chaînes partagées, formules avec valeurs en cache, styles, feuilles multiples |
| `.csv`, `.tsv` | Calc | Oui | Oui | Guillemets RFC 4180 ; l'export écrit les valeurs calculées de la feuille active |
| `.bsheet` | Calc | Oui | Oui | JSON natif sans perte |
| `.pptx` | Slides | Oui | Oui | Masque, mise en page, thème, 16:9, formes de texte DrawingML |
| `.bslides` | Slides | Oui | Oui | JSON natif sans perte |

Les formats binaires historiques (`.doc`, `.xls`, `.ppt`) et les archives chiffrées ne sont pas pris en charge. La matrice complète, fonctionnalité par fonctionnalité, se trouve dans [docs/COMPATIBILITY.md](../COMPATIBILITY.md).

---

## Documentation

| Document | Contenu |
|---|---|
| [Guide de l'utilisateur](../USER_GUIDE.md) | Visites guidées des studios, référence des formules, raccourcis, exemples de CLI, dépannage |
| [Architecture](../ARCHITECTURE.md) | Couches, carte des modules, chaînes OOXML/PDF, amorçage Windows, points d'extension |
| [Matrice de compatibilité](../COMPATIBILITY.md) | État d'importation/exportation/préservation pour chaque format et fonctionnalité |
| [Contribuer](../../CONTRIBUTING.md) | Configuration de développement, conventions de code, contrôles qualité, processus de publication |
| [Changelog](../../CHANGELOG.md) | Historique des versions au format Keep a Changelog |
| [Politique de sécurité](../../SECURITY.md) | Versions prises en charge et signalement confidentiel des vulnérabilités |
| [Assistance](../../SUPPORT.md) | Où poser des questions et signaler des problèmes |
| [Code de conduite](../../CODE_OF_CONDUCT.md) | Attentes de la communauté (Contributor Covenant 2.1) |

---

## Périmètre et limites

Blood Office est une application native substantielle, pas un clone de Microsoft Office complet en fonctionnalités. Limites volontaires des modèles et codecs actuels :

- **Writer :** la mise en forme est stockée par paragraphe (un style, indicateur gras/italique/souligné, taille et couleur) ; les tableaux stockent un indicateur gras/alignement par cellule. Les images flottantes, en-têtes/pieds de page, notes de bas de page, modifications suivies et polices intégrées ne survivent pas aux aller-retours ; les runs en ligne des fichiers `.docx` externes sont aplatis à l'importation.
- **Calc :** les formules sont évaluées par cellule à la demande, avec un garde-fou de profondeur de cycle ; les règles de mise en forme conditionnelle persistent dans le format natif `.bsheet`, mais pas encore dans les exports `.xlsx`. Les références entre feuilles, les noms définis, les tableaux croisés dynamiques, les graphiques et les macros ne sont pas implémentés. La largeur des colonnes est fixe à l'écran.
- **Slides :** les diapositives sont structurées autour d'espaces réservés de texte, de notes du présentateur, d'arrière-plans et d'accents ; les formes libres, les médias intégrés et les animations sont hors périmètre, et les notes du présentateur ne sont pas écrites dans le `.pptx`.
- **Plateforme :** Blood lui-même est en pré-alpha, et `ui` sous Windows est expérimental en amont (D3D12 + DirectWrite).

---

## Contribuer

Les issues et les pull requests sont les bienvenues. Commencez par [CONTRIBUTING.md](../../CONTRIBUTING.md), utilisez les formulaires d'issue pour les rapports de bogues et les demandes de fonctionnalités, et passez les contrôles qualité qui y sont listés avant d'ouvrir une pull request. Les problèmes de sécurité doivent suivre [SECURITY.md](../../SECURITY.md).

## Star History

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="../assets/star-history-dark.png">
    <source media="(prefers-color-scheme: light)" srcset="../assets/star-history-light.png">
    <img src="../assets/star-history-dark.png" width="1200" alt="Blood Office GitHub star history">
  </picture>
</p>

---

## Licence et crédits

[Licence MIT](../../LICENSE).

Conçu pour l'écosystème du langage [Blood](https://github.com/anomalyco/blood) (Blood est sous licence MIT, `anomalyco/blood`, compilateur et paquets `v0.0.30`). Utilise les paquets d'exécution officiels de Blood `ui`, `ui.app`, `ui.desktop`, `zip` et `xml`, ainsi que le paquet `pdf` pour la vérification des tests.
