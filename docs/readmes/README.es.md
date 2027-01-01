<div align="center">

<img src="../../assets/icon/blood-office.png" width="120" height="120" alt="Icono de Blood Office">

# Blood Office

[![CI](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml/badge.svg?branch=main)](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml)
[![Release](../assets/badges/release.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Windows](../assets/badges/windows.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Linux](../assets/badges/linux.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![macOS](../assets/badges/macos.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Downloads](../assets/badges/downloads.svg)](https://github.com/saboorsarem/Blood-Office/releases)
[![estrellas](../assets/badges/stars.svg)](https://github.com/saboorsarem/Blood-Office/stargazers)
[![License: MIT](../assets/badges/license.svg)](../../LICENSE)
[![Blood 0.0.30](../assets/badges/blood.svg)](https://github.com/anomalyco/blood)
[![Project site](../assets/badges/site.svg)](https://saboorsarem.com)
[![Featured on blood.so](../assets/badges/bloodso.svg)](https://blood.so/)

**Una suite ofimática de escritorio nativa — Writer, Calc y Slides — escrita en el lenguaje de programación [Blood](https://github.com/anomalyco/blood).**

</div>

## Idioma

<strong>English</strong> · <strong>Español</strong> · <a href="README.pt.md">Português</a> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a> · <a href="README.prs.md">دری</a>

<p align="center">
  <a href="https://x.com/saborsarem"><img src="../assets/badges/x-follow-us.svg" alt="Síguenos en X"></a>
</p>

Blood Office ejecuta tres estudios de documentos completos dentro de una única ventana acelerada por GPU, sobre los paquetes propios de Blood `ui` / `ui.app` / `ui.desktop` (Win32 + Direct3D 12 + DirectWrite en Windows). Los modelos de documentos, el motor de fórmulas de hoja de cálculo, los códecs OpenXML, la compatibilidad con CSV/Markdown y el escritor de PDF 1.4 son archivos puros de Blood: sin Electron, sin motor de navegador, sin ejecutables de C# ni Python en la aplicación.

> **Estado del lenguaje:** Blood es pre-alfa. Blood Office fija el compilador y los paquetes a la versión **`0.0.30`** en `package.blood` y `package.lock`.

---

## Tabla de contenidos

- [Capturas de pantalla](#capturas-de-pantalla)
- [Estudios](#estudios)
- [Descarga e inicio rápido](#descarga-e-inicio-rápido)
- [Interfaz de línea de comandos](#interfaz-de-línea-de-comandos)
- [Compilar desde el código fuente](#compilar-desde-el-código-fuente)
- [Pruebas y verificación](#pruebas-y-verificación)
- [Arquitectura](#arquitectura)
- [Formatos compatibles](#formatos-compatibles)
- [Documentación](#documentación)
- [Alcance y limitaciones](#alcance-y-limitaciones)
- [Contribuir](#contribuir)
- [Star History](#star-history)
- [Licencia y créditos](#licencia-y-créditos)

---

## Capturas de pantalla

Renderizado por la tubería nativa de Blood Office con Direct3D 12 + DirectWrite (ventana de 1440×900, escala 2×):

| Writer | Calc |
|---|---|
| ![Blood Office Writer](../screenshots/writer.png) | ![Blood Office Calc](../screenshots/calc.png) |

| Slides | Modo presentación |
|---|---|
| ![Blood Office Slides](../screenshots/slides.png) | ![Blood Office Present](../screenshots/present.png) |

---

## Estudios

### Writer — `src/model.blood`, `src/docx.blood`, `src/pdfout.blood`

- Estilos de párrafo (Normal, Título, Subtítulo, Encabezado 1–3, Cita, Código), alineación (izquierda, centro, derecha, justificado), negrita, cursiva, subrayado, tamaño de fuente, colores de texto y listas con viñetas y numeradas.
- Edición directa en la página, navegador de esquema del documento, buscar y reemplazar, y estadísticas en vivo de palabras, caracteres, párrafos y páginas.
- Lee y escribe **`.docx` (WordprocessingML)** con estilos con nombre, definiciones de numeración, propiedades de run y propiedades del documento; también **Markdown**, texto sin formato, el formato nativo **`.bdoc`** y exportación a **PDF 1.4** multipágina (fuentes Type1 Helvetica/Courier, codificación WinAnsi, tabla xref y números de página).
- Tablas con filas y columnas editables, fila de encabezado, negrita y alineación por celda; se exportan como tablas reales de Word, se dibujan como cuadrículas en el PDF y viajan en tablas de tubería de Markdown.

### Calc — `src/calc_model.blood`, `src/formula.blood`, `src/xlsx.blood`, `src/csvcodec.blood`

- Libros de varias hojas con pestañas (añadir, renombrar, eliminar, cambiar), inserción y eliminación de filas, ordenación numérica, Autosuma, negrita, rellenos, alineación y cinco formatos numéricos.
- Barra de fórmulas con resultados en vivo, navegación con las flechas, selección con clic y un motor de fórmulas descendente recursivo que cubre referencias (`A1`, `$B$2`), rangos, aritmética, `%`, comparaciones, concatenación con `&` y más de 30 funciones (`SUM`, `AVERAGE`, `IF`, `IFERROR`, `AND`, `OR`, `NOT`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `ROUND`, `MOD`, `POWER`, `SQRT`, `CONCAT`, `LEFT`, `RIGHT`, `MID`, `FIND`, `SEARCH`, `SUBSTITUTE`, `VALUE`, `ISNUMBER`, `ISTEXT`, …) con manejo de errores `#DIV/0!`, `#NAME?`, `#REF!`, `#CYCLE!`, `#NUM!` y `#VALUE!`.
- Formato condicional por columna: reglas de mayor/menor/igual con selector de color que resaltan las celdas según su valor evaluado; las reglas se guardan en `.bsheet`.
- Lee y escribe **`.xlsx` (SpreadsheetML)** con cadenas compartidas, celdas de fórmula con resultados en caché, partes multihoja y ida y vuelta de estilos (`numFmt`, alineación, negrita); también **CSV/TSV** (citado RFC 4180, campos multilínea, manejo de BOM) y el formato nativo **`.bsheet`**.

### Slides — `src/slides_model.blood`, `src/pptx.blood`

- Seis diseños (Portada, Título + contenido, Dos columnas, Sección, Cita, En blanco), cinco temas, notas del orador, carrusel de diapositivas con insertar/duplicar/eliminar/reordenar y edición directa en un lienzo 16:9.
- Modo **Presentar** a pantalla completa con navegación por teclado (`←` `→` `Enter` `PageUp` `PageDown` `Esc`).
- Lee y escribe **`.pptx` (PresentationML)** con patrón de diapositivas, diseño, tema, tamaño 16:9, formas de texto DrawingML con viñetas, colores adaptados al contraste y fondos sólidos; también el formato nativo **`.bslides`**.

### Shell compartida — `src/gui.blood`, `src/app_state.blood`, `src/app_files.blood`, `src/cli.blood`

- Los tres documentos permanecen abiertos a la vez; cambiar entre Writer / Calc / Slides nunca descarta el trabajo.
- Botones de deshacer/rehacer en la barra superior, historial independiente por estudio, diálogos nativos de Win32 para abrir/guardar mediante `ui.desktop`, atajos (`Ctrl+S`, `Ctrl+Shift+S`, `Ctrl+O`, `Ctrl+N`, `Ctrl+Z`, `Ctrl+Y`, `Esc`), barra de estado, diálogos modales, plantillas de arranque y conversión por lotes desde la CLI.
- Icono nativo de la aplicación (el logotipo cuadrado redondeado y transparente de Blood Office) incrustado como recurso de icono de Windows y aplicado en tiempo de ejecución a la ventana, la barra de tareas y el conmutador Alt+Tab.

---

## Descarga e inicio rápido

### Compilación preconstruida para Windows

1. Descarga **`blood-office-windows-x86_64.zip`** de la [última versión](https://github.com/saboorsarem/Blood-Office/releases/latest).
2. Opcionalmente, verifica contra `SHA256SUMS.txt` de la misma versión:

   ```powershell
   certutil -hashfile blood-office-windows-x86_64.zip SHA256
   ```

3. Extrae el archivo y ejecuta `blood-office.exe`. El paquete incluye `README.md`, `LICENSE`, `CHANGELOG.md` y documentos de ejemplo.

**Requisitos:** Windows 10/11 x86-64 con Direct3D 12 — sirve tanto una GPU de hardware como el adaptador de software WARP integrado.

---

## Interfaz de línea de comandos

```text
blood-office                           Iniciar la GUI (Writer)
blood-office --tab writer|calc|slides  Iniciar la GUI en un estudio concreto
blood-office slides --present          Entrar directamente en modo presentación
blood-office --convert <in> <out>      Convertir un documento (formato según la extensión)
blood-office --info <archivo>          Resumen del documento (títulos, hojas, diapositivas)
blood-office --merge <tpl> <csv> <dir> Combinar una plantilla con destinatarios CSV en .docx
blood-office --write-samples <dir>     Escribir archivos de ejemplo en todos los formatos
blood-office --version                 Imprimir información de la versión
blood-office --help                    Mostrar la ayuda
```

| Estudio | Entradas de conversión | Salidas de conversión |
|---|---|---|
| Writer | `.docx`, `.md`, `.markdown`, `.html`, `.htm`, `.txt`, `.bdoc` | `.docx`, `.pdf`, `.md`, `.txt`, `.bdoc` |
| Calc | `.xlsx`, `.csv`, `.tsv`, `.bsheet` | `.xlsx`, `.csv`, `.tsv`, `.bsheet` |
| Slides | `.pptx`, `.bslides` | `.pptx`, `.bslides` |

Códigos de salida: `0` éxito, `1` fallo de conversión o E/S, `2` uso inválido. Consulta la [Guía de usuario](../USER_GUIDE.md) para ejemplos y flujos de trabajo.

---

## Compilar desde el código fuente

El gestor de paquetes de Blood descarga `ui`, `ui.app`, `ui.desktop`, `zip` y `xml` desde `anomalyco/blood` en la etiqueta `v0.0.30` (`source: .Blood`, fijado en `package.lock`). `pdf` es una dependencia solo de pruebas usada para verificar los PDF exportados.

### Windows — Visual Studio C++ Build Tools (flujo estándar)

Abre un **símbolo del sistema x64 Native Tools para VS 2022** con Clang 16+ y `lld-link.exe` en el `PATH`:

```bat
blood pkg lock
blood check
blood lint src/
blood test --engine vm --all-reaching
blood build office.main -o blood-office.exe
blood-office.exe
```

### Windows — LLVM independiente + Windows SDK (sin CRT de Visual Studio)

Si tu máquina tiene Clang/LLVM y el Windows 10/11 SDK pero no los encabezados ni las bibliotecas de importación del CRT de MSVC, usa el arranque autocontenido en `build-support/win/` y `scripts/windows_toolchain.py`:

```sh
python scripts/windows_toolchain.py setup     # construir bibliotecas CRT de importación/arranque en .blood-win/crt-libs
python scripts/windows_toolchain.py check     # blood check --all-errors
python scripts/windows_toolchain.py lint src/
python scripts/windows_toolchain.py test      # blood test --engine vm --all-reaching
python scripts/windows_toolchain.py build     # office.main nativo -> .blood-win/blood-office.exe (+ arreglo PE TLS)
python scripts/windows_toolchain.py run -- --write-samples examples
```

El arranque proporciona shims de encabezados CRT (incluido un `intrin.h` que redirige al `immintrin.h` de Clang para que el `wchar.h` del SDK 26100 vea los tipos AVX2 sin los encabezados de ensamblado en línea de MSVC), un `mainCRTStartup` que ejecuta los inicializadores `.CRT$XCA`…`.CRT$XCZ`, un `__chkstk` real con sondeo de páginas, anclas TLS, un stub `wmemchr` para los puntos de llamada `dllimport` de ucrt 26100, bibliotecas de importación limpias generadas a partir de las exportaciones de las DLL del sistema y una corrección PE tras el enlazado que apunta `_tls_used` a los límites de la `.tls` enlazada. El script también instala los shims de encabezados dentro del árbol de recursos de Clang y compila un pequeño lanzador sin CRT (`scripts/cc_include_shim.c`) que los antepone vía `-I` antes del escaneo C de paquetes externos de Blood. CI en `windows-latest` usa esta misma ruta `python scripts/windows_toolchain.py build -o blood-office.exe`. Hay envoltorios de PowerShell en `scripts/build-windows.ps1` y `scripts/test-windows.ps1`. Consulta [docs/ARCHITECTURE.md](../ARCHITECTURE.md#5-windows-native-bootstrap) para la justificación técnica.

El icono del ejecutable y el ayudante de icono de ventana en tiempo de ejecución son parte del propio paquete: `package.blood` enlaza `assets/icon/blood-office.res.lib` (compilado desde `blood-office.rc` + `blood-office.ico`) y compila `build-support/icon/window_icon.c`. Tras cambiar el logotipo, regenera el ICO, el archivo de recursos y la marca web con `python scripts/build_icon_res.py --web`.

### macOS y Linux

Usa el flujo estándar de Blood (`blood pkg lock && blood test --engine vm --all-reaching && blood build office.main -o blood-office`) con los requisitos del `pkg/ui` original:

- **macOS 15+ Apple Silicon:** Xcode Command Line Tools 16.3+.
- **Linux x86-64:** Clang 19+, un controlador Vulkan, `wgpu-native` v29 y los paquetes de desarrollo de Wayland, XCB, xkbcommon, FreeType, HarfBuzz y Fontconfig.

Los diálogos nativos de archivos vía `ui.desktop` están implementados en Windows y macOS. En Linux, el `ui.desktop` original devuelve `Unsupported` para los diálogos, así que usa allí `--convert` y `--write-samples`.

---

## Pruebas y verificación

```sh
blood test --engine vm --all-reaching     # pruebas de modelos, roundtrip, fórmulas, códecs y estado
blood lint src/                           # análisis estático (código 0, sin avisos)
python scripts/validate_samples.py <dir>  # validación independiente de los archivos generados
```

Qué se verifica en cada push y pull request ([`.github/workflows/windows.yml`](../../.github/workflows/windows.yml)):

1. **Análisis estático:** `blood pkg lock`, `blood check` y `blood lint src/`.
2. **Suite de pruebas de la VM de Blood:** modelos de documentos, roundtrips de Markdown/CSV/JSON, deshacer/rehacer y transiciones de estado puras de la GUI, precedencia/funciones/ciclos/errores de fórmulas y roundtrips de codificación y decodificación de `.docx`/`.xlsx`/`.pptx`. Los bytes de los PDF exportados se analizan con el paquete `pdf` independiente de Blood.
3. **Compilación nativa de Windows:** se compila en `windows-latest` a través de la pila real de `ui` de Blood, se comprueba el recurso de icono incrustado y se ejercita con la prueba de humo de la CLI (`--version`, `--help`, `--write-samples`, conversiones y códigos de error).
4. **Comprobaciones de interoperabilidad independientes:** `scripts/validate_samples.py` abre los archivos generados y convertidos `.docx`, `.xlsx`, `.pptx`, `.pdf`, `.csv`, `.md` y JSON nativos con `python-docx`, `openpyxl`, `python-pptx` y `pypdf`, comprobando estilos, numeración, fórmulas, valores en caché, formatos numéricos, geometría de diapositivas y texto extraído.
5. **Comprobaciones visuales y de ventana:** capturas fuera de pantalla con `--headless-render` (las capturas anteriores) y una prueba del ciclo de vida Win32 que cubre la creación de la ventana, la captura con `PrintWindow` y una salida limpia con `WM_CLOSE`.

---

## Arquitectura

```text
src/
  main.blood           Punto de entrada: despacho CLI vs GUI nativa, capas de capacidades
  cli.blood            --convert, --info, --merge, --write-samples, --version, --help
  model.blood          Modelo de Writer, tablas, ayuda de Markdown/texto, colores hex
  calc_model.blood     Libros de Calc, celdas, referencias A1, reglas condicionales, ordenación
  formula.blood        Analizador/evaluador de fórmulas descendente recursivo + formateadores
  slides_model.blood   Modelo de presentación/diapositiva, diseños, temas
  opc.blood            Empaquetado ZIP, escape XML, ayudantes de metadatos OPC
  docx.blood           Exportador e importador OpenXML de .docx
  xlsx.blood           Exportador e importador OpenXML de .xlsx (cadenas compartidas, fórmulas, estilos)
  csvcodec.blood       Analizador y escritor CSV/TSV RFC 4180
  pptx.blood           Exportador e importador OpenXML de .pptx (DrawingML)
  pdfout.blood         Escritor PDF 1.4 (páginas, fuentes, xref)
  nativejson.blood     Códecs JSON .bdoc / .bsheet / .bslides
  app_state.blood      Estado, Msg, pilas de deshacer/rehacer, transiciones puras
  app_files.blood      Diálogos de archivo (ui.desktop) y apertura/guardado en disco
  gui_theme.blood      Tokens de diseño, estilos, ayudantes de la cinta
  gui_writer.blood     Cinta de Writer, esquema, lienzo A4, inspector
  gui_calc.blood       Cinta de Calc, barra de fórmulas, cuadrícula, pestañas de hoja
  gui_slides.blood     Cinta de Slides, miniaturas, lienzo 16:9, inspector, modo Presentar
  gui.blood            Shell de la app, modales, barra de estado, atajos, bucle de actualización
  win_icon.blood       Servicio WindowIcon: aplica el icono del exe a la ventana nativa al arrancar
assets/icon/           Origen del logotipo, .ico multiTamaño, .rc y recurso de icono compilado (.res.lib)
build-support/win/     Arranque CRT opcional y shims de encabezados para hosts Windows mínimos
build-support/icon/    Instalador portátil del icono de ventana en tiempo de ejecución (Win32 WM_SETICON)
scripts/               Herramientas de toolchain, compilación de iconos, validación y versiones
docs/                  Arquitectura, guía de usuario, matriz de compatibilidad, sitio del proyecto
examples/              Archivos de ejemplo generados por el propio Blood Office
```

La lógica pura, los códecs y las transiciones de estado no declaran `needs` de host, así que se ejecutan en la VM de Blood; la E/S se limita al shell (`gui.blood`, `app_files.blood`) y a la CLI. Lee [docs/ARCHITECTURE.md](../ARCHITECTURE.md) para ver diagramas de capas, detalles de las tuberías OOXML/PDF, el arranque TLS de Windows y las decisiones de diseño.

---

## Formatos compatibles

| Formato | Estudio | Importar | Exportar | Notas |
|---|---|---|---|---|
| `.docx` | Writer | Sí | Sí | Estilos, numeración, alineación, propiedades de run, propiedades básicas, tablas |
| `.pdf` | Writer | — | Sí | PDF 1.4, A4, fuentes Type1 Helvetica/Courier, texto extraíble, cuadrículas de tabla |
| `.md`, `.txt` | Writer | Sí | Sí | Títulos, citas, bloques de código, listas, énfasis, tablas de tubería |
| `.html`, `.htm` | Writer | Sí | — | Encabezados, párrafos, listas, citas y tablas se convierten al modelo de Writer |
| `.bdoc` | Writer | Sí | Sí | JSON nativo sin pérdidas |
| `.xlsx` | Calc | Sí | Sí | Cadenas compartidas, fórmulas con valores en caché, estilos, varias hojas |
| `.csv`, `.tsv` | Calc | Sí | Sí | Citado RFC 4180; la exportación escribe los valores evaluados de la hoja activa |
| `.bsheet` | Calc | Sí | Sí | JSON nativo sin pérdidas (incluye reglas de formato condicional) |
| `.pptx` | Slides | Sí | Sí | Patrón, diseño, tema, 16:9, formas de texto DrawingML |
| `.bslides` | Slides | Sí | Sí | JSON nativo sin pérdidas |

Los formatos binarios heredados (`.doc`, `.xls`, `.ppt`) y los archivos cifrados no están soportados. La matriz completa característica por característica está en [docs/COMPATIBILITY.md](../COMPATIBILITY.md).

---

## Documentación

| Documento | Contenido |
|---|---|
| [Guía de usuario](../USER_GUIDE.md) | Recorridos por los estudios, referencia de fórmulas, atajos, ejemplos de CLI, solución de problemas |
| [Arquitectura](../ARCHITECTURE.md) | Capas, mapa de módulos, tuberías OOXML/PDF, arranque de Windows, puntos de extensión |
| [Matriz de compatibilidad](../COMPATIBILITY.md) | Estado de importación/exportación/preservación de cada formato y característica |
| [Contribuir](../../CONTRIBUTING.md) | Configuración del desarrollo, convenciones de código, controles de calidad, proceso de versiones |
| [Registro de cambios](../../CHANGELOG.md) | Historial de versiones en formato Keep a Changelog |
| [Política de seguridad](../../SECURITY.md) | Versiones con soporte y reporte privado de vulnerabilidades |
| [Soporte](../../SUPPORT.md) | Dónde preguntar y reportar problemas |
| [Código de conducta](../../CODE_OF_CONDUCT.md) | Expectativas de la comunidad (Contributor Covenant 2.1) |

---

## Alcance y limitaciones

Blood Office es una aplicación nativa considerable, no un clon de Microsoft Office completo. Límites intencionales de los modelos y códecs actuales:

- **Writer:** el formato se guarda por párrafo (un estilo, indicadores de negrita/cursiva/subrayado, tamaño y color). Las imágenes flotantes, encabezados/pies de página, notas al pie, cambios registrados y fuentes incrustadas no hacen ida y vuelta; los runs en línea de archivos `.docx` externos se aplanan al importar.
- **Calc:** las fórmulas se evalúan por celda bajo demanda con un guardián de profundidad de ciclo; las referencias entre hojas, nombres definidos, tablas dinámicas, gráficos y macros no están implementados. Los anchos de columna son fijos en pantalla y las reglas de formato condicional se guardan en `.bsheet`, no aún en `.xlsx`.
- **Slides:** las diapositivas se estructuran en torno a marcadores de texto, notas del orador, fondos y acentos; las formas libres, los medios incrustados y las animaciones están fuera del alcance, y las notas del orador no se escriben en `.pptx`.
- **Plataforma:** Blood en sí es pre-alfa y `ui` en Windows es experimental aguas arriba (D3D12 + DirectWrite).

---

## Contribuir

Se aceptan issues y pull requests. Empieza por [CONTRIBUTING.md](../../CONTRIBUTING.md), usa los formularios de issues para reportes de errores y peticiones de funciones, y ejecuta los controles de calidad indicados allí antes de abrir un pull request. Los problemas de seguridad deben seguir [SECURITY.md](../../SECURITY.md).

## Star History

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="../assets/star-history-dark.png">
    <source media="(prefers-color-scheme: light)" srcset="../assets/star-history-light.png">
    <img src="../assets/star-history-dark.png" width="1200" alt="Blood Office GitHub star history">
  </picture>
</p>

---

## Licencia y créditos

[Licencia MIT](../../LICENSE).

Construido para el ecosistema del lenguaje [Blood](https://github.com/anomalyco/blood) (Blood es MIT, `anomalyco/blood`, compilador y paquetes `v0.0.30`). Usa los paquetes de ejecución oficiales de Blood `ui`, `ui.app`, `ui.desktop`, `zip` y `xml`, y el paquete `pdf` para la verificación de pruebas.
