<div align="center">

<img src="../../assets/icon/blood-office.png" width="120" height="120" alt="ไอคอน Blood Office">

# Blood Office

[![CI](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml/badge.svg?branch=main)](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml)
[![Release](../assets/badges/release.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Windows](../assets/badges/windows.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Linux](../assets/badges/linux.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![macOS](../assets/badges/macos.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Downloads](../assets/badges/downloads.svg)](https://github.com/saboorsarem/Blood-Office/releases)
[![ดาว](../assets/badges/stars.svg)](https://github.com/saboorsarem/Blood-Office/stargazers)
[![License: MIT](../assets/badges/license.svg)](../../LICENSE)
[![Blood 0.0.30](../assets/badges/blood.svg)](https://github.com/anomalyco/blood)
[![Project site](../assets/badges/site.svg)](https://saboorsarem.com)
[![Featured on blood.so](../assets/badges/bloodso.svg)](https://blood.so/)

**ชุดโปรแกรมสำนักงานบนเดสก์ท็อปแบบเนทีฟ — Writer, Calc และ Slides — เขียนด้วยภาษาโปรแกรม [Blood](https://github.com/anomalyco/blood)**

</div>

## ภาษา

<a href="../../README.md">English</a> · <a href="README.es.md">Español</a> · <a href="README.pt.md">Português</a> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <strong>ไทย</strong> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a> · <a href="README.prs.md">دری</a>

<p align="center">
  <a href="https://x.com/saborsarem"><img src="../assets/badges/x-follow-us.svg" alt="ติดตามเราบน X"></a>
</p>

Blood Office รันสตูดิโอเอกสารครบวงจรสามแห่งไว้ภายในหน้าต่างเดียวที่เร่งด้วย GPU บนแพ็กเกจ `ui` / `ui.app` / `ui.desktop` ของ Blood เอง (Win32 + Direct3D 12 + DirectWrite บน Windows) โมเดลเอกสาร เอนจินสูตรของสเปรดชีต ตัวแปลงรหัส OpenXML การรองรับ CSV/Markdown และตัวเขียน PDF 1.4 เป็นไฟล์ซอร์สโค้ด Blood ล้วน ๆ — ไม่มี Electron ไม่มีเอนจินเบราว์เซอร์ และไม่มีรันไทม์ C# หรือ Python ในตัวแอป

> **สถานะภาษา:** Blood ยังอยู่ในช่วง pre-alpha Blood Office ล็อกคอมไพเลอร์และแพ็กเกจไว้ที่เวอร์ชัน **`0.0.30`** ใน `package.blood` และ `package.lock`


---

## สารบัญ

- [ภาพหน้าจอ](#ภาพหน้าจอ)
- [สตูดิโอ](#สตูดิโอ)
- [ดาวน์โหลดและเริ่มต้นอย่างรวดเร็ว](#ดาวน์โหลดและเริ่มต้นอย่างรวดเร็ว)
- [อินเทอร์เฟซบรรทัดคำสั่ง](#อินเทอร์เฟซบรรทัดคำสั่ง)
- [การคอมไพล์จากซอร์สโค้ด](#การคอมไพล์จากซอร์สโค้ด)
- [การทดสอบและการตรวจสอบ](#การทดสอบและการตรวจสอบ)
- [สถาปัตยกรรม](#สถาปัตยกรรม)
- [การรองรับรูปแบบไฟล์](#การรองรับรูปแบบไฟล์)
- [เอกสารประกอบ](#เอกสารประกอบ)
- [ขอบเขตและข้อจำกัด](#ขอบเขตและข้อจำกัด)
- [การมีส่วนร่วม](#การมีส่วนร่วม)
- [Star History](#star-history)
- [สัญญาอนุญาตและเครดิต](#สัญญาอนุญาตและเครดิต)

---

## ภาพหน้าจอ

เรนเดอร์ด้วยไปป์ไลน์ Direct3D 12 + DirectWrite แบบเนทีฟของ Blood Office (หน้าต่าง 1440×900, สเกล 2×):

| Writer | Calc |
|---|---|
| ![Blood Office Writer](../screenshots/writer.png) | ![Blood Office Calc](../screenshots/calc.png) |

| Slides | โหมดนำเสนอ |
|---|---|
| ![Blood Office Slides](../screenshots/slides.png) | ![Blood Office โหมดนำเสนอ](../screenshots/present.png) |

---

## สตูดิโอ

### Writer — `src/model.blood`, `src/docx.blood`, `src/pdfout.blood`

- สไตล์ย่อหน้า (ปกติ, ชื่อเรื่อง, ชื่อเรื่องรอง, หัวเรื่อง 1–3, คำอ้างอิง, โค้ด), การจัดวาง (ชิดซ้าย, กึ่งกลาง, ชิดขวา, ชิดขอบสองด้าน), ตัวหนา, ตัวเอียง, ขีดเส้นใต้, ขนาดฟอนต์, สีข้อความ และรายการแบบหัวข้อย่อยและแบบมีหมายเลข
- การแก้ไขบนหน้ากระดาษโดยตรง, ตัวนำทางโครงร่างเอกสาร, ค้นหาและแทนที่ และสถิติคำ/อักขระ/ย่อหน้า/หน้าแบบเรียลไทม์
- ตารางที่มีแถวและคอลัมน์แก้ไขได้, ตัวสลับแถวหัวตาราง, ตัวหนาและการจัดวางรายเซลล์ และการเลือกเซลล์, ส่งออกเป็นตาราง Word จริง, เรนเดร์เป็นกริดใน PDF และไปกลับผ่านตารางไปป์ของ Markdown
- อ่านและเขียน **`.docx` (WordprocessingML)** พร้อมสไตล์ที่มีชื่อ, นิยามการใส่หมายเลข, คุณสมบัติ run และคุณสมบัติเอกสาร; รวมถึง **Markdown**, ข้อความล้วน, **`.bdoc`** แบบเนทีฟ และการส่งออก **PDF 1.4** หลายหน้า (ฟอนต์ Helvetica/Courier Type1, การเข้ารหัส WinAnsi, ตาราง xref, เลขหน้า)

### Calc — `src/calc_model.blood`, `src/formula.blood`, `src/xlsx.blood`, `src/csvcodec.blood`

- สมุดงานหลายแผ่นงานพร้อมแท็บแผ่นงาน (เพิ่ม, เปลี่ยนชื่อ, ลบ, สลับ), การแทรก/ลบแถว, การเรียงลำดับที่คำนึงถึงค่าตัวเลข, ผลรวมอัตโนมัติ, ตัวหนา, สีเติม, การจัดวาง และรูปแบบตัวเลข 5 แบบ
- แถบสูตรที่แสดงผลลัพธ์แบบเรียลไทม์, การนำทางด้วยปุ่มลูกศร, การเลือกด้วยการคลิก และเอนจินสูตรแบบ recursive-descent ที่ครอบคลุมการอ้างอิง (`A1`, `$B$2`), ช่วงข้อมูล, การคำนวณเลขคณิต, `%`, การเปรียบเทียบ, การเชื่อมสตริงด้วย `&` และฟังก์ชันมากกว่า 30 ตัว (`SUM`, `AVERAGE`, `IF`, `IFERROR`, `AND`, `OR`, `NOT`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `ROUND`, `MOD`, `POWER`, `SQRT`, `CONCAT`, `LEFT`, `RIGHT`, `MID`, `FIND`, `SEARCH`, `SUBSTITUTE`, `VALUE`, `ISNUMBER`, `ISTEXT`, …) พร้อมการจัดการข้อผิดพลาด `#DIV/0!`, `#NAME?`, `#REF!`, `#CYCLE!`, `#NUM!` และ `#VALUE!`
- กฎการจัดรูปแบบเงื่อนไขรายคอลัมน์ (มากกว่า / น้อยกว่า / เท่ากับตัวเลข พร้อมตัวเลือกสี) ที่ไฮไลต์เซลล์ที่ตรงกันจากค่าที่ประเมินแล้ว, กฎถูกเก็บไว้ในรูปแบบ `.bsheet` แบบเนทีฟ
- อ่านและเขียน **`.xlsx` (SpreadsheetML)** พร้อม shared strings, เซลล์สูตรที่มีผลลัพธ์แบบแคช, ส่วนประกอบหลายแผ่นงาน และการไปกลับของสไตล์ (`numFmt`, การจัดวาง, ตัวหนา); รวมถึง **CSV/TSV** (การใส่เครื่องหมายอัญประกาศแบบ RFC 4180, ฟิลด์หลายบรรทัด, การจัดการ BOM) และ **`.bsheet`** แบบเนทีฟ

### Slides — `src/slides_model.blood`, `src/pptx.blood`

- เลย์เอาต์ 6 แบบ (สไลด์ชื่อเรื่อง, ชื่อเรื่อง + เนื้อหา, สองคอลัมน์, ส่วน, คำอ้างอิง, ว่าง), ชุดธีมสำเร็จ 5 แบบ, โน้ตผู้บรรยาย, รางสไลด์ที่แทรก/ทำซ้ำ/ลบ/จัดลำดับใหม่ได้ และการแก้ไขแบบอินไลน์บนผืนผ้าใบ 16:9
- โหมด**นำเสนอ**แบบเต็มหน้าจอพร้อมการนำทางด้วยคีย์บอร์ด (`←` `→` `Enter` `PageUp` `PageDown` `Esc`)
- อ่านและเขียน **`.pptx` (PresentationML)** พร้อมสไลด์มาสเตอร์, เลย์เอาต์, ธีม, ขนาดสไลด์ 16:9, รูปทรงข้อความและหัวข้อย่อยแบบ DrawingML, สีที่คำนึงถึงคอนทราสต์ และพื้นหลังสีทึบ; รวมถึง **`.bslides`** แบบเนทีฟ

### เชลล์ที่ใช้ร่วมกัน — `src/gui.blood`, `src/app_state.blood`, `src/app_files.blood`, `src/cli.blood`

- เอกสารทั้งสามเปิดค้างไว้พร้อมกันได้ การสลับระหว่าง Writer / Calc / Slides จะไม่ทำให้งานที่ทำไว้สูญหาย
- ปุ่มเลิกทำ / ทำซ้ำในแถบด้านบน, ประวัติเลิกทำ/ทำซ้ำแยกกันตามสตูดิโอ, กล่องโต้ตอบเปิด/บันทึกแบบเนทีฟของ Win32 ผ่าน `ui.desktop`, ปุ่มลัด (`Ctrl+S`, `Ctrl+Shift+S`, `Ctrl+O`, `Ctrl+N`, `Ctrl+Z`, `Ctrl+Y`, `Esc`), แถบสถานะ, กล่องโต้ตอบแบบโมดัล, เทมเพลตเริ่มต้น และการแปลงไฟล์แบบกลุ่มผ่าน CLI
- ไอคอนแอปพลิเคชันแบบเนทีฟ (โลโก้ Blood Office สี่เหลี่ยมมุมมนโปร่งแสง) ถูกฝังเป็นทรัพยากรไอคอนของ Windows และนำไปใช้กับหน้าต่าง, แถบงาน และตัวสลับ Alt+Tab ขณะรันไทม์

---

## ดาวน์โหลดและเริ่มต้นอย่างรวดเร็ว

### บิลด์ Windows สำเร็จรูป

1. ดาวน์โหลด **`blood-office-windows-x86_64.zip`** จาก [รีลีสล่าสุด](https://github.com/saboorsarem/Blood-Office/releases/latest)
2. ถ้าต้องการ ให้ตรวจสอบความถูกต้องกับ `SHA256SUMS.txt` จากรีลิสเดียวกัน:

   ```powershell
   certutil -hashfile blood-office-windows-x86_64.zip SHA256
   ```

3. แตกไฟล์เก็บถาวรแล้วรัน `blood-office.exe` แพ็กเกจมาพร้อม `README.md`, `LICENSE`, `CHANGELOG.md` และเอกสารตัวอย่าง

**ข้อกำหนด:** Windows 10/11 x86-64 ที่มี Direct3D 12 — ใช้ได้ทั้ง GPU แบบฮาร์ดแวร์และตัวปรับซอฟต์แวร์ WARP ที่มีในตัว

---

## อินเทอร์เฟซบรรทัดคำสั่ง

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

| สตูดิโอ | อินพุตการแปลง | เอาต์พุตการแปลง |
|---|---|---|
| Writer | `.docx`, `.md`, `.markdown`, `.txt`, `.bdoc` | `.docx`, `.pdf`, `.md`, `.txt`, `.bdoc` |
| Calc | `.xlsx`, `.csv`, `.tsv`, `.bsheet` | `.xlsx`, `.csv`, `.tsv`, `.bsheet` |
| Slides | `.pptx`, `.bslides` | `.pptx`, `.bslides` |

รหัสการออก: `0` สำเร็จ, `1` การแปลงหรือ I/O ล้มเหลว, `2` การใช้งานไม่ถูกต้อง ดูตัวอย่างและเวิร์กโฟลว์ได้ที่ [คู่มือผู้ใช้](../USER_GUIDE.md)

---

## การคอมไพล์จากซอร์สโค้ด

ตัวจัดการแพ็กเกจของ Blood จะดึง `ui`, `ui.app`, `ui.desktop`, `zip` และ `xml` จาก `anomalyco/blood` ที่แท็ก `v0.0.30` (`source: .Blood`, ล็อกไว้ใน `package.lock`) ส่วน `pdf` เป็น dependency สำหรับการทดสอบเท่านั้น ใช้สำหรับตรวจสอบไฟล์ PDF ที่ส่งออกแบบข้ามเครื่องมือ

### Windows — Visual Studio C++ Build Tools (วิธีมาตรฐาน)

เปิด **x64 Native Tools Command Prompt for VS 2022** ที่มี Clang 16+ และ `lld-link.exe` อยู่บน `PATH`:

```bat
blood pkg lock
blood check
blood lint src/
blood test --engine vm --all-reaching
blood build office.main -o blood-office.exe
blood-office.exe
```

### Windows — LLVM แบบแยกอิสระ + Windows SDK (ไม่มี CRT ของ Visual Studio)

หากเครื่องของคุณมี Clang/LLVM และ Windows 10/11 SDK แต่ไม่มีเฮดเดอร์หรือไลบรารีการนำเข้าของ MSVC CRT ให้ใช้บูตสแตรปแบบพึ่งตัวเองได้ใน `build-support/win/` ร่วมกับ `scripts/windows_toolchain.py`:

```sh
python scripts/windows_toolchain.py setup     # build CRT import/startup libs into .blood-win/crt-libs
python scripts/windows_toolchain.py check     # blood check --all-errors
python scripts/windows_toolchain.py lint src/
python scripts/windows_toolchain.py test      # blood test --engine vm --all-reaching
python scripts/windows_toolchain.py build     # native office.main -> .blood-win/blood-office.exe (+ PE TLS fixup)
python scripts/windows_toolchain.py run -- --write-samples examples
```

บูตสแตรปนี้จัดเตรียมเฮดเดอร์ชิมของ CRT ให้ (รวมถึง `intrin.h` ที่ส่งต่อไปยัง `immintrin.h` ของ Clang เอง เพื่อให้ `wchar.h` ของ SDK 26100 เห็นประเภท AVX2 ได้โดยไม่ต้องมีเฮดเดอร์ inline-asm ของ MSVC), `mainCRTStartup` ที่รันตัวเริ่มต้น `.CRT$XCA`…`.CRT$XCZ`, `__chkstk` แบบตรวจสอบหน้าเมมโมรีจริง, จุดยึด TLS, สตับ `wmemchr` สำหรับจุดเรียก `dllimport` ของ ucrt 26100, ไลบรารีการนำเข้าที่สะอาดซึ่งสร้างจากเอกซ์พอร์ตของ DLL ระบบ และการแก้ไข PE หลังลิงก์ที่ชี้ `_tls_used` ไปยังขอบเขต `.tls` ที่ลิงก์ไว้ สคริปต์ยังติดตั้งเฮดเดอร์ชิมไว้ในโครงสร้าง resource include ของ Clang และบิลด์ตัวเรียกขนาดเล็กที่ปราศจาก CRT (`scripts/cc_include_shim.c`) ซึ่งเติมชิมเหล่านี้ไว้หน้ารายการผ่าน `-I` ก่อนการสแกน C ของแพ็กเกจภายนอกของ Blood โดย CI บน `windows-latest` ใช้เส้นทาง `python scripts/windows_toolchain.py build -o blood-office.exe` เดียวกันนี้ มีตัวห่อ PowerShell เป็น `scripts/build-windows.ps1` และ `scripts/test-windows.ps1` ดูเหตุผลเชิงเทคนิคได้ที่ [docs/ARCHITECTURE.md](../../docs/ARCHITECTURE.md#5-windows-native-bootstrap)

ไอคอนของไฟล์ปฏิบัติการและตัวช่วยตั้งไอคอนหน้าต่างขณะรันไทม์เป็นส่วนหนึ่งของแพ็กเกจเอง: `package.blood` ลิงก์ `assets/icon/blood-office.res.lib` (คอมไพล์จาก `blood-office.rc` + `blood-office.ico`) และคอมไพล์ `build-support/icon/window_icon.c` หลังจากเปลี่ยนโลโก้ ให้สร้าง ICO, ไฟล์รีซอร์ส และแบรนดิ้งบนเว็บใหม่ด้วย `python scripts/build_icon_res.py --web`

### macOS และ Linux

ใช้ขั้นตอนมาตรฐานของ Blood (`blood pkg lock && blood test --engine vm --all-reaching && blood build office.main -o blood-office`) พร้อมข้อกำหนดของ `pkg/ui` ต้นทาง:

- **macOS 15+ Apple Silicon:** Xcode Command Line Tools 16.3+.
- **Linux x86-64:** Clang 19+, ไดรเวอร์ Vulkan, `wgpu-native` v29 และแพ็กเกจพัฒนาสำหรับ Wayland, XCB, xkbcommon, FreeType, HarfBuzz และ Fontconfig

กล่องโต้ตอบไฟล์แบบเนทีฟผ่าน `ui.desktop` ถูกนำไปใช้บน Windows และ macOS แล้ว บน Linux `ui.desktop` ต้นทางจะคืนค่า `Unsupported` สำหรับกล่องโต้ตอบ จึงต้องใช้ `--convert` และ `--write-samples` ที่นั่น

---

## การทดสอบและการตรวจสอบ

```sh
blood test --engine vm --all-reaching     # 30 unit, roundtrip, formula, codec, and state tests
blood lint src/                           # static lint (exit 0, no warnings)
python scripts/validate_samples.py <dir>  # independent parser validation of generated files
```

สิ่งที่ได้รับการตรวจสอบทุกครั้งที่มีการ push และ pull request ([`.github/workflows/windows.yml`](../../.github/workflows/windows.yml)):

1. **การวิเคราะห์แบบ static:** `blood pkg lock`, `blood check` และ `blood lint src/`
2. **ชุดทดสอบ Blood VM (30 การทดสอบ):** โมเดลเอกสาร, การไปกลับ Markdown/CSV/JSON, การเลิกทำ/ทำซ้ำและการเปลี่ยนสถานะ GUI แบบบริสุทธิ์, ลำดับความสำคัญ/ฟังก์ชัน/วงรอบ/การจัดการข้อผิดพลาดของสูตร และการไปกลับ encode→decode ของ `.docx`/`.xlsx`/`.pptx` ไบต์ PDF ที่ส่งออกจะถูกแยกวิเคราะห์ด้วยแพ็กเกจ `pdf` อิสระของ Blood
3. **บิลด์ Windows แบบเนทีฟ:** คอมไพล์บน `windows-latest` ผ่านสแตก `ui` จริงของ Blood, ตรวจว่ามีทรัพยากรไอคอนฝังอยู่ และทดสอบด้วย CLI smoke test (`--version`, `--help`, `--write-samples`, การแปลงไฟล์ และรหัสการออกเมื่อผิดพลาด)
4. **การตรวจสอบการใช้ร่วมกันได้แบบอิสระ:** `scripts/validate_samples.py` เปิดไฟล์ `.docx`, `.xlsx`, `.pptx`, `.pdf`, `.csv`, `.md` และ JSON แบบเนทีฟที่สร้างและแปลงแล้วด้วย `python-docx`, `openpyxl`, `python-pptx` และ `pypdf` เพื่อยืนยันสไตล์, การใส่หมายเลข, สูตร, ค่าแคช, รูปแบบตัวเลข, เรขาคณิตของสไลด์ และข้อความที่ดึงได้
5. **การตรวจสอบภาพและหน้าต่าง:** การจับภาพ `--headless-render` นอกหน้าจอ (ภาพหน้าจอด้านบน) และการทดสอบวงจรชีวิต Win32 ที่ครอบคลุมการสร้างหน้าต่าง, การจับภาพด้วย `PrintWindow` และการออกอย่างสะอาดด้วย `WM_CLOSE`

---

## สถาปัตยกรรม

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

ตรรกะล้วน, ตัวแปลงรหัส และการเปลี่ยนสถานะไม่ประกาศ `needs` ของโฮสต์เลย จึงทำงานบนเอนจิน VM ของ Blood ส่วน I/O ถูกจำกัดอยู่ที่เชลล์ (`gui.blood`, `app_files.blood`) และ CLI อ่าน [docs/ARCHITECTURE.md](../../docs/ARCHITECTURE.md) เพื่อดูไดอะแกรมเลเยอร์, รายละเอียดไปป์ไลน์ OOXML/PDF, บูตสแตรป TLS ของ Windows และการถ่วงดุลการออกแบบ

---

## การรองรับรูปแบบไฟล์

| รูปแบบ | สตูดิโอ | นำเข้า | ส่งออก | หมายเหตุ |
|---|---|---|---|---|
| `.docx` | Writer | ใช่ | ใช่ | สไตล์, การใส่หมายเลข, การจัดวาง, คุณสมบัติ run, คุณสมบัติแกนหลัก, ตาราง |
| `.pdf` | Writer | — | ใช่ | PDF 1.4, A4, ฟอนต์ Helvetica/Courier Type1, ข้อความที่ดึงออกได้, กริดตาราง |
| `.md`, `.txt` | Writer | ใช่ | ใช่ | หัวเรื่อง, คำอ้างอิง, โค้ดบล็อก, รายการ, เครื่องหมายเน้นข้อความ, ตารางไปป์ |
| `.html`, `.htm` | Writer | ใช่ | — | หัวเรื่อง, ย่อหน้า, รายการ, คำอ้างอิง, เอนทิตี และตาราง กลายเป็นเนื้อหา Writer |
| `.bdoc` | Writer | ใช่ | ใช่ | JSON เนทีฟแบบไม่สูญเสียข้อมูล |
| `.xlsx` | Calc | ใช่ | ใช่ | shared strings, สูตรพร้อมค่าแคช, สไตล์, หลายแผ่นงาน |
| `.csv`, `.tsv` | Calc | ใช่ | ใช่ | การใส่เครื่องหมายอัญประกาศแบบ RFC 4180; การส่งออกจะเขียนค่าที่ประเมินแล้วของแผ่นงานที่ใช้งานอยู่ |
| `.bsheet` | Calc | ใช่ | ใช่ | JSON เนทีฟแบบไม่สูญเสียข้อมูล |
| `.pptx` | Slides | ใช่ | ใช่ | มาสเตอร์, เลย์เอาต์, ธีม, 16:9, รูปทรงข้อความ DrawingML |
| `.bslides` | Slides | ใช่ | ใช่ | JSON เนทีฟแบบไม่สูญเสียข้อมูล |

รูปแบบไบนารีดั้งเดิม (`.doc`, `.xls`, `.ppt`) และไฟล์เก็บถาวรที่เข้ารหัสยังไม่ได้รับการรองรับ ตารางเปรียบเทียบรายฟีเจอร์ฉบับเต็มอยู่ที่ [docs/COMPATIBILITY.md](../COMPATIBILITY.md)

---

## เอกสารประกอบ

| เอกสาร | เนื้อหา |
|---|---|
| [คู่มือผู้ใช้](../USER_GUIDE.md) | ทัวร์สตูดิโอ, ข้อมูลอ้างอิงสูตร, ปุ่มลัด, ตัวอย่าง CLI, การแก้ปัญหา |
| [สถาปัตยกรรม](../ARCHITECTURE.md) | เลเยอร์, แผนผังโมดูล, ไปป์ไลน์ OOXML/PDF, บูตสแตรป Windows, จุดต่อยอด |
| [ตารางความเข้ากันได้](../COMPATIBILITY.md) | สถานะการนำเข้า/ส่งออก/การเก็บรักษาของทุกรูปแบบและฟีเจอร์ |
| [แนวทางการมีส่วนร่วม](../../CONTRIBUTING.md) | การตั้งค่าสำหรับพัฒนา, ข้อตกลงการเขียนโค้ด, ด่านคุณภาพ, กระบวนการออกรีลิส |
| [บันทึกการเปลี่ยนแปลง](../../CHANGELOG.md) | ประวัติรีลิสในรูปแบบ Keep a Changelog |
| [นโยบายความปลอดภัย](../../SECURITY.md) | เวอร์ชันที่รองรับและการรายงานช่องโหว่แบบส่วนตัว |
| [การสนับสนุน](../../SUPPORT.md) | ช่องทางสำหรับถามคำถามและรายงานปัญหา |
| [จรรยาบรรณ](../../CODE_OF_CONDUCT.md) | ความคาดหวังของชุมชน (Contributor Covenant 2.1) |

---

## ขอบเขตและข้อจำกัด

Blood Office เป็นแอปแบบเนทีฟที่มีขนาดใหญ่พอสมควร ไม่ใช่โคลน Microsoft Office ที่ครบทุกฟีเจอร์ ขอบเขตที่ตั้งใจไว้ของโมเดลและตัวแปลงรหัสปัจจุบันมีดังนี้:

- **Writer:** การจัดรูปแบบถูกเก็บที่ระดับย่อหน้า (หนึ่งสไตล์, แฟล็กตัวหนา/ตัวเอียง/ขีดเส้นใต้, ขนาด และสี), ตารางเก็บแฟล็กตัวหนา/การจัดวางหนึ่งชุดต่อเซลล์, รูปภาพลอยตัว, ส่วนหัว/ส่วนท้าย, เชิงอรรถ, การติดตามการเปลี่ยนแปลง และฟอนต์ฝังตัวจะไม่ถูกเก็บแบบไปกลับ, run แบบอินไลน์จากไฟล์ `.docx` ภายนอกจะถูกทำให้แบนราบขณะนำเข้า
- **Calc:** สูตรจะถูกประเมินรายเซลล์เมื่อต้องการพร้อมตัวป้องกันความลึกของวงรอบ, กฎการจัดรูปแบบเงื่อนไขถูกเก็บในรูปแบบ `.bsheet` แบบเนทีฟ ยังไม่รวมในการส่งออก `.xlsx`, การอ้างอิงข้ามแผ่นงาน, ชื่อที่นิยามไว้, ตารางหมุน, แผนภูมิ และมาโครยังไม่ถูกนำไปใช้ ความกว้างคอลัมน์คงที่บนหน้าจอ
- **Slides:** สไลด์ถูกจัดโครงสร้างรอบตัวยึดตำแหน่งข้อความ, โน้ตผู้บรรยาย, พื้นหลัง และสีเน้น, รูปทรงอิสระ, สื่อฝังตัว และแอนิเมชันอยู่นอกขอบเขต และโน้ตผู้บรรยายจะไม่ถูกเขียนลง `.pptx`
- **Platform:** ตัว Blood เองยังเป็น pre-alpha และ `ui` บน Windows ยังเป็นของต้นทางในเชิงทดลอง (D3D12 + DirectWrite)

---

## การมีส่วนร่วม

ยินดีรับ issue และ pull request เริ่มต้นที่ [CONTRIBUTING.md](../../CONTRIBUTING.md), ใช้ฟอร์ม issue สำหรับรายงานบั๊กและคำขอฟีเจอร์ และรันด่านคุณภาพที่ระบุไว้ที่นั่นก่อนเปิด pull request ประเด็นด้านความปลอดภัยควรปฏิบัติตาม [SECURITY.md](../../SECURITY.md)

## Star History

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="../assets/star-history-dark.png">
    <source media="(prefers-color-scheme: light)" srcset="../assets/star-history-light.png">
    <img src="../assets/star-history-dark.png" width="1200" alt="Blood Office GitHub star history">
  </picture>
</p>

---

## สัญญาอนุญาตและเครดิต

[สัญญาอนุญาต MIT](../../LICENSE).

สร้างขึ้นเพื่อระบบนิเวศของภาษา [Blood](https://github.com/anomalyco/blood) (Blood อยู่ภายใต้สัญญาอนุญาต MIT, `anomalyco/blood`, คอมไพเลอร์และแพ็กเกจ `v0.0.30`) ใช้แพ็กเกจรันไทม์อย่างเป็นทางการของ Blood ได้แก่ `ui`, `ui.app`, `ui.desktop`, `zip` และ `xml` และใช้แพ็กเกจ `pdf` สำหรับการตรวจสอบการทดสอบ
