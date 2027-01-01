<div align="center">

<img src="../../assets/icon/blood-office.png" width="120" height="120" alt="Blood Office simgesi">

# Blood Office

[![CI](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml/badge.svg?branch=main)](https://github.com/saboorsarem/Blood-Office/actions/workflows/windows.yml)
[![Release](../assets/badges/release.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Windows](../assets/badges/windows.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Linux](../assets/badges/linux.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![macOS](../assets/badges/macos.svg)](https://github.com/saboorsarem/Blood-Office/releases/latest)
[![Downloads](../assets/badges/downloads.svg)](https://github.com/saboorsarem/Blood-Office/releases)
[![yıldız](../assets/badges/stars.svg)](https://github.com/saboorsarem/Blood-Office/stargazers)
[![License: MIT](../assets/badges/license.svg)](../../LICENSE)
[![Blood 0.0.30](../assets/badges/blood.svg)](https://github.com/anomalyco/blood)
[![Project site](../assets/badges/site.svg)](https://saboorsarem.com)
[![Featured on blood.so](../assets/badges/bloodso.svg)](https://blood.so/)

**[Blood](https://github.com/anomalyco/blood) programlama diliyle yazılmış, yerel bir masaüstü ofis paketi — Writer, Calc ve Slides.**

</div>

## Dil

<a href="../../README.md">English</a> · <a href="README.es.md">Español</a> · <a href="README.pt.md">Português</a> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <strong>Türkçe</strong> · <a href="README.hu.md">Magyar</a> · <a href="README.prs.md">دری</a>

<p align="center">
  <a href="https://x.com/saborsarem"><img src="../assets/badges/x-follow-us.svg" alt="Bizi X'te takip edin"></a>
</p>

Blood Office, Blood'un kendi `ui` / `ui.app` / `ui.desktop` paketleri üzerinde (Windows'ta Win32 + Direct3D 12 + DirectWrite), tek bir GPU hızlandırmalı pencerenin içinde üç eksiksiz belge stüdyosunu çalıştırır. Belge modelleri, hesap tablosu formül motoru, OpenXML kodekleri, CSV/Markdown desteği ve PDF 1.4 yazıcısı saf Blood kaynak dosyalarıdır — uygulamada Electron yok, tarayıcı motoru yok, C# ya da Python çalışma zamanı yok.

> **Dil durumu:** Blood pre-alpha aşamasındadır. Blood Office, derleyiciyi ve paketleri `package.blood` ve `package.lock` içinde **`0.0.30`** olarak sabitler.


---

## İçindekiler

- [Ekran görüntüleri](#ekran-görüntüleri)
- [Stüdyolar](#stüdyolar)
- [İndirme ve hızlı başlangıç](#i̇ndirme-ve-hızlı-başlangıç)
- [Komut satırı arayüzü](#komut-satırı-arayüzü)
- [Kaynaktan derleme](#kaynaktan-derleme)
- [Test ve doğrulama](#test-ve-doğrulama)
- [Mimari](#mimari)
- [Biçim desteği](#biçim-desteği)
- [Belgelendirme](#belgelendirme)
- [Kapsam ve sınırlamalar](#kapsam-ve-sınırlamalar)
- [Katkıda bulunma](#katkıda-bulunma)
- [Star History](#star-history)
- [Lisans ve teşekkürler](#lisans-ve-teşekkürler)

---

## Ekran görüntüleri

Blood Office'in yerel Direct3D 12 + DirectWrite işlem hattıyla oluşturulmuştur (1440×900 pencere, 2× ölçek):

| Writer | Calc |
|---|---|
| ![Blood Office Writer](../screenshots/writer.png) | ![Blood Office Calc](../screenshots/calc.png) |

| Slides | Sunum modu |
|---|---|
| ![Blood Office Slides](../screenshots/slides.png) | ![Blood Office Sunum modu](../screenshots/present.png) |

---

## Stüdyolar

### Writer — `src/model.blood`, `src/docx.blood`, `src/pdfout.blood`

- Paragraf stilleri (Normal, Başlık, Alt Başlık, Başlık 1–3, Alıntı, Kod), hizalama (sol, orta, sağ, iki yana yay), kalın, italik, altı çizili, yazı tipi boyutu, metin renkleri, madde işaretli ve numaralı listeler.
- Doğrudan sayfa üzerinde düzenleme, belge ana hatları gezgini, bul ve değiştir, canlı kelime/karakter/paragraf/sayfa istatistikleri.
- Düzenlenebilir satır ve sütunları olan tablolar, bir başlık satırı anahtarı, hücre başına kalın ve hizalama ve hücre seçimi; gerçek Word tabloları olarak dışa aktarılır, PDF'te ızgaralar olarak işlenir ve Markdown boru tablolarıyla gidiş-dönüş yapar.
- Adlandırılmış stiller, numaralandırma tanımları, run özellikleri ve belge özellikleriyle **`.docx` (WordprocessingML)** okur ve yazar; ayrıca **Markdown**, düz metin, yerel **`.bdoc`** ve çok sayfalı **PDF 1.4** dışa aktarma (Helvetica/Courier Type1 yazı tipleri, WinAnsi kodlaması, xref tablosu, sayfa numaraları) sunar.

### Calc — `src/calc_model.blood`, `src/formula.blood`, `src/xlsx.blood`, `src/csvcodec.blood`

- Sayfa sekmeleriyle çok sayfalı çalışma kitapları (ekleme, yeniden adlandırma, kaldırma, geçiş), satır ekleme/silme, sayıya duyarlı sıralama, Otomatik Toplam, kalın, dolgular, hizalama ve beş sayı biçimi.
- Canlı sonuçlar sunan formül çubuğu, ok tuşlarıyla gezinme, tıklamayla seçim ve başvuruları (`A1`, `$B$2`), aralıkları, aritmetiği, `%`, karşılaştırmaları, `&` birleştirmeyi ve 30'dan fazla işlevi (`SUM`, `AVERAGE`, `IF`, `IFERROR`, `AND`, `OR`, `NOT`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `ROUND`, `MOD`, `POWER`, `SQRT`, `CONCAT`, `LEFT`, `RIGHT`, `MID`, `FIND`, `SEARCH`, `SUBSTITUTE`, `VALUE`, `ISNUMBER`, `ISTEXT`, …) kapsayan özyinelemeli inişli bir formül motoru; `#DIV/0!`, `#NAME?`, `#REF!`, `#CYCLE!`, `#NUM!` ve `#VALUE!` hata işlemeyle birlikte.
- Sütun başına koşullu biçimlendirme kuralları (bir sayıdan büyük / küçük / eşit, renk seçiciyle) değerlendirilmiş değerlerine göre eşleşen hücreleri vurgular; kurallar yerel `.bsheet` biçiminde saklanır.
- Paylaşılan dizeler, önbelleğe alınmış sonuçlu formül hücreleri, çok sayfalı parçalar ve stil gidiş-dönüşü (`numFmt`, hizalama, kalın) ile **`.xlsx` (SpreadsheetML)** okur ve yazar; ayrıca **CSV/TSV** (RFC 4180 tırnaklama, çok satırlı alanlar, BOM işleme) ve yerel **`.bsheet`**.

### Slides — `src/slides_model.blood`, `src/pptx.blood`

- Altı düzen (Başlık Slaydı, Başlık + İçerik, İki Sütun, Bölüm, Alıntı, Boş), beş tema ön ayarı, konuşmacı notları, ekleme/çoğaltma/silme/yeniden sıralama içeren slayt rayı ve 16:9 tuval üzerinde satır içi düzenleme.
- Klavyeyle gezinmeyi destekleyen tam ekran **Sunum** modu (`←` `→` `Enter` `PageUp` `PageDown` `Esc`).
- Slayt ana sayfası, düzen, tema, 16:9 slayt boyutu, DrawingML metin şekilleri ve madde işaretleri, kontrasta duyarlı renkler ve düz arka planlarla **`.pptx` (PresentationML)** okur ve yazar; ayrıca yerel **`.bslides`**.

### Ortak kabuk — `src/gui.blood`, `src/app_state.blood`, `src/app_files.blood`, `src/cli.blood`

- Üç belge de aynı anda açık kalır; Writer / Calc / Slides arasında geçiş, çalışmayı asla kaybetmez.
- Üst çubukta Geri Al / Yinele düğmeleri, stüdyo başına ayrı geri al/yinele geçmişi, `ui.desktop` üzerinden yerel Win32 Aç/Kaydet pencereleri, kısayollar (`Ctrl+S`, `Ctrl+Shift+S`, `Ctrl+O`, `Ctrl+N`, `Ctrl+Z`, `Ctrl+Y`, `Esc`), durum çubuğu, modal pencereler, başlangıç şablonları ve toplu CLI dönüşümü.
- Yerel uygulama simgesi (şeffaf, yuvarlatılmış köşeli Blood Office logosu), Windows simge kaynağı olarak gömülür ve çalışma zamanında pencereye, görev çubuğuna ve Alt+Tab değiştiricisine uygulanır.

---

## İndirme ve hızlı başlangıç

### Hazır Windows derlemesi

1. [En son sürümden](https://github.com/saboorsarem/Blood-Office/releases/latest) **`blood-office-windows-x86_64.zip`** dosyasını indirin.
2. İsterseniz bütünlüğünü aynı sürümdeki `SHA256SUMS.txt` dosyasıyla doğrulayın:

   ```powershell
   certutil -hashfile blood-office-windows-x86_64.zip SHA256
   ```

3. Arşivi çıkarın ve `blood-office.exe` dosyasını çalıştırın. Paket; `README.md`, `LICENSE`, `CHANGELOG.md` ve örnek belgeleri içerir.

**Gereksinimler:** Direct3D 12 içeren Windows 10/11 x86-64 — donanımsal bir GPU ya da yerleşik WARP yazılım bağdaştırıcısı; her ikisi de çalışır.

---

## Komut satırı arayüzü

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

| Stüdyo | Dönüştürme girdileri | Dönüştürme çıktıları |
|---|---|---|
| Writer | `.docx`, `.md`, `.markdown`, `.txt`, `.bdoc` | `.docx`, `.pdf`, `.md`, `.txt`, `.bdoc` |
| Calc | `.xlsx`, `.csv`, `.tsv`, `.bsheet` | `.xlsx`, `.csv`, `.tsv`, `.bsheet` |
| Slides | `.pptx`, `.bslides` | `.pptx`, `.bslides` |

Çıkış kodları: `0` başarı, `1` dönüşüm ya da G/Ç hatası, `2` geçersiz kullanım. Örnekler ve iş akışları için [Kullanıcı Kılavuzu](../USER_GUIDE.md) belgesine bakın.

---

## Kaynaktan derleme

Blood'un paket yöneticisi; `ui`, `ui.app`, `ui.desktop`, `zip` ve `xml` paketlerini `anomalyco/blood` deposundan `v0.0.30` etiketiyle çeker (`source: .Blood`, `package.lock` içinde kilitli). `pdf`, dışa aktarılan PDF'lerin çapraz kontrolü için kullanılan, yalnızca test amaçlı bir bağımlılıktır.

### Windows — Visual Studio C++ Build Tools (standart akış)

Clang 16+ ve `lld-link.exe` `PATH` üzerinde olacak şekilde bir **x64 Native Tools Command Prompt for VS 2022** açın:

```bat
blood pkg lock
blood check
blood lint src/
blood test --engine vm --all-reaching
blood build office.main -o blood-office.exe
blood-office.exe
```

### Windows — bağımsız LLVM + Windows SDK (Visual Studio CRT'siz)

Makinenizde Clang/LLVM ve Windows 10/11 SDK var ancak MSVC CRT başlıkları ya da içe aktarma kitaplıkları yoksa, `build-support/win/` içindeki kendi kendine yeten önyükleyiciyi ve `scripts/windows_toolchain.py` dosyasını kullanın:

```sh
python scripts/windows_toolchain.py setup     # build CRT import/startup libs into .blood-win/crt-libs
python scripts/windows_toolchain.py check     # blood check --all-errors
python scripts/windows_toolchain.py lint src/
python scripts/windows_toolchain.py test      # blood test --engine vm --all-reaching
python scripts/windows_toolchain.py build     # native office.main -> .blood-win/blood-office.exe (+ PE TLS fixup)
python scripts/windows_toolchain.py run -- --write-samples examples
```

Önyükleyici; CRT başlık shim'leri (MSVC'nin satır içi asm başlıkları olmadan SDK 26100'un `wchar.h`'ının AVX2 türlerini görmesi için Clang'ın kendi `immintrin.h`'ine yönlendiren bir `intrin.h` dahil), `.CRT$XCA`…`.CRT$XCZ` başlatıcılarını çalıştıran bir `mainCRTStartup`, gerçek sayfa yoklaması yapan bir `__chkstk`, TLS çıtaları, ucrt 26100 `dllimport` çağrı noktaları için bir `wmemchr` taslağı, sistem DLL dışa aktarımlarından üretilen temiz içe aktarma kitaplıkları ve `_tls_used`'ı bağlanan `.tls` sınırlarına yönlendiren bağlama sonrası bir PE düzeltmesi sağlar. Betik ayrıca başlık shim'lerini Clang'ın resource include ağacının içine kurar ve Blood'un harici paket C taramasından önce bunları `-I` ile öne ekleyen küçük, CRT'siz bir başlatıcı (`scripts/cc_include_shim.c`) derler. `windows-latest` üzerindeki CI da aynı `python scripts/windows_toolchain.py build -o blood-office.exe` yolunu kullanır. PowerShell sarmalayıcıları `scripts/build-windows.ps1` ve `scripts/test-windows.ps1` olarak mevcuttur. Teknik gerekçe için [docs/ARCHITECTURE.md](../../docs/ARCHITECTURE.md#5-windows-native-bootstrap) belgesine bakın.

Çalıştırılabilir dosyanın simgesi ve çalışma zamanı pencere simgesi yardımcısı paketin kendisinin parçasıdır: `package.blood`, `assets/icon/blood-office.res.lib` dosyasını bağlar (`blood-office.rc` + `blood-office.ico` kaynaklarından derlenir) ve `build-support/icon/window_icon.c` dosyasını derler. Logoyu değiştirdikten sonra ICO'yu, kaynak dosyasını ve web markasını `python scripts/build_icon_res.py --web` ile yeniden üretin.

### macOS ve Linux

Standart Blood akışını (`blood pkg lock && blood test --engine vm --all-reaching && blood build office.main -o blood-office`) upstream `pkg/ui` gereksinimleriyle kullanın:

- **macOS 15+ Apple Silicon:** Xcode Command Line Tools 16.3+.
- **Linux x86-64:** Clang 19+, bir Vulkan sürücüsü, `wgpu-native` v29 ve Wayland, XCB, xkbcommon, FreeType, HarfBuzz ile Fontconfig için geliştirme paketleri.

`ui.desktop` üzerinden açılan yerel dosya pencereleri Windows ve macOS üzerinde uygulanmıştır. Linux'ta upstream `ui.desktop`, pencereler için `Unsupported` döndürür; bu nedenle orada `--convert` ve `--write-samples` kullanın.

---

## Test ve doğrulama

```sh
blood test --engine vm --all-reaching     # 30 unit, roundtrip, formula, codec, and state tests
blood lint src/                           # static lint (exit 0, no warnings)
python scripts/validate_samples.py <dir>  # independent parser validation of generated files
```

Her push ve pull request'te doğrulananlar ([`.github/workflows/windows.yml`](../../.github/workflows/windows.yml)):

1. **Statik analiz:** `blood pkg lock`, `blood check` ve `blood lint src/`.
2. **Blood VM test paketi (30 test):** belge modelleri, Markdown/CSV/JSON gidiş-dönüşleri, geri al/yinele ve saf GUI durum geçişleri, formül önceliği/işlevler/döngüler/hata işleme ile `.docx`/`.xlsx`/`.pptx` kodla→kod çöz gidiş-dönüşleri. Dışa aktarılan PDF baytları, Blood'un bağımsız `pdf` paketiyle ayrıştırılır.
3. **Yerel Windows derlemesi:** Blood'un gerçek `ui` yığını üzerinden `windows-latest` üzerinde derlenir, gömülü simge kaynağı açısından denetlenir ve CLI duman testiyle (`--version`, `--help`, `--write-samples`, dönüşümler ve hata çıkış kodları) denenir.
4. **Bağımsız birlikte çalışabilirlik kontrolleri:** `scripts/validate_samples.py`; üretilen ve dönüştürülen `.docx`, `.xlsx`, `.pptx`, `.pdf`, `.csv`, `.md` ve yerel JSON dosyalarını `python-docx`, `openpyxl`, `python-pptx` ve `pypdf` ile açar; stilleri, numaralandırmayı, formülleri, önbelleğe alınmış değerleri, sayı biçimlerini, slayt geometrisini ve ayıklanan metni doğrular.
5. **Görsel ve pencere kontrolleri:** ekran dışı `--headless-render` yakalamaları (yukarıdaki ekran görüntüleri) ile pencere oluşturma, `PrintWindow` yakalama ve temiz `WM_CLOSE` çıkışını kapsayan bir Win32 yaşam döngüsü testi.

---

## Mimari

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

Saf mantık, kodekler ve durum geçişleri herhangi bir host `needs` bildirmez; bu nedenle Blood'un VM motorunda çalışır. G/Ç, kabuğa (`gui.blood`, `app_files.blood`) ve CLI'a sınırlıdır. Katman diyagramları, OOXML/PDF işlem hattı ayrıntıları, Windows TLS önyükleyicisi ve tasarım dengeleri için [docs/ARCHITECTURE.md](../../docs/ARCHITECTURE.md) belgesini okuyun.

---

## Biçim desteği

| Biçim | Stüdyo | İçe aktarma | Dışa aktarma | Notlar |
|---|---|---|---|---|
| `.docx` | Writer | Evet | Evet | Stiller, numaralandırma, hizalama, run özellikleri, çekirdek özellikler, tablolar |
| `.pdf` | Writer | — | Evet | PDF 1.4, A4, Helvetica/Courier Type1 yazı tipleri, ayıklanabilir metin, tablo ızgaraları |
| `.md`, `.txt` | Writer | Evet | Evet | Başlıklar, alıntılar, kod blokları, listeler, vurgu işaretleri, boru tabloları |
| `.html`, `.htm` | Writer | Evet | — | Başlıklar, paragraflar, listeler, alıntılar, varlıklar ve tablolar Writer içeriğine dönüşür |
| `.bdoc` | Writer | Evet | Evet | Kayıpsız yerel JSON |
| `.xlsx` | Calc | Evet | Evet | Paylaşılan dizeler, önbelleğe alınmış değerli formüller, stiller, birden çok sayfa |
| `.csv`, `.tsv` | Calc | Evet | Evet | RFC 4180 tırnaklama; dışa aktarma, etkin sayfanın hesaplanmış değerlerini yazar |
| `.bsheet` | Calc | Evet | Evet | Kayıpsız yerel JSON |
| `.pptx` | Slides | Evet | Evet | Ana slayt, düzen, tema, 16:9, DrawingML metin şekilleri |
| `.bslides` | Slides | Evet | Evet | Kayıpsız yerel JSON |

Eski ikili biçimler (`.doc`, `.xls`, `.ppt`) ve şifreli arşivler desteklenmez. Özellik özellik tam matris [docs/COMPATIBILITY.md](../COMPATIBILITY.md) belgesinde yer alır.

---

## Belgelendirme

| Belge | İçerik |
|---|---|
| [Kullanıcı Kılavuzu](../USER_GUIDE.md) | Stüdyo turları, formül başvurusu, kısayollar, CLI örnekleri, sorun giderme |
| [Mimari](../ARCHITECTURE.md) | Katmanlar, modül haritası, OOXML/PDF işlem hatları, Windows önyükleyicisi, genişletme noktaları |
| [Uyumluluk Matrisi](../COMPATIBILITY.md) | Her biçim ve özellik için içe/dışa aktarma ve koruma durumu |
| [Katkı Rehberi](../../CONTRIBUTING.md) | Geliştirme kurulumu, kodlama ilkeleri, kalite kapıları, sürüm süreci |
| [Değişiklik Günlüğü](../../CHANGELOG.md) | Keep a Changelog biçiminde sürüm geçmişi |
| [Güvenlik Politikası](../../SECURITY.md) | Desteklenen sürümler ve gizli güvenlik açığı bildirimi |
| [Destek](../../SUPPORT.md) | Soru sorulabilecek ve sorun bildirilebilecek yerler |
| [Davranış Kuralları](../../CODE_OF_CONDUCT.md) | Topluluk beklentileri (Contributor Covenant 2.1) |

---

## Kapsam ve sınırlamalar

Blood Office, özellik bakımından eksiksiz bir Microsoft Office klonu değil, kapsamlı bir yerel uygulamadır. Mevcut modellerin ve kodeklerin bilinçli sınırları:

- **Writer:** biçimlendirme paragraf başına saklanır (tek stil, kalın/italik/altı çizili bayrağı, boyut ve renk); tablolar hücre başına tek kalın/hizalama bayrağı saklar. Yüzen görseller, üstbilgiler/altbilgiler, dipnotlar, değişiklik izleme ve gömülü yazı tipleri gidiş-dönüş olarak korunmaz; harici `.docx` dosyalarındaki satır içi run'lar içe aktarım sırasında düzleştirilir.
- **Calc:** formüller hücre başına, döngü derinliği korumasıyla talep üzerine değerlendirilir; koşullu biçimlendirme kuralları yerel `.bsheet` biçiminde saklanır, henüz `.xlsx` dışa aktarmalarında değil. Sayfalar arası başvurular, tanımlı adlar, özet tablolar, grafikler ve makrolar uygulanmamıştır. Sütun genişlikleri ekranda sabittir.
- **Slides:** slaytlar metin yer tutucuları, konuşmacı notları, arka planlar ve vurgular çevresinde yapılandırılır; serbest biçimli şekiller, gömülü medya ve animasyonlar kapsam dışıdır ve konuşmacı notları `.pptx` içine yazılmaz.
- **Platform:** Blood'un kendisi pre-alpha'dır ve Windows'ta `ui`, upstream tarafında deneyseldir (D3D12 + DirectWrite).

---

## Katkıda bulunma

Issue'lar ve pull request'ler memnuniyetle karşılanır. [CONTRIBUTING.md](../../CONTRIBUTING.md) ile başlayın; hata raporları ve özellik istekleri için issue formlarını kullanın ve bir pull request açmadan önce orada listelenen kalite kapılarını çalıştırın. Güvenlik konuları [SECURITY.md](../../SECURITY.md) belgesini izlemelidir.

## Star History

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="../assets/star-history-dark.png">
    <source media="(prefers-color-scheme: light)" srcset="../assets/star-history-light.png">
    <img src="../assets/star-history-dark.png" width="1200" alt="Blood Office GitHub star history">
  </picture>
</p>

---

## Lisans ve teşekkürler

[MIT Lisansı](../../LICENSE).

[Blood](https://github.com/anomalyco/blood) dil ekosistemi için geliştirilmiştir (Blood MIT lisanslıdır, `anomalyco/blood`, derleyici ve paketler `v0.0.30`). Blood'un resmi `ui`, `ui.app`, `ui.desktop`, `zip` ve `xml` çalışma zamanı paketlerini ve test doğrulaması için `pdf` paketini kullanır.
