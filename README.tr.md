<img src="https://raw.githubusercontent.com/atg06/atg-docdiff/main/docs/logo.svg" alt="ATG DocDiff" height="64">

<div align="center">

# ATG DocDiff

**Excel, Word ve PowerPoint için `git diff`. Değişiklikleri, yapay zekâ ajanlarının yaptıkları da dahil, incelemek için tasarlandı.**

Excel dosyalarını hücre hücre karşılaştırır ve formülleri anlar. Birleştirmeden önce sizi uyarır: formülün üzerine elle yazılmış bir sayı, yeni bir `#REF!`, gizlenmiş bir sayfa ya da formüle gömülmüş bir katsayı.

[English](README.md) · [Türkçe](README.tr.md)

<img src="https://raw.githubusercontent.com/atg06/atg-docdiff/main/docs/demo-tr.svg" alt="docdiff iki bütçe dosyasını karşılaştırıyor" width="100%">

</div>

## Neden?

Office dosyaları aslında zip arşividir, bu yüzden `git diff` yalnızca *"Binary files differ"* der. Metne çeviren araçlar var, ama bir tabloda her hücreyi ayrı bir satır olarak basarlar. Asıl önemli olanı incelemeyi yapan kişi kendisi bulmak zorunda kalır: `D5`'teki formül `3375` sayısıyla değiştirilmiş. Bugün aynı görünür, yarın sessizce yanlış hesaplar.

Yapay zekâ ajanları tablolarınızı, sözleşmelerinizi ve sunumlarınızı düzenlemeye başladıkça bu daha da önemli hale geliyor. **Tam olarak neyin değiştiğini** saniyeler içinde görmeniz ve zarar verecek değişikliklerde uyarılmanız gerekiyor.

## Neler var?

| | |
|---|---|
| 📊 **Excel** | Değer ve formüllerle birlikte hücre bazlı karşılaştırma. Her değişiklik `value`, `formula`, `formula→value`, `value→formula`, `added`, `removed` ya da `recalculated` olarak etiketlenir. 5.000 satıra kopyalanmış bir formül değişikliği **tek satırda** gösterilir. Eklenen ve silinen satırlar **ve sütunlar** hizalanır (`1 row(s) inserted at 5`, `1 column(s) inserted at D`), formül referansları Excel'deki gibi kayar. Ayrıca içerikten algılanan sayfa yeniden adlandırmaları, gizli sayfalar, satır ve sütunlar, tanımlı adlar, birleştirilmiş hücreler, tablolar, yorumlar, veri doğrulama, koşullu biçimlendirme ve grafik başlıkları, seri adları ile aralıkları izlenir. `--formatting` sayı biçimi, kalın/italik, yazı rengi ve dolgu değişikliklerini de ekler (varsayılan kapalı). |
| ⚠️ **Risk uyarıları** | Şu durumları işaretler: sabit değerle ezilmiş formül, yeni hata değeri (`#DIV/0!`, `#N/A`…), yeni `#REF!` (formülde ya da tanımlı adda), formüle gömülmüş yeni sayı, başka dosyaya yeni bağlantı, gizlenmiş sayfa veya gizlenmiş satır/sütun, verisi olan bir sayfanın silinmesi, kaldırılan bir veri doğrulama kuralı, kabul edilmemiş izlenen değişiklikler ve **eklenen ya da değişen makro projesi** (`.xlsm`, `.docm`, `.pptm`). |
| 📝 **Word** | Başlıklar, listeler (madde ve numaralı listeler ayrılır), tablolar, dipnotlar, yorumlar, üst ve alt bilgiler (`Header (default)` gibi tipine göre adlanır), bağlantılar, SmartArt metni, görsellerin alternatif metinleri ve form alanları (onay kutuları, açılır listeler). Alternatif metni aynı kalan ama içeriği değişen görseller de bildirilir. Farklar **kelime düzeyinde** vurgulanır. İzlenen değişiklikler CriticMarkup biçiminde `{++eklenen++}` / `{--silinen--}` olarak görünür; üst/alt bilgi ve notların içinde de. |
| 📽️ **PowerPoint** | Slaytlar sunum sırasıyla gelir: başlıklar, girintisiyle birlikte maddeler, tablolar, SmartArt metni, grafik değişiklikleri, değişen görseller ve konuşmacı notları. Gizli slaytlar işaretlenir. Slayt eklemek ya da silmek yalnızca o slaytı değişmiş gösterir. |
| 🔗 **Etki** | Değişen her giriş hücresi için, onu okuyan formülleri listeler; başka sayfalardaki formüller ve bir sonraki seviye dahil. Örnek: `Etki: Budget!B3 → D3; ardından: D10`. Her çıktı biçiminde gösterilir, JSON'da `impacts` alanında yer alır. |
| 🌐 **Diller** | İngilizce ve Türkçe. Sistem diline göre otomatik seçilir, ya da `--lang tr` / `DOCDIFF_LANG=tr` ile belirlenir. JSON anahtarları İngilizce kalır. |
| 🔧 **git** | `git diff`, `git log -p` ve `git show` okunur çıktı verir; her bölüm başlığında sayfa veya slayt adı yazar. `git difftool -t docdiff` tam anlamsal farkı gösterir. |
| 🤖 **GitHub Action** | Her PR için tek bir yorum yazar ve her push'ta onu günceller. İş özeti de oluşturur. İsterseniz uyarı çıktığında kontrolü başarısız sayar. Raporun dilini `lang` girdisiyle seçebilirsiniz. |
| 🧠 **MCP sunucusu** | Yapay zekâ ajanları (Claude Code, Claude Desktop, Cursor…) Office dosyalarını okuyabilir ve commit'ten önce **kendi yaptıkları değişiklikleri kontrol edebilir**. |
| 📤 **Çıktı** | Renkli terminal çıktısı, Markdown, JSON ya da tek dosyalık HTML rapor. HTML rapor değişiklik türüne göre süzülebilir, bölümleri daraltılabilir ve içinde arama yapılabilir; JavaScript kapalıyken de rapor eksiksiz görünür. |
| 🔒 **Güvenli tasarım** | Saf Python standart kütüphanesiyle yazıldı, **sıfır bağımlılık**. Zip bombası, XML entity saldırıları ve terminal kaçış kodu / bidi ("Trojan Source") hilelerine karşı korumalıdır. Makro çalıştırmaz, dosyalarını asla değiştirmez ve internetsiz çalışır. |

**Windows, macOS ve Linux**'ta çalışır.

## Kurulum

```bash
pipx install atg-docdiff          # veya: pip install atg-docdiff
pip install git+https://github.com/atg06/atg-docdiff   # GitHub'daki son sürüm
```

Her GitHub sürümüne, sürüm iş akışı tarafından üretilen bir Windows `docdiff.exe` de eklenir. Bu dosya henüz bir Windows runner'ında doğrulanmadı; ilk sürüm bunu doğrulayana kadar "doğrulanmamış" sayın.

## Kullanım

```bash
docdiff eski.xlsx yeni.xlsx                 # terminalde karşılaştırma
docdiff eski.xlsx yeni.xlsx --lang tr       # aynı rapor Türkçe
docdiff eski.xlsx yeni.xlsx --formatting    # sayı biçimi, kalın, yazı rengi ve dolgu farklarını da göster
docdiff eski.docx yeni.docx -f html --open  # tarayıcıda görsel rapor
docdiff eski.pptx yeni.pptx -f md           # Markdown (PR, iş kaydı vb.)
docdiff eski.xlsx yeni.xlsx -f json         # betikler için
docdiff show butce.xlsx                     # dosyanın tamamı okunur metin olarak
```

Dil sırasıyla `--lang en|tr`, `DOCDIFF_LANG` ortam değişkeni ve sistem dilinden seçilir. `docdiff show` dosyanın kendi içeriğini yazdırır; etiketleri İngilizce kalır.

Çıkış kodları: `0` = fark yok, `1` = fark var, `2` = hata. `--fail-on-warning` eklerseniz araç **kapı** gibi çalışır: yalnızca risk uyarısı varsa `1` döner, sıradan düzenlemeler geçer.

### Riskli düzenlemeleri commit'ten önce durdurun

```bash
docdiff check butce.xlsx sozlesme.docx   # HEAD ile karşılaştırır, yalnızca uyarıda 1 döner
```

[pre-commit](https://pre-commit.com) ile:

```yaml
repos:
  - repo: https://github.com/atg06/atg-docdiff
    rev: v1.0.0
    hooks:
      - id: docdiff-check
```

## git entegrasyonu

```bash
docdiff git install            # bu depo için (.gitattributes'a yazar)
docdiff git install --global   # bu bilgisayardaki tüm depolar için
docdiff git install --private  # .gitattributes'a dokunmadan, yalnızca bu depo için
```

Hücre bazlı görünüm ve uyarılar için `git difftool -y -t docdiff -- butce.xlsx` komutunu çalıştırın. `docdiff git status` neyin ayarlı olduğunu gösterir, `docdiff git uninstall [--global]` yalnızca kendi eklediklerini kaldırır. Kurulumu iki kez çalıştırmak güvenlidir.

Git LFS: `docdiff check`, `docdiff ci` ve MCP `office_git_diff`, LFS'te tutulan Office dosyalarının gerçek içeriğini okur (git'in clean/smudge filtreleri uygulanır), işaretçi dosyasını değil.

## GitHub Action

Bu dosyayı `.github/workflows/office-review.yml` olarak kaydedin:

```yaml
name: Office file review
on:
  pull_request:
    paths: ["**/*.xlsx", "**/*.xlsm", "**/*.docx", "**/*.pptx"]
permissions:
  contents: read
  pull-requests: write
jobs:
  docdiff:
    runs-on: ubuntu-latest
    steps:
      - uses: actions/checkout@v4
        with: { fetch-depth: 0 }
      - uses: atg06/atg-docdiff@v1
        with:
          fail-on-warning: "false"   # "true" riskli tablo düzenlemelerinin birleşmesini engeller
          lang: "tr"                 # rapor dili: en (varsayılan) veya tr
```

Action, pull request'e **tek** bir yorum yazar ve her push'ta onu günceller (sonraki bir push Office değişikliklerini kaldırırsa yorum bunu söyler). Yorumda önce uyarılar, sonra her çalışma kitabı için hücre değişiklikleri tablosu ve her belge için fark yer alır. Okunamayan dosyalar listelenir; `fail-on-warning` açıksa başarısızlık sayılırlar. Fork'lardan gelen pull request'lerde token salt okunurdur, bu yüzden rapor iş özetine yazılır. Action kendi sanal ortamına kurulur ve iş akışınızdaki diğer adımların Python'unu değiştirmez.

Aynı raporu yerelde de alabilirsiniz:

```bash
docdiff ci --base origin/main --format text   # main'e göre değişen her şey; commit edilmemişler ve yeni dosyalar dahil
```

## Yapay zekâ ajanları için (MCP)

`docdiff mcp`, üç araçla salt okunur bir [MCP](https://modelcontextprotocol.io) sunucusu başlatır:

| Araç | Ne yapar |
|---|---|
| `office_read` | Dosyayı yapılandırılmış metin olarak okur: formüllü hücreler, paragraflar ve tablolar, slaytlar ve notlar. Argüman: `lang` (`en` veya `tr`) |
| `office_diff` | İki dosyanın anlamsal farkını verir. Argümanlar: `formatting` (boolean, varsayılan `false`), `lang` (`en` veya `tr`) |
| `office_git_diff` | Diskteki dosyayı bir git sürümüyle (varsayılan `HEAD`) karşılaştırır; ajan kendi düzenlemesini doğrulayabilir. Argümanlar: `formatting`, `lang` |

**Claude Code**

```bash
claude mcp add docdiff -- docdiff mcp
```

**Claude Desktop / Cursor**: `claude_desktop_config.json` veya `.cursor/mcp.json` dosyasına şunu ekleyin:

```json
{ "mcpServers": { "docdiff": { "command": "docdiff", "args": ["mcp"] } } }
```

(`docdiff` uygulamanın PATH'inde değilse `"command": "python", "args": ["-m", "docdiff", "mcp"]` kullanın.)

İpucu: ajan talimatlarınıza şunu ekleyin: *"Bir Office dosyasını düzenledikten sonra `office_git_diff` çağır ve uyarıları incele."*

## Python API

```python
import docdiff

eski, yeni = docdiff.load("v1.xlsx"), docdiff.load("v2.xlsx")
sonuc = docdiff.diff_documents(eski, yeni)
for u in sonuc.warnings:
    print(u.code, u.where)        # ör. formula-overwritten ['Budget!D5']
```

`docdiff a.xlsx b.xlsx -f json` aynı veriyi verir; her hücre değişikliği için `old_formula` / `old_value` / `new_formula` / `new_value` alanlarıyla.

## Nasıl çalışır

* Her `.xlsx/.docx/.pptx` dosyası XML parçalarından oluşan bir zip arşividir. docdiff bunları yalnızca standart kütüphaneyle okur. Büyük sayfalar akış olarak ayrıştırılır; *transitional* ve *strict* OOXML desteklenir.
* **Paylaşılan formüller.** Excel, aşağı kopyalanan bir formülü yalnızca bir kez saklar. docdiff her kopyayı, Excel'in yaptığı gibi bağıl referansları kaydırarak açar. Test paketinde 400 rastgele formül, openpyxl'in bağımsız çeviricisiyle karşılaştırılır.
* **Gruplama.** Formüller konumdan bağımsız (R1C1) biçimde karşılaştırılır; `=B2*C2 … =B500*C500` "aynı formül" sayılır ve tek satıra toplanır.
* Formüllerin yanında gösterilen değerler, dosya kaydedildiğinde Excel veya LibreOffice'in önbelleğe aldığı sonuçlardır. docdiff formülleri asla çalıştırmaz.

## Güvenlik

Office dosyaları e-postadan, web'den ve yapay zekâ ajanlarından geldiği için **güvenilmeyen girdi** sayılır:

* Herhangi bir DTD veya entity bildirimi, asıl ayrıştırmadan önce reddedilir. Bu iş için aynı expat kütüphanesinin ayrı bir geçişi kullanılır; hiçbir kodlama hilesi bildirimi gizleyemez. "Billion laughs" ve XXE saldırılarını engeller; gerçek Office dosyalarında böyle bildirimler bulunmaz.
* Bellek sınırlıdır ama sabit değildir: XML akış olarak okunur, boş satırlar okunduktan sonra serbest bırakılır, diğer parçalar boyut ve öğe sayısıyla sınırlanır. Karşılaştırma için kullanılan hücre modeli bellekte tutulur, bu yüzden bellek hücre sayısıyla birlikte artar (bkz. Performans). Yinelenen parça adları reddedilir.
* Zip sınırları uygulanır: parça sayısı, parça boyutu, toplam boyut ve sıkıştırma oranı. Boyutlar **okuma sırasında** denetlenir, çünkü zip başlığındaki boyut yalan söyleyebilir.
* Makro çalıştırılmaz, harici bağlantılar izlenmez, dosyalarınızın yanına hiçbir şey yazılmaz ve ağa çıkılmaz. Tek istisna, isteğe bağlı `ci --comment` komutudur; bu komut GitHub API'sine bağlanır.
* Makrolar yalnızca raporlanır: eklenen ya da değişen bir makro projesi `macros-changed` uyarısı üretir. Rapor yalnızca modül adlarını ve projenin hash'ini gösterir; VBA kodu asla görüntülenmez.
* İçerik gösterilir, asla uygulanmaz: kontrol karakterleri (terminal kaçış dizileri) ve bidi geçersiz kılmaları `<U+001B>`, `<U+202E>` olarak gösterilir; bir hücrenin içindeki satır sonu, raporda ya da `git diff` çıktısında sahte bir satır oluşturamaz.
* Markdown çıktısında HTML ve `$` matematik ifadeleri ile `@bahsetmeler` etkisizleştirilir; `<script>` ya da `@everyone` yazan bir hücre PR yorumuna bir şey enjekte edemez. Bot yalnızca kendi yorumunu günceller. HTML raporda sıkı bir Content-Security-Policy uygulanır. Raporun tek betiği, süzme ve arama kodudur; SHA-256 özetiyle izinlidir ve dışarıdan hiçbir şey yüklenmez.

## Performans

v1.1 ile yapılan ölçümde, her biri 200.000 hücre (20.000 satır × 10 sütun, 60.000 formül) içeren iki çalışma kitabının karşılaştırması ortanca **~3,0 saniye** (aralık 2,96–3,28 sn, 5 çalıştırma) ve toplam yaklaşık **210 MB** bellek kullandı. Ölçüm 2 vCPU'lu bir Linux makinede, Python 3.13 ile yapıldı; tüm özellikler ve güvenlik kontrolleri açıktı. Tipik çalışma kitapları bir saniyenin çok altında biter. QA ölçümleri: 100.000 satırlık bir sayfaya sütun eklemek yaklaşık **14 sn** ve **760 MB**; 1M hücre yaklaşık **15 sn** ve **900 MB** kullandı.

Bellek kullanımı hücre sayısıyla birlikte artar, çünkü karşılaştırma hücre modelini bellekte tutar. Bir QA ölçümünde **1 milyon hücreli** bir çalışma kitabı yaklaşık **900 MB** bellek ve yaklaşık **15 sn** kullandı.

## Sınırlamalar

* `.xls/.doc/.ppt` (eski ikili formatlar) ve parola korumalı dosyalar desteklenmez. Önce yeni formata dönüştürün.
* **Pivot tablolar** karşılaştırılmaz; iç yapıları yok sayılır.
* **VBA kodu** asla gösterilmez. Yalnızca modül adları ve makro projesinin hash'i raporlanır.
* Hücre biçimi farkları yalnızca `--formatting` ile raporlanır (varsayılan kapalı; yeniden kaydedilen dosyalarda gürültü olmasın diye).
* Grafik karşılaştırması başlık, seri adı, aralık ve önbellekteki değerleri kapsar; grafiğin görünümünü karşılaştırmaz.
* `docdiff show` çıktısında etiketler İngilizce kalır.
* git'in kendi bölüm başlığı, bölümün *üstündeki* en yakın sayfa/slayt satırını gösterir; bölüm bir başlık satırıyla başlıyorsa git bir önceki başlığı adlandırabilir. `git difftool -t docdiff` her zaman doğru adı gösterir.
* Formül hücrelerinde gösterilen değerler, dosyayı en son kaydeden uygulamanın önbelleğe aldığı sonuçlardır. Bir araç formülleri hesaplamadan yazdıysa sonuç gösterilmez.

## Geliştirme

```bash
git clone https://github.com/atg06/atg-docdiff && cd atg-docdiff
pip install -e ".[test]"
pytest
python scripts/make_examples.py   # examples/ klasörünü yeniden üretir (LibreOffice gerekir)
```

Katkılar memnuniyetle karşılanır. Bkz. [CONTRIBUTING.md](CONTRIBUTING.md).

## Lisans

Apache-2.0 © atg06
