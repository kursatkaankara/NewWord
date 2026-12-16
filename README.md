# NewWord

NewWord, macOS için yazılmış **açık kaynak, Microsoft Word benzeri bir kelime işlemcidir**.
İki hedefi vardır:

1. Word'ün açabildiği belgeleri açmak ve kaydedebilmek.
2. Word için yazılmış **VBA makrolarını Word'deki davranışla çalıştırmak**.

Electron, TypeScript ve ProseMirror ile yazılmıştır. MIT lisanslıdır.

> Durum: 0.1.0, erken sürüm. Temel işlevler ve makro çalıştırma testlerle doğrulanmıştır.
> Word ile birebir aynı olmayan noktalar aşağıdaki [Bilinen sınırlamalar](#bilinen-sınırlamalar)
> bölümünde açıkça listelenmiştir.

## Özellikler

- **Şerit (ribbon) arayüzü:** Giriş, Ekle, Düzen, Başvurular, Gözden Geçir, Görünüm ve Geliştirici sekmeleri.
- **Sayfa görünümü:** gerçek sayfalara bölünür. Web ve taslak görünümleri de vardır.
- **Yakınlaştırma:** durum çubuğunda sayfa ve sözcük sayısı gösterilir.
- **Karakter ve paragraf biçimlendirme:** yazı tipi, boyut, kalın/italik/altı çizili, renk, vurgulama, hizalama, girinti, satır aralığı, sekmeler.
- **Stiller:** stil galerisi ve stil uygulama.
- **Listeler:** madde işaretli, numaralı ve çok düzeyli listeler.
- **Tablolar:** ekleme, satır/sütun işlemleri, hücre birleştirme.
- **Diğer içerik:**
  - resimler;
  - üst ve alt bilgiler (kenar boşluğuna çift tıklayarak düzenlenir);
  - dipnot ve son notlar;
  - yer imleri ve köprüler;
  - alanlar (PAGE, NUMPAGES, DATE, FILENAME…) ve içindekiler tablosu;
  - bölüm ve sayfa sonları.
- **Bul / Değiştir, Git:** büyük/küçük harf, tam sözcük ve joker karakter seçenekleriyle.
- **Sayfa yapısı:** kâğıt boyutu, yön, kenar boşlukları, sütunlar.
- **Yazdırma ve PDF'e aktarma:** ekrandaki sayfa düzeniyle yapılır.
- **Birden çok belge:** sekmeler halinde açılır. Son kullanılan dosyalar listesi tutulur.
- **Dil:** arayüz Türkçe ve İngilizcedir; sistem diline göre seçilir.
- **Makro geliştirme ortamı:**
  - VBA Düzenleyicisi (VBE): proje ağacı, sözdizimi renklendirme;
  - F5 ile çalıştırma, hata satırının vurgulanması;
  - Hemen (Immediate) penceresi;
  - Makrolar iletişim kutusu.

## Dosya biçimleri

| Biçim | Açma | Kaydetme |
|---|:---:|:---:|
| Word belgesi / şablonu (`.docx`, `.docm`, `.dotx`, `.dotm`) | ✓ | ✓ |
| Strict Open XML (`.docx`) | ✓ | — (Transitional olarak kaydedilir) |
| Parola korumalı Word belgesi (`.docx` Agile/Standard, `.doc` RC4) | ✓ (parola sorulur) | — |
| Word 97–2003 (`.doc`, `.dot`) | ✓ | ✓ (*) |
| Word 6.0 / Word 95 (`.doc`) | ✓ | — |
| RTF (`.rtf`) | ✓ | ✓ |
| OpenDocument (`.odt`, `.fodt`) | ✓ | ✓ (`.odt`) |
| Web sayfası (`.htm`, `.html`, filtrelenmiş HTML) | ✓ | ✓ |
| Tek dosya web sayfası (`.mht`, `.mhtml`) | ✓ | ✓ |
| Word XML (2003 XML ve Flat OPC `.xml`) | ✓ | ✓ |
| Düz metin (`.txt`, kodlama seçimiyle) | ✓ | ✓ |
| PDF (`.pdf`) | ✓ (metin, biçim ve resimler düzenlenebilir belgeye dönüştürülür) | ✓ |

(*) `.doc` olarak kaydetme, Word'ün sorunsuz açtığı RTF içerik yazar. Bu yüzden VBA makroları `.doc` içinde
saklanmaz. Makrolu belgeler için `.docm`, makrolu şablonlar için `.dotm` kullanın. NewWord, makroların
kaybolacağı bir biçimde kaydederken Word gibi uyarır.

`.doc` dosyalarındaki VBA projeleri okunur. Belge `.docm` olarak kaydedildiğinde makrolar korunur.

## Makro desteği

NewWord, VBA dilini yorumlayan kendi motoruna sahiptir. Word'ün nesne modelini (object model) de sağlar.
Makrolar belgelerin içindeki VBA projelerinden (MS-OVBA) okunur ve aynı biçimde geri yazılır.

### Dil

- `Sub`, `Function` ve `Property Get/Let/Set` yordamları.
- Modül ve sınıf modülleri: `New`, `Set`, `Is`, `TypeOf`.
- Tür tanımları: `Type`, `Enum`, `Const`.
- Diziler: `ReDim Preserve` ve çok boyutlu diziler.
- `ParamArray`, `Optional` ve varsayılan değerler.
- `ByRef` / `ByVal` parametre aktarımı ve adlandırılmış bağımsız değişkenler (`Name:=...`).
- Hata işleme: `On Error GoTo / Resume / Resume Next` ve `Err` nesnesi; Word'ün hata numaraları kullanılır.
- Denetim yapıları:
  - `With`, `For Each`, `Select Case`, `Do/Loop`;
  - `GoTo` / `GoSub`, `Exit`, `End`, `Static`.
- Sınıf olayları:
  - `Event`, `RaiseEvent`, `WithEvents`;
  - `Implements` ile arabirimler.
- Dosya işlemleri: `Open`, `Line Input`, `Print #`, `Write #`, `Get`, `Put`, `Close`, `Dir`, `Kill`, `FileCopy`…
- Yerleşik fonksiyonlar: 130'dan fazla. `Format`, tarih fonksiyonları, `StrConv`, `Split`, `Join` gibi.
  - Yerel ayar duyarlıdırlar: Türkçe sistemde ondalık ayırıcı ve tarih biçimi Word'deki gibidir.
- Ortak kütüphane nesneleri:
  - `Collection`, `Scripting.Dictionary`, `Scripting.FileSystemObject`;
  - `VBScript.RegExp`, `ADODB.Stream`, `WScript.Shell`.

### Word nesne modeli

Desteklenen başlıca nesneler:

- **Uygulama ve belge:** `Application`, `Documents`, `Document`, `Templates`, `Template`, `Windows`, `Window`, `Pane`, `View`, `Zoom`.
- **Metin ve seçim:** `Range`, `Selection`, `Find`, `Replacement`, `Paragraphs`, `Paragraph`, `ParagraphFormat`, `Font`, `Borders`, `Shading`, `TabStops`.
- **Stiller ve listeler:** `Styles`, `Style`, `ListTemplates`, `ListGalleries`, `ListFormat`, `Lists`.
- **Tablolar:** `Tables`, `Table`, `Rows`, `Columns`, `Cell`, `Cells`.
- **Bölümler ve sayfa:** `Sections`, `PageSetup`, `HeadersFooters`, `PageNumbers`, `TextColumns`.
- **Belge içeriği:** `Bookmarks`, `Fields`, `Hyperlinks`, `InlineShapes`, `Comments`, `Revisions`, `Variables`, `DocumentProperties`, `StoryRanges`.
- **İletişim kutuları:** `Dialogs`, `FileDialog`.
- **Diğer:** `Options`, `System`, `WordBasic`, `Information(...)` ve dönüşüm fonksiyonları.
- **VBA projesi (VBIDE):** `VBProject`, `VBComponents`, `CodeModule`.

### UserForm'lar

Belgelerdeki tasarlanmış formlar (MS-OFORMS) okunur ve ayrı pencerelerde Word'deki gibi çalışır.
Kalıcı (modal) ve kalıcı olmayan formlar desteklenir.

- **Denetimler:** TextBox, Label, CommandButton, CheckBox, OptionButton, ComboBox, ListBox, Frame, MultiPage, TabStrip, ScrollBar, SpinButton, Image, ToggleButton.
- **Olaylar:** `Initialize`, `Change`, `Click`, `QueryClose`, `Terminate`, `KeyPress`, `Enter/Exit`…
- **Çalışma anında denetim ekleme:** `Controls.Add`.
- **Sınıf modülünde denetim yakalama:** `WithEvents ... As MSForms.CommandButton` ("denetim dizileri").

### Otomatik makrolar ve olaylar

- **Otomatik makrolar:** `AutoExec`, `AutoOpen`, `AutoNew`, `AutoClose`.
- **Belge olayları:** `Document_Open`, `Document_New`, `Document_Close`.
- **Uygulama olayları** (`WithEvents ... As Application` ile):
  - `DocumentOpen`, `NewDocument`, `DocumentChange`;
  - `DocumentBeforeClose`, `DocumentBeforeSave`, `DocumentBeforePrint` (iptal edilebilirler);
  - `WindowActivate`, `WindowDeactivate`, `WindowSelectionChange`;
  - `WindowBeforeRightClick`, `WindowBeforeDoubleClick`, `Quit`.
- **Normal şablonu:** Normal.dotm tek bir proje olarak yüklenir. Modül değişkenleri tüm belgelerde ortaktır, Word'deki gibi.
- **Makro güvenliği:** dosyadan açılan makrolu belgelerde Word'deki gibi bir uyarı çubuğu çıkar ("İçeriği Etkinleştir").
  - Yeni belgeler ve VBE'de yazılan kod güvenilir sayılır.

## Bilinen sınırlamalar

Makroların Word'deki davranışla **%100 aynı** çalışması hedeftir. Ancak aşağıdaki noktalarda fark vardır:

- **UserForm tasarımcısı yoktur.** Dosyadaki formlar çalışır ve formlar kodla oluşturulabilir. Ancak VBE'de
  formu görsel olarak tasarlama aracı yoktur. Nadir kullanılan bazı denetim özellikleri eksiktir.
- **Windows API çağrıları (`Declare`) çalışmaz.** Bunlar macOS'te Word'de de çalışmaz.
- **Başka uygulamaların COM otomasyonu yoktur.**
  - Örneğin `CreateObject("Excel.Application")` ve `Outlook.Application` kullanılamaz.
  - `Word.Application` ve yukarıda listelenen kütüphane nesneleri kullanılabilir.
- **Sayfa ve satır numaraları NewWord'ün kendi sayfalandırmasından gelir.**
  - `Information(wdActiveEndPageNumber)`, `Pages.Count` ve `ComputeStatistics` buna dahildir.
  - Bir makro sorduğunda sayfa düzeni o an güncellenir.
  - Yazı tipi ölçüleri Word'ünkinden biraz farklı olabileceği için sayfa sonları bir iki satır kayabilir.
- **Makro çalışırken ekran yenilenmez.** Word'de `ScreenUpdating = False` ile çalışmak gibidir. Sonuç makro bitince görünür.
- **`.doc` kaydetme RTF içerik yazar.** Makrolar yalnızca `.docm` / `.dotm` içinde saklanır.
- **PDF içe aktarma** metni, biçimi ve resimleri alır. Vektör çizimler ve karmaşık sayfa düzenleri alınmaz.
- **Word 6.0 / 95 belgeleri** metin, biçim, stiller, tablolar, bölümler ve üst/alt bilgilerle açılır.
  Ancak:
  - dipnotlar, numaralandırma ve resimler de okunur, fakat gerçek dosyalarla sınırlı test edilmiştir;
  - çizim nesneleri okunmaz;
  - Uzak Doğu (DBCS) metni ve parola korumalı Word 95 dosyaları desteklenmez;
  - şablonlardaki WordBasic makroları VBA'ya dönüştürülmez.
  - Word 2.0 ve öncesi açılmaz.
- **Works (`.wps`) ve WordPerfect dosyaları açılmaz.** Word bunları ek dönüştürücülerle açar.
- **Sayfa düzeni Word'ün düzen motorunun birebir kopyası değildir.**
  - Kayan nesneler, metin kutuları, grafikler, SmartArt ve denklemler basitleştirilerek gösterilir.
  - İzlenen değişiklikler, belge açılırken kabul edilmiş haliyle görünür.
- **Yazdırma ve makrodan PDF'e aktarma** ekrandaki sayfa düzenini kullanır.
- **Bazı uygulama olayları tetiklenmez:** `WindowSize`, adres mektup ve XML olayları.
- **Mesaj kutusu başlıkları:** `MsgBox` ve `InputBox` varsayılan başlığı "NewWord" olarak gösterir.
  `Application.Name` ise makroların uyumluluğu için "Microsoft Word" döndürür.

Bir makronuz Word'de farklı davranıyorsa, küçük bir örnek belgeyle birlikte hata kaydı açmanız çok yardımcı olur.

## Kurulum (macOS)

Her gönderimden sonra GitHub Actions macOS uygulamasını derler ve sonucu repodaki **[Releases](../../releases)** sayfasına koyar:
Apple Silicon (arm64) ve Intel (x64) için `.dmg` ve `.zip`.

- Ana dal (`claude/serene-fermat-rwcuuh`) derlemeleri **Latest** sürüm olarak, `build-<numara>` etiketiyle yayımlanır.
- Diğer dalların derlemeleri **Pre-release** olarak yayımlanır.
- `v` ile başlayan bir etiket gönderirseniz (ör. `v0.2.0`) o etiketle normal bir sürüm oluşur.
  Dosya adlarındaki sürüm `package.json`'dan gelir; etiketlemeden önce oradaki `version` alanını güncelleyin.
- Yalnızca belgeleri (`*.md`, `LICENSE`) değiştiren gönderimler derleme ve sürüm üretmez; pull request derlemeleri de yayımlanmaz (çıktıları Actions'ta kalır).

1. **Releases** sayfasından Mac'inize uygun dosyayı indirin:
   - Apple Silicon (M1 ve sonrası): `NewWord-<sürüm>-arm64.dmg`
   - Intel: `NewWord-<sürüm>-x64.dmg`
2. `.dmg` dosyasını açın ve NewWord'ü Uygulamalar klasörüne sürükleyin.
3. Uygulama Apple Developer ID ile imzalanmadığı için (yalnızca ad-hoc imzalıdır) ilk açılışta macOS uyarı verir.
   - **Sistem Ayarları → Gizlilik ve Güvenlik** bölümünde **Yine de Aç**'ı seçin,
   - ya da Terminal'de karantina işaretini kaldırın:

```bash
xattr -cr /Applications/NewWord.app
```

NewWord; `.docx`, `.docm`, `.doc`, `.rtf`, `.odt`, `.pdf` ve diğer desteklenen dosyalarla ilişkilendirilir.
Finder'da "Birlikte Aç" menüsünde görünür.

### Kendiniz derlemek

Gerekenler: Node.js 22 ve npm.

```bash
npm ci
```

```bash
npm run dist:mac
```

Çıktılar `release/` klasörüne yazılır. Developer ID ile imzalamak ve notarize etmek için `package.json` içindeki
`build.mac.identity` değerini kaldırın. Ardından `CSC_LINK` / `CSC_KEY_PASSWORD` ve electron-builder'ın notarize
ayarlarını kullanın. Bu durumda `hardenedRuntime` açılmalıdır.

## Geliştirme

```bash
npm ci
```

Uygulamayı derleyip başlatmak için:

```bash
npm start
```

Değişikliklerde yeniden derlemek için (ayrı terminalde `npx electron .`):

```bash
npm run dev
```

Tip denetimi:

```bash
npm run typecheck
```

Testler (biçim okuyucu/yazıcıları, VBA yorumlayıcısı, nesne modeli):

```bash
npm test
```

Linux'ta deneme paketi için:

```bash
npm run dist:linux
```

### Mimari

```
electron/main.ts           Ana süreç: pencereler, menü, dosya iletişim kutuları, yazdırma/PDF,
                           MsgBox/InputBox ve UserForm pencereleri (makrolar için eşzamanlı IPC)
src/core/model/            Belge modeli (ProseMirror şeması), stiller, numaralandırma
src/core/formats/          Biçimler: docx/ (OOXML), doc.ts (Word 97–2003, Word 6/95), rtf, odt, html/mht,
                           wordml (2003 XML, Flat OPC), txt, pdf, crypto (parolalı belgeler)
src/core/vba/              VBA: lexer, parser, yorumlayıcı, yerleşik fonksiyonlar, kütüphane nesneleri,
                           ovba.ts (VBA projesi okuma/yazma), forms.ts (MS-OFORMS)
src/core/om/               Word nesne modeli: Application, Document, Range, Selection, Find, Tables,
                           Sections, Styles, UserForm…
src/renderer/app/          Arayüz: şerit, belge görünümü ve sayfalandırma, iletişim kutuları, VBE, yazdırma
src/renderer/form/         UserForm penceresi
src/renderer/prompt/       InputBox penceresi
test/                      vitest testleri ve örnek belgeler
```

Makrolar arayüzle aynı süreçte ve eşzamanlı (senkron) çalışır. Böylece Word'deki gibi `MsgBox` makroyu durdurur
ve makro bitene kadar arayüz bekler. Kalıcı iletişim kutuları ve formlar ana süreçte açılır;
makro, yanıt gelene kadar bekler.

## Lisans

[MIT](LICENSE). `test/fixtures/poi/` altındaki örnek belgeler Apache POI projesindendir (Apache License 2.0).
Ayrıntılar için o klasördeki `NOTICE.txt` dosyasına bakın.
