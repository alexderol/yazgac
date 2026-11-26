# Yazgaç

Word (.docx) ve Excel (.xlsx / .xls / .csv) dosyalarını açıp düzenleyebilen, kaydedebilen basit bir masaüstü uygulama.

## Başlatma

- **Kolay yol:** `baslat.bat` dosyasına çift tıklayın.
- **Komut satırı:** proje klasöründe `npm start`

İlk çalıştırmada `node_modules` yoksa `npm install` otomatik çalışır (internet gerekir).

**Masaüstü kısayolu:** `kisayol-olustur.bat` dosyasına çift tıklayın; masaüstüne simgeli bir "Yazgaç" kısayolu eklenir.

## Windows'a kaydetme ve dosyaları Yazgaç ile açma

Yazgaç bir kurulum programıyla yüklenmez; `node_modules` içindeki `electron.exe` ile çalışır. Bu yüzden tek başına **Yüklü uygulamalar** ya da **Birlikte aç** listelerinde görünmez. Görünmesi için bir kez `kayit-ekle.bat` dosyasına çift tıklayın (yönetici izni gerekmez, yalnızca sizin hesabınıza yazar). Betik:

- `buildaslatici.cs` dosyasını Windows'ta hazır bulunan C# derleyicisiyle **`Yazgac.exe`** adlı küçük bir başlatıcıya derler (Windows'ta ad ve simge olarak "Yazgaç" görünmesi için; `electron.exe` doğrudan kaydedilse "Electron" yazardı)
- Yazgaç'ı **Ayarlar > Uygulamalar > Yüklü uygulamalar** ve **Varsayılan uygulamalar** listelerine ekler, Başlat menüsüne kısayol koyar
- `.docx`, `.xlsx`, `.xlsm`, `.xls`, `.csv` uzantıları için sağ tık **Birlikte aç** menüsüne "Yazgaç" seçeneğini ekler
- Bitince Ayarlar'daki Yazgaç sayfasını açar

**Varsayılan yapmak:** Windows 10/11, varsayılan uygulamanın yalnızca kullanıcı tarafından seçilmesine izin verir; betik bunu sizin yerinize yapamaz. İki yol:

1. Dosyaya sağ tık > **Birlikte aç** > **Başka bir uygulama seç** > **Yazgaç** > **Her zaman**
2. **Ayarlar > Uygulamalar > Varsayılan uygulamalar > Yazgaç** > her uzantı için Yazgaç'ı seçin

Çift tıklanan dosya Yazgaç çalışıyorsa yeni bir pencerede açılır; komut satırından `Yazgac.exe belge.docx` de çalışır. Eski `.doc` biçimi desteklenmez (yalnızca `.docx`).

Kaydı silmek için `kayit-kaldir.bat` (ya da Ayarlar > Yüklü uygulamalar > Yazgaç > Kaldır). Proje klasörü silinmez.

## Özellikler

**Word**
- .docx aç / kaydet / farklı kaydet (yazı tipi, boyut, renk ve tablolar dosyada korunur)
- Kalın, **ince** (hafif), italik, altı çizili, üstü çizili
- Yazı tipi (Calibri, Arial, Times New Roman, Georgia, Verdana, Tahoma, Trebuchet MS, Segoe UI, Courier New, Comic Sans MS) ve punto seçimi
- Yazı rengi ve vurgu (arka plan) rengi: palet ya da özel renk
- Başlık 1-2-3, normal paragraf
- Sola / ortaya / sağa hizalama, iki yana yaslama
- Madde işaretli ve numaralı liste
- **Tablolar:** **Tablo ▾** menüsünden satır × sütun ve renkli stil (Mavi, Yeşil, Turuncu, Kırmızı, Mor, Gri, Sade) seçerek ekle; Tab ile hücreler arasında gez (son hücrede yeni satır açılır); sağ tıkla satır/sütun ekle-sil, stil değiştir, hücre/satır rengi ver, tabloyu sil
- Geri al / yinele

**Excel**
- .xlsx / .xls / .csv aç, .xlsx veya .csv olarak kaydet
- Hücreye yazma, formül çubuğu
- **Formül hesaplama:** `=A1+B1`, `=TOPLA(A1:A5)` / `=SUM(A1:A5)`, ORTALAMA/AVERAGE, MİN/MIN, MAK/MAX, SAY/COUNT, YUVARLA/ROUND, MUTLAK/ABS, KAREKÖK/SQRT, ÇARPIM/PRODUCT, EĞER/IF, VE/AND, YADA/OR, MOD, KUVVET/POWER, UZUNLUK/LEN, BİRLEŞTİR/CONCAT; sonuçlar hücrede anında görünür (formül hücreleri mavi), hata kodları (#SAYI/0!, #AD?, #DÖNGÜ! …)
- **Σ Toplam ▾:** seçili sütunların altına / satırın sağına toplam, ortalama, say, en küçük, en büyük formülü ekler (Alt+= toplam); seçim yapınca araç çubuğunda anlık **Toplam · Ortalama · Sayı** görünür; sütun menüsünde **Sütunu topla**
- **Hücre biçimi:** yazı tipi, punto, kalın, ince, italik, altı çizili, yazı rengi, dolgu rengi, sola/ortaya/sağa hizalama (Ctrl+B / I / U); **⌫ Biçim** ile temizle; biçimler .xlsx'e kaydedilir ve geri okunur
- **▦ Tablo ▾:** seçili alana (ya da tıklanan hücrenin etrafındaki dolu bloğa) renkli tablo stili: başlık satırı dolgulu, veri satırları şeritli, kenarlıklı
- **Doldurma tutamacı:** seçimin sağ alt köşesindeki mavi kareyi sürükle: sayı serileri (1, 2 → 3, 4 …), "Ürün 1 → Ürün 2", formüller kaydırılarak kopyalanır; çift tık komşu sütun kadar aşağı doldurur
- **Hızlı kopyalama:** Ctrl+D üstteki hücreyi aşağı, Ctrl+R soldakini sağa kopyalar; kopyala/yapıştır biçimleri ve formülleri (göreli başvurular kaydırılarak) taşır; tek hücreyi kopyalayıp çoklu seçime yapıştırınca tümü dolar; sağ tık menüsünde **Yalnızca değerleri yapıştır**, **Biçimi kopyala / Biçimi yapıştır**
- Sonsuz tablo: aşağı / sağa kaydırdıkça satır ve sütunlar kendiliğinden eklenir
- Satır / sütun ekleme: üste, alta, sola, sağa, en başa, en sona (araç çubuğundaki **Satır ▾ / Sütun ▾** menüleri veya sağ tık)
- Satır / sütun silme, temizleme, bir adım yukarı/aşağı ya da sola/sağa taşıma
- Sütun ve satır başlıklarını sürükleyerek taşıma (mavi çizgi hedefi gösterir)
- Sütun genişliği / satır yüksekliği: başlık kenarını sürükle, çift tıkla sığdır/sıfırla veya menüden piksel gir; boyutlar .xlsx'e kaydedilir
- Çoklu seçim: sürükle, Shift+tık, Shift+ok; başlığa tıklayınca tüm satır/sütun seçilir; seçimde Delete temizler, Ctrl+C / Ctrl+X kopyalar/keser
- Birden fazla sayfa: ekle, yeniden adlandır, sil
- Enter / Tab / ok tuşlarıyla hücreler arasında gezinme
- Excel'den kopyalanan çok hücreli veriyi yapıştırma
- **Geri al / yinele:** araç çubuğundaki ↶ ↷ düğmeleri, Ctrl+Z / Ctrl+Y (Ctrl+Shift+Z) ya da Düzen menüsü; hücre yazma, silme, yapıştırma, doldurma, biçim, satır/sütun ekleme-silme-taşıma, genişlik/yükseklik, sayfa ekleme/silme/adlandırma ve bul-değiştir dahil son 60 işlem geri alınır (aynı hücrede yazmaya devam etmek tek adımdır)

**Açılır liste / veri doğrulama (Excel)**
- Hücrelere Excel'deki gibi **açılır liste** tanımlanır: araç çubuğundaki **☑ Liste**, **⟳ Veri ▾ > Açılır liste (veri doğrulama)…**, hücreye sağ tık ya da üst menüdeki **Veri**. Değerler elle yazılır (`Evet; Hayır; Belki`) ya da bir hücre aralığından alınır (`A1:A20`, `Sayfa2!A1:A20`; boş hücreler atlanır, tekrarlar tek gösterilir, formüllü hücrelerin sonucu kullanılır)
- Listeli hücre seçilince sağında **▾** düğmesi çıkar; tıklayınca ya da **Alt+↓** ile liste açılır, ok tuşları / harf / Enter ile seçilir. Listeli hücrelerin sağ alt köşesinde küçük mavi işaret bulunur
- **Liste dışı değeri engelle** açıkken elle yazılan liste dışı değer hücreden çıkınca geri alınır (büyük/küçük harf ayrımı yapılmaz); **Boş bırakılabilir** Excel'deki "Boşluğu yoksay" seçeneğidir
- Excel'de tanımlanmış listeler dosyadan okunur, kaydedince `dataValidation` olarak geri yazılır; Excel'in diğer doğrulama türleri (sayı, tarih, özel) gösterilmez ama dosyada korunur. Liste alanı satır/sütun ekleme-silmeyle kayar; geri al / yinele kapsamındadır

**SQL Server verisi (Excel)**
- Excel'de **Veri > SQL Server'dan** (Power Query dahil) ya da eski **Dış Veri Al** ile oluşturulmuş dosyalar açılır; dosyadaki bağlantılar (`xl/connections.xml`), sorgu tabloları ve Power Query (DataMashup) tanımları okunur. Sorgu alanları ızgarada hafif mavi, başlık satırı mavi alt çizgiyle gösterilir
- **⟳ Veri ▾** menüsü (ya da üst menüdeki **Veri**): **Tümünü güncelle** (Ctrl+Alt+F5), tek sorguyu güncelle (Alt+F5 ya da hücreye sağ tık), **Yeni SQL Server sorgusu…**, **Sorguları ve bağlantıları yönet…**
- Güncelleme sorguyu sunucuda çalıştırır, eski alanı temizler ve sonucu aynı yerden başlayarak yazar (başlık satırı dahil, satır sayısı değişebilir); geri alınabilir (Ctrl+Z)
- **Yeni sorgu:** sunucu, veritabanı, kimlik doğrulama (Windows ya da SQL Server kullanıcısı), SQL komutu ya da tablo/görünüm seçimi (**Listele** sunucudaki tabloları getirir), hedef sayfa ve hücre, **Bağlantıyı sına**; **Dosya açılınca otomatik güncelle** seçilirse dosya her açılışta sunucudan yenilenir
- Windows kimlik doğrulaması için ek sürücü gerekmez (Windows'taki .NET `System.Data.SqlClient` kullanılır, Excel'deki gibi oturum açan kullanıcıyla bağlanır). SQL Server kullanıcısıyla bağlanırken parola her oturumda sorulur; yalnızca **Parolayı dosyada sakla** işaretlenirse dosyaya yazılır
- Kaydedince bağlantılar ve sorgu tabloları .xlsx'e geri yazılır (Excel tablosu + `queryTable` + `connections.xml`); dosya Excel'de açılıp **Veri > Tümünü Yenile** ile de güncellenebilir. Power Query bağlantıları klasik OLE DB (SQLOLEDB) bağlantısına dönüştürülür

**Her iki editör**
- **Bul / Değiştir:** Ctrl+F arama çubuğunu açar (seçili metin ya da etkin hücre otomatik yazılır); yazarken eşleşmeler sarı, geçerli olan turuncu vurgulanır, sayaç "3 / 12" gösterir. Enter / F3 sonraki, Shift+Enter / Shift+F3 önceki, **Aa** büyük-küçük harf duyarlılığı (Türkçe İ/ı doğru işlenir), Esc kapatır ve bulunan yere gider. Ctrl+H değiştir satırını açar: **Değiştir** geçerli eşleşmeyi, **Tümünü değiştir** hepsini değiştirir (Word'de Ctrl+Z ile geri alınır). Excel'de hücre değerleri ve formül sonuçlarında arar; **Tüm sayfalar** kutusuyla diğer sayfalara da bakar
- Yakınlaştırma: araç çubuğundaki − / % / + düğmeleri, Ctrl+fare tekerleği, Ctrl++ / Ctrl+− / Ctrl+0

## Kısayollar

| Kısayol | İşlev |
|---|---|
| Ctrl+O | Dosya aç |
| Ctrl+S | Kaydet |
| Ctrl+Shift+S | Farklı kaydet |
| Ctrl+N | Yeni Word belgesi |
| Ctrl+Shift+N | Yeni Excel tablosu |
| Ctrl+B / I / U | Kalın / İtalik / Altı çizili |
| Ctrl+F / Ctrl+H | Bul / Bul ve değiştir |
| F3 / Shift+F3 | Sonraki / önceki eşleşme |
| Ctrl+Z / Ctrl+Y | Geri al / yinele (araç çubuğunda ↶ ↷) |
| Ctrl+D / Ctrl+R | Aşağı / sağa doldur (Excel) |
| Alt+F5 / Ctrl+Alt+F5 | Seçili sorguyu / tüm SQL sorgularını güncelle (Excel) |
| Alt+= | Otomatik toplam (Excel) |
| Alt+↓ | Hücrenin açılır listesini aç (Excel) |
| F2 / çift tık | Formül hücresini düzenle (Excel) |
| Tab | Tabloda sonraki hücre (Word) |
| Ctrl++ / Ctrl+− / Ctrl+0 | Yakınlaştır / uzaklaştır / sıfırla (Ctrl+tekerlek de çalışır) |
| Shift+ok / Shift+tık | Çoklu hücre seçimi (Excel) |
| Sağ tık | Satır / sütun / hücre menüsü (Excel) |

## Sınırlamalar

Basit bir editördür: Word'de resim, sayfa düzeni, üstbilgi/altbilgi ve iç içe tablolar desteklenmez. Excel'de grafik, birleştirilmiş hücre ve sayı biçimi (para birimi, tarih vb.) yoktur; formül desteği yukarıdaki işlevlerle sınırlıdır (tanınmayan işlevler #AD? gösterir, ancak dosyada korunur ve Excel'de hesaplanır). "İnce" yazı yalnızca Light yüzü olan yazı tiplerinde (Calibri, Segoe UI) dosyaya yazılır. .xls ve .csv biçimlerinde hücre biçimleri kaydedilmez.

SQL Server: yalnızca SQL Server bağlantıları desteklenir (OLAP küpleri, metin/web kaynakları ve ODBC DSN adları çözülmez; DSN'li dosyalarda sunucu adı elle girilir). Power Query sorgularından yalnızca `Sql.Database(...)` kaynağı, `Query="..."` ya da `Schema/Item` gezintisi çıkarılabilir; dönüşümler (filtre, birleştirme vb.) aktarılmaz, komut gerekirse elle düzenlenir. Sorgu sonucu tablo sınırıyla (5000 satır × 256 sütun) kırpılır. .xls / .csv olarak kaydedilince bağlantılar yazılmaz. Sorgu alanı satır/sütun ekleme-silmeyle kayar, sürükleyerek taşımada güncellenmez.

Açılır liste: yalnızca liste türü doğrulama düzenlenir; adlandırılmış aralık ya da formül (`=DOLAYLI(...)`) kaynaklı listeler ve Excel'in giriş iletisi / hata iletisi metinleri düzenlenmez (dosyada korunur). Elle yazılan liste en çok 255 karakter olabilir (Excel sınırı); daha uzun listeler bir aralığa yazılmalıdır. Liste alanı kopyala-yapıştır ve doldurma tutamacıyla çoğalmaz, sürükleyerek satır/sütun taşımada güncellenmez. .xls / .csv olarak kaydedilince listeler yazılmaz.

## Dosyalar

- `main.js` – Electron ana süreç, menü, dosya diyalogları, komut satırı / çift tık ile dosya açma (tek örnek, çok pencere)
- `office.js` – Word/Excel okuma-yazma mantığı (.xlsx için `exceljs`, .xls/.csv için `xlsx`, .docx için `docx` + ham XML okuma)
- `veri-baglanti.js` – .xlsx içindeki SQL Server bağlantılarını, sorgu tablolarını ve Power Query tanımlarını okur; kaydederken geri yazar
- `sql.js`, `sql-sorgu.ps1` – SQL Server sorgularını Windows'taki .NET SqlClient ile (PowerShell üzerinden) çalıştırır
- `renderer.js` – Arayüz (Word ve Excel editörleri)
- `index.html`, `style.css` – Arayüz yapısı ve görünümü
- `build/` – Uygulama simgesi (icon.svg, icon.png, icon.ico) ve simge üretme betiği
- `kisayol-olustur.bat` – Masaüstü kısayolu oluşturur
- `kayit.ps1`, `kayit-ekle.bat`, `kayit-kaldir.bat` – Windows kaydı (Yüklü uygulamalar, Varsayılan uygulamalar, Birlikte aç) ekler / kaldırır
- `build/baslatici.cs` – `Yazgac.exe` başlatıcısının kaynağı (kayıt sırasında derlenir; exe git'e eklenmez)
- `ornekler/` – Test için oluşturulmuş örnek belgeler
