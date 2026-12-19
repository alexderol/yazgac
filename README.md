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

## Arayüz

Üstte Excel / Word tarzı bir **şerit** vardır: sol başta her zaman görünen hızlı erişim (💾 Kaydet, ↶ Geri al, ↷ Yinele), yanında **Dosya ▾** menüsü (Aç, Kaydet, Farklı kaydet, Yeni Word belgesi, Yeni Excel tablosu, Başlangıç ekranı; kısayolları yanında yazar) ve onun yanında sekmeler. Altta yalnızca seçili sekmenin araçları tek satırda görünür. Excel'de sekmeler **Giriş** (yazı tipi, hizalama, birleştir, sayı biçimi, kenarlık, tablo stili, koşullu biçim, toplam), **Ekle** (satır, sütun, sayfa, not), **Veri** (sırala / filtre, açılır liste, SQL verisi) ve **Görünüm** (dondur, gizle / göster, yakınlaştırma); Word'de **Giriş**, **Ekle** (tablo, resim, bağlantı, sayfa sonu, yatay çizgi, üstbilgi / altbilgi), **Düzen** (kâğıt, yön, kenar boşlukları) ve **Görünüm** (yakınlaştırma). Sağ üstte Excel'de etkin hücre ve seçimin Toplam · Ortalama · Sayı bilgisi durur. Sekme seçimi her editörde oturum boyunca hatırlanır; dosya açılınca Giriş sekmesi gelir. Uygulamanın yerel menü çubuğu (Dosya, Düzen, Ekle, Veri, Görünüm) gizlidir, **Alt** tuşuyla görünür; kısayollar menü gizliyken de çalışır.

## Özellikler

**Word**
- .docx aç / kaydet / farklı kaydet (yazı tipi, boyut, renk ve tablolar dosyada korunur)
- Kalın, **ince** (hafif), italik, altı çizili, üstü çizili
- Yazı tipi (Calibri, Arial, Times New Roman, Georgia, Verdana, Tahoma, Trebuchet MS, Segoe UI, Courier New, Comic Sans MS) ve punto seçimi
- Yazı rengi ve vurgu (arka plan) rengi: palet ya da özel renk
- Başlık 1-2-3, normal paragraf
- Sola / ortaya / sağa hizalama, iki yana yaslama
- Madde işaretli ve numaralı liste
- **Tablolar:** **Ekle** sekmesindeki **▦ Tablo ▾** menüsünden satır × sütun ve renkli stil (Mavi, Yeşil, Turuncu, Kırmızı, Mor, Gri, Sade) seçerek ekle; Tab ile hücreler arasında gez (son hücrede yeni satır açılır); sağ tıkla (ya da **Tablo ▾** menüsünden, imleç tablodayken) satır/sütun ekle-sil, stil değiştir, hücre/satır rengi ver, tabloyu sil. **Hücre birleştirme:** hücreler üzerinde fareyi sürükleyerek seç (mavi vurgulanır), sağ tık > **Hücreleri birleştir**; birleşik hücrede **Hücreyi böl** kapladığı yuvaları geri açar. Satır / sütun ekleme-silme, Tab gezinmesi ve stiller birleşik hücrelerle çalışır; seçili hücrelerde Delete içeriği temizler, **Hücre rengi** ve **Dikey hizala** seçili tüm hücrelere uygulanır. **Sütun genişliği:** hücre kenarını sürükle (imleç ↔ olur); genişlikler dosyada `w:tblGrid` / `w:tcW` olarak saklanır. **Dikey hizalama** (üst / orta / alt) sağ tık menüsünden. Hücre içindeki paragraflar da hizalama, satır aralığı ve girinti taşır. Tablo işlemlerinin tümü Ctrl+Z ile geri alınır
- **Sayfa düzeni:** **Düzen** sekmesi: **Kâğıt** (A3, A4, A5, Letter, Legal), **Yön** (dikey / yatay), **Kenar boşlukları** (Normal 2,5 cm, Dar 1,27 cm, Geniş: üst/alt 2,54 · yan 5,08 cm, Özel… ile cm cinsinden dört kenar). Sayfa ekranda gerçek oranında (A4 = 21 × 29,7 cm) ve kenar boşluklarıyla görünür; içerik tek uzun sayfa olarak akar, sayfa sınırları içeriği itmeyen ince kesikli "Sayfa N" çizgileriyle (ve elle konan sayfa sonlarıyla) gösterilir. Düzen değişikliği Ctrl+Z ile geri alınır; açılan .docx'in **son bölümündeki** sayfa boyutu (`w:pgSz`) ve kenar boşlukları (`w:pgMar`) okunur, kaydederken yazılır. Yeni belge A4 dikeydir. Sayfa sayısı, içerik yüksekliğinin sayfa içerik alanına bölünmesiyle **tahmin edilir** (Word'ün gerçek sayfalaması ile birebir aynı olmayabilir)
- **Üstbilgi / altbilgi ve sayfa numarası:** **Ekle > ▤ Üstbilgi / Altbilgi ▾**: üstbilgiyi / altbilgiyi düzenle (sayfa kenar boşluğuna çift tıklamak da açar), **sayfa numarası** ekle (altbilgi ortası ya da sağı; "Sayfa X" ya da "X / Y"), imlece sayfa numarası / toplam sayfa alanı ekle, kaldır. Alanlar gövdenin altında / üstünde soluk kesik çerçeveli ayrı yazı alanlarıdır; kalın, italik, hizalama, yazı tipi, boyut ve renk düğmeleri burada da çalışır (tablo, resim, bağlantı ve sayfa sonu kullanılamaz). Sayfa numarası değiştirilemeyen küçük bir çip olarak görünür; .docx'e gerçek `PAGE` / `NUMPAGES` alanı olarak yazılır ve Word'de otomatik güncellenir. Açarken "varsayılan" üstbilgi / altbilgi okunur
- **Resim:** **Ekle** > **🖼 Resim** ile dosyadan (png, jpg, gif, bmp, webp; en çok 12 MB), panodan yapıştırarak ya da sürükleyip bırakarak ekle. Resme tıklayınca köşe tutamaçlarıyla en-boy oranı korunarak boyutlanır; sağ tık: sola / ortaya / sağa hizala, özgün boyut, sil. Sayfadan geniş resim sığacak şekilde küçültülür, 1600 px üstü büyük resimler küçültülerek gömülür, webp PNG'ye çevrilir. Tablo hücresine de eklenebilir. .docx'te gömülü resim olarak yazılır / okunur (satır içi ve yüzen resimler okunur, yüzen olanlar satır içine alınır; kırpma ve döndürme yok sayılır)
- **Bağlantı:** Ctrl+K ya da **Ekle** > **🔗 Bağlantı**; seçili metne adres verir, bağlantı üzerindeyken düzenler / kaldırır. Ctrl+tık varsayılan tarayıcıda (ya da e-posta uygulamasında) açar; yalnızca `http`, `https` ve `mailto` bağlantılarına izin verilir, `www.` ile başlayan adrese `https://` eklenir. Bağlantı metninin biçimi korunur; belge içi (yer imi) bağlantılar açılırken düz metne indirilir
- **Sayfa sonu ve yatay çizgi:** Ctrl+Enter ya da **Ekle** sekmesi; sayfa sonu kesikli çizgi ve "Sayfa sonu" etiketiyle görünür, Backspace / Delete ile silinir. Tablo ya da liste içindeyken kapsayıcının ardına eklenir
- **Satır aralığı ve girinti:** **↕ Aralık ▾** (satır aralığı 1,0 / 1,15 / 1,5 / 2,0, paragraftan önce / sonra boşluk, ilk satır girintisi, varsayılana dön), **⇤ ⇥** girintiyi azalt / artır (36 pt adımla; liste maddelerinde de). Seçili tüm paragraflara uygulanır (tablo hücrelerindeki paragraflar dahil). Dosyada yalnızca açıkça verilen aralık ve girintiler yazılır, belgenin varsayılanları değişmez
- **Biçim araçları:** üst simge (x²) ve alt simge (x₂), **Aa ▾** (BÜYÜK, küçük, Her Sözcüğün Baş Harfi, Cümle düzeni; Türkçe İ/ı doğru), **Tₓ** biçimi temizle, **🖌 Biçim boyacısı** (biçimi al, sonra metin seç; Esc iptal)
- Geri al / yinele (hizalama, aralık, girinti, resim boyutu ve harf dönüşümü son yazı işleminden sonra geri alınır; bir şey yazılınca bu geçmiş sıfırlanır)
- **Kelime sayacı:** Word ekranının altındaki ince durum çubuğunda "Sayfa ~N · K kelime · C karakter" (metin seçiliyse "· seçili: k kelime, c karakter" eklenir); tıklayınca boşluklu / boşluksuz karakter, paragraf ve tahmini sayfa sayısı açılır. Kelimeler Unicode duyarlı sayılır (`Intl.Segmenter`, Türkçe); yazarken ~300 ms gecikmeyle güncellenir. Sayfa sayısı tahmindir ("~"). Yakınlaştırma düğmeleri çubuğun sağında da vardır
- **Yazım denetimi:** Word'de (gövde, üstbilgi, altbilgi) yanlış yazılan kelimelerin altı kırmızı çizilir; sağ tıkla öneriler, **Sözlüğe ekle**, Kes / Kopyala / Yapıştır çıkar (tablo hücresinde bu öğeler tablo menüsünün başına eklenir). **Görünüm** sekmesindeki **Yazım denetimi ▾** menüsü: aç / kapat ve dil (Türkçe, İngilizce, ikisi); tercih `ayarlar.json` dosyasında saklanır. Excel hücrelerinde yazım denetimi kapalıdır
  - Denetim Electron'un yerleşik (Chromium) denetimidir. İngilizce sözlük ilk kullanımda internetten iner (çevrimdışıysa o dilde denetim çalışmaz). Windows'ta Türkçe, işletim sisteminin kendi denetimiyle yapılır (Türkçe dil paketi yüklü olmalı); bu yolda yalnızca **İngilizce** öneri listesi gelir, bu yüzden Türkçe harf içeren kelimelerde öneri gösterilmez ("öneri yok"), kelimeyi **Sözlüğe ekle** ile öğretebilirsiniz
- **Otomatik kurtarma:** belgede kaydedilmemiş değişiklik varsa ilk değişiklikten ~10 sn sonra, sonra en çok ~60 sn'de bir kurtarma kopyası sessizce yazılır (`kurtarma` klasörü, aşağıya bakın). Belge kaydedilince, başlangıç ekranına dönülünce ya da pencere (Kaydetme dahil) kapatılınca kopya silinir. Uygulama çökerse / zorla kapanırsa kopya kalır; bir sonraki açılışta başlangıç ekranında "Kaydedilmemiş N belge kurtarıldı" kutusu görünür: **Geri yükle** belgeyi (Word: metin, resimler, sayfa düzeni, üstbilgi / altbilgi; Excel: veri, formüller, biçim, birleşmeler, notlar…) kirli olarak açar, başlıkta "(kurtarıldı)" yazar; kaydedince özgün dosyanın üzerine yazılır (yol yoksa Farklı kaydet sorulur). **Sil** kopyayı kaldırır. 7 günden eski kopyalar açılışta temizlenir, 50 MB'tan büyük belgeler yazılmaz. SQL Server parolaları kurtarma dosyasına **yazılmaz**

**Excel**
- .xlsx / .xls / .csv aç, .xlsx veya .csv olarak kaydet
- Hücreye yazma, formül çubuğu
- **Formül hesaplama:** `=A1+B1`, `=TOPLA(A1:A5)` / `=SUM(A1:A5)`; işlev adları Türkçe ya da İngilizce yazılabilir (büyük/küçük harf fark etmez), ayırıcı `;` ya da `,`. Sonuçlar hücrede anında görünür (formül hücreleri mavi), hata kodları (#SAYI/0!, #AD?, #DÖNGÜ!, #YOK, #BAŞV! …). Desteklenen işlevler:
  - Matematik/istatistik: TOPLA, ORTALAMA, MİN, MAK, SAY, BAĞ_DEĞ_DOLU_SAY, BOŞLUKSAY, ÇARPIM, YUVARLA, AŞAĞIYUVARLA, YUKARIYUVARLA, TAMSAYI, MUTLAK, KAREKÖK, KUVVET, MOD
  - Mantık: EĞER, EĞERHATA, VE, YADA, DEĞİL; bilgi: EBOŞSA, ESAYIYSA, EMETİNSE
  - Arama ve koşullu: DÜŞEYARA, YATAYARA, İNDİS, KAÇINCI, ETOPLA, EĞERSAY, EĞERORTALAMA, ÇOKETOPLA, ÇOKEĞERSAY (ölçütler `">5"`, `"<=10"`, `"<>x"`, `"elma"`, joker `*` `?`; büyük/küçük harf duyarsız)
  - Metin: UZUNLUK, BİRLEŞTİR, `&`, SOLDAN, SAĞDAN, PARÇAAL, BÜYÜKHARF, KÜÇÜKHARF (Türkçe İ/ı doğru), YAZIM.DÜZENİ, KIRP, BUL, MBUL, YERİNEKOY, METNEÇEVİR (`0`, `0,00`, `#.##0`, `%`, `gg.aa.yyyy`), SAYIYAÇEVİR
  - Tarih: BUGÜN, ŞİMDİ, TARİH, YIL, AY, GÜN, HAFTANINGÜNÜ. Tarihler hücrede `gg.aa.yyyy` metni olarak tutulur; `="01.03.2024"-"01.02.2024"` gün farkını, `tarih+10` yeni tarihi verir
- **Sayfalar arası başvuru:** `=Sayfa2!A1`, `=TOPLA(Sayfa2!A1:A10)`, `='Sayfa adı'!B2`. Sayfa yeniden adlandırılınca formüllerdeki başvurular yeni adı izler; sayfa silinince ona başvuranlar #BAŞV! olur. Dosyada işlev adları İngilizce'ye, ayırıcı `,`'ya çevrilir
- **Formül önerisi:** hücrede ya da formül çubuğunda `=` ile işlev adı yazarken eşleşen işlevler (Türkçe ad + kısa açıklama) listelenir; ↑/↓ gezinir, **Tab / Enter** tamamlar (`ADI(`), Esc kapatır. Parantez içindeyken parametre ipucu görünür (ör. `DÜŞEYARA(aranan; tablo; sütun_no; [yaklaşık])`, geçerli parametre kalın)
- **Σ ▾ (Toplam):** seçili sütunların altına / satırın sağına toplam, ortalama, say, en küçük, en büyük formülü ekler (Alt+= toplam); seçim yapınca şeridin sağ üstünde anlık **Toplam · Ortalama · Sayı** görünür; sütun menüsünde **Sütunu topla**
- **Hücre biçimi:** yazı tipi, punto, kalın, ince, italik, altı çizili, yazı rengi, dolgu rengi, sola/ortaya/sağa hizalama (Ctrl+B / I / U); **⌫ Biçim** ile temizle (sayı biçimi, kenarlık, kaydırma ve dikey hizalama dahil; birleşmeye dokunmaz); biçimler .xlsx'e kaydedilir ve geri okunur
- **Sayı biçimleri:** **Giriş** sekmesindeki **123 ▾** menüsü: Genel, Sayı, Binlik ayırıcı, Para birimi (₺ / $ / €), Yüzde, Kısa tarih (`19.12.2026`), Uzun tarih (`19 Aralık 2026 Cumartesi`), Metin; **.0← / .00→** ondalık azaltır / artırır. Ctrl+Shift+1 (sayı `#.##0,00`), Ctrl+Shift+4 (₺), Ctrl+Shift+5 (yüzde). Görüntü Türkçe yerel ayarladır (`1.234,56`); hücrenin değeri değişmez, düzenlemeye girince ham değer görünür. Formül sonuçlarına da uygulanır. Yüzde biçimli hücreye `15` ya da `0,15` yazmak %15 verir, Genel hücreye `15%` yazmak değeri 0,15 yapıp yüzde biçimi verir. Dosyadaki Excel biçim kodları (`#,##0.00 "₺"`, `[$€-407] #,##0.00`, `dd/mm/yyyy`, muhasebe, parantezli negatif…) okunup gösterilir; tanınmayan kodlar (saat, bilimsel `0.00E+00`, koşullu `[>100]`) Genel gibi görünür ama dosyaya aynen geri yazılır. Tarih biçimli hücredeki `gg.aa.yyyy` metni kaydedilirken gerçek Excel tarihi olur
- **Kenarlıklar:** **▢ ▾** (Kenarlık): tüm kenarlıklar, dış çerçeve, kalın dış çerçeve, alt / üst / sol / sağ, kenarlık yok; kenar bazında .xlsx'e yazılır ve okunur (ince / kalın)
- **Metni kaydır, dikey hizalama:** **↵ Kaydır** ile hücre içi satır kaydırma (satır, elle yükseklik verilmediyse içeriğe göre büyür); **⤒ ↕ ⤓** üst / orta / alt hizalama. Hücre içinde **Alt+Enter** satır sonu ekler (hücre kendiliğinden kaydırılır)
- **Hücre birleştirme:** **⧉ Birleştir ▾**: birleştir ve ortala, birleştir, birleştirmeyi kaldır. Yalnızca sol üst değer kalır (başka dolu hücre varsa onay istenir). Birleşik hücreye tıklayınca ya da oklarla gelince etkin hücre sol üsttür, oklar bloğun dışına atlar; kısmen kapsayan seçim birleşmeyi tümüyle kapsayacak şekilde genişler. Satır/sütun ekleme-silme birleşmeyi kaydırır, büyütür ya da küçültür; birleşmeyi bölecek satır/sütun taşıma reddedilir. Yapıştırma ve doldurma, hedefle kesişen birleşmeleri kaldırır; kopyalanan alanın içindeki birleşmeler yapıştırılır
- **▦ ▾** (Tablo stili): seçili alana (ya da tıklanan hücrenin etrafındaki dolu bloğa) renkli tablo stili: başlık satırı dolgulu, veri satırları şeritli, kenarlıklı
- **Doldurma tutamacı:** seçimin sağ alt köşesindeki mavi kareyi sürükle: sayı serileri (1, 2 → 3, 4 …), "Ürün 1 → Ürün 2", formüller kaydırılarak kopyalanır; çift tık komşu sütun kadar aşağı doldurur
- **Hızlı kopyalama:** Ctrl+D üstteki hücreyi aşağı, Ctrl+R soldakini sağa kopyalar; kopyala/yapıştır biçimleri ve formülleri (göreli başvurular kaydırılarak) taşır; tek hücreyi kopyalayıp çoklu seçime yapıştırınca tümü dolar; sağ tık menüsünde **Yalnızca değerleri yapıştır**, **Biçimi kopyala / Biçimi yapıştır**
- Sonsuz tablo: aşağı / sağa kaydırdıkça satır ve sütunlar kendiliğinden eklenir
- Satır / sütun ekleme: üste, alta, sola, sağa, en başa, en sona (**Ekle** sekmesindeki **Satır ▾ / Sütun ▾** menüleri veya sağ tık)
- Satır / sütun silme, temizleme, bir adım yukarı/aşağı ya da sola/sağa taşıma
- Sütun ve satır başlıklarını sürükleyerek taşıma (mavi çizgi hedefi gösterir)
- Sütun genişliği / satır yüksekliği: başlık kenarını sürükle, çift tıkla sığdır/sıfırla veya menüden piksel gir; boyutlar .xlsx'e kaydedilir
- Çoklu seçim: sürükle, Shift+tık, Shift+ok; başlığa tıklayınca tüm satır/sütun seçilir; seçimde Delete temizler, Ctrl+C / Ctrl+X kopyalar/keser
- Birden fazla sayfa: ekle, yeniden adlandır, sil
- Enter / Tab / ok tuşlarıyla hücreler arasında gezinme
- Excel'den kopyalanan çok hücreli veriyi yapıştırma
- **Geri al / yinele:** sol üstteki ↶ ↷ düğmeleri, Ctrl+Z / Ctrl+Y (Ctrl+Shift+Z) ya da Düzen menüsü; hücre yazma, silme, yapıştırma, doldurma, biçim, satır/sütun ekleme-silme-taşıma, genişlik/yükseklik, sayfa ekleme/silme/adlandırma ve bul-değiştir dahil son 60 işlem geri alınır (aynı hücrede yazmaya devam etmek tek adımdır)

**Satır/sütun gizleme, sırala ve filtrele, dondurma, koşullu biçim (Excel)**
- **Gizle / göster:** **Görünüm** sekmesindeki **Gizle / Göster ▾**, Satır ▾ ve Sütun ▾ menüleri ile başlık sağ tık menüsünde *Gizle*, *Göster* (seçimin içindeki gizlileri açar) ve *Tümünü göster*. Gizli yerin başlık sınırında çift çizgi görünür; ok, Tab ve Enter gizli satır/sütunları atlar. Kopyalama gizli satırları da alır. `.xlsx` içinde gizli satır/sütun (ve boyutu) okunup yazılır.
- **Sırala:** **Veri** sekmesindeki *Sırala / Filtre ▾* menüsü, Veri menüsü ya da filtre paneli. Etkin hücrenin sütununa göre A→Z / Z→A; tek hücre seçiliyken çevresindeki dolu blok, çoklu seçimde seçim sıralanır. İlk satırın başlık olup olmadığı otomatik tahmin edilir, menüden *İlk satır başlık* ile değiştirilir. Sıra: sayılar, metin (Türkçe, büyük/küçük harfsiz), boşlar her zaman sonda; `gg.aa.yyyy` metinleri tarih sayılır; formüller sonucuna göre sıralanır. Biçimler satırla taşınır, formüllerin göreli başvuruları satırla kayar. Birleşik hücre içeren aralık sıralanmaz. Tek geri alma adımıdır.
- **Filtre:** Ctrl+Shift+L ya da menüden aç/kapat; başlık hücrelerinde ▾ düğmesi çıkar. Panelde sırala, arama kutusu, değer listesi (Tümünü seç, Boş), Tamam / İptal ve *Filtreyi temizle* bulunur; filtreli sütunun düğmesi mavidir, satır numaraları maviye döner, şeridin sağ üstünde "N kayıttan M bulundu" yazar. Filtre, elle gizlenen satırlardan ayrı tutulur. Veri değişince otomatik yeniden uygulanmaz (*Yeniden uygula*). Birleşik hücre içeren aralıkta filtre açılmaz.
- **Dondur:** **Görünüm** sekmesindeki *Dondur ▾* menüsü ve Görünüm menüsü: Üst satırı, İlk sütunu, Bölmeleri dondur (etkin hücrenin üstü ve solu), Çöz. Dondurulan bölme yakınlaştırma, sütun genişliği değişimi ve yeniden çizimde yerinde kalır; sınırda koyu çizgi vardır. Bölme ekrana sığmayacak kadar büyükse ya da birleşik hücre sınırı keserse dondurulmaz.
- **Koşullu biçim:** **Giriş** sekmesindeki *▨ Koşullu ▾* menüsü: büyüktür / küçüktür / arasında / eşittir / eşit değildir / büyük veya eşit / küçük veya eşit, metin içerir, yinelenen / benzersiz değerler, boş / boş olmayan, en büyük / en küçük N, 2 ve 3 renkli renk ölçekleri. Her ön ayarda küçük bir diyalog (değer, hazır biçim ya da özel renkler) açılır. *Kuralları yönet* ile liste, sıralama (üstteki öncelikli) ve silme; *Seçimden / sayfadan temizle*. Kurallar hesaplanmış değere göre çizilir, hücrenin kendi biçimi değişmez, değer değişince yenilenir.


**Açılır liste / veri doğrulama (Excel)**
- Hücrelere Excel'deki gibi **açılır liste** tanımlanır: **Veri** sekmesindeki **☑ Açılır liste**, **⟳ Veri ▾ > Açılır liste (veri doğrulama)…**, hücreye sağ tık ya da üst menüdeki **Veri**. Değerler elle yazılır (`Evet; Hayır; Belki`) ya da bir hücre aralığından alınır (`A1:A20`, `Sayfa2!A1:A20`; boş hücreler atlanır, tekrarlar tek gösterilir, formüllü hücrelerin sonucu kullanılır)
- Listeli hücre seçilince sağında **▾** düğmesi çıkar; tıklayınca ya da **Alt+↓** ile liste açılır, ok tuşları / harf / Enter ile seçilir. Listeli hücrelerin sağ alt köşesinde küçük mavi işaret bulunur
- **Liste dışı değeri engelle** açıkken elle yazılan liste dışı değer hücreden çıkınca geri alınır (büyük/küçük harf ayrımı yapılmaz); **Boş bırakılabilir** Excel'deki "Boşluğu yoksay" seçeneğidir
- Excel'de tanımlanmış listeler dosyadan okunur, kaydedince `dataValidation` olarak geri yazılır; Excel'in diğer doğrulama türleri (sayı, tarih, özel) gösterilmez ama dosyada korunur. Liste alanı satır/sütun ekleme-silmeyle kayar; geri al / yinele kapsamındadır

**Hücre notları ve sayfa sekmeleri (Excel)**
- **Hücre notu:** hücreye sağ tık > **Not ekle / Notu düzenle**, **Ekle** sekmesindeki **💬 Not** düğmesi (kısayol **Shift+F2**) ve **Notu sil**. Notlu hücrenin sağ üst köşesinde kırmızı üçgen görünür; fareyle üzerine gelince ya da hücre seçiliyken sarı not kutusu açılır. Düzenleme küçük bir kutuda yapılır: Ctrl+Enter ya da dışarı tıklama kaydeder, Esc vazgeçer, boş metin notu siler. Not, hücreyle birlikte kopyalanır / kesilir (iç pano), satır/sütun ekleme-silme-taşıma ve sıralamayla kayar; "yalnızca değerleri yapıştır", doldurma tutamacı ve Delete (içeriği temizle) notu etkilemez. Birleştirmede kapsanan hücrelerin notu atılır. Geri al / yinele kapsamındadır. Dosyadan okunur (zengin metinli notlar düz metne indirilir) ve düz metin olarak yazılır; Bul çubuğu notlarda aramaz
- **Sekme işlemleri:** sekmeye sağ tık: Yeniden adlandır (çift tık da aynı), Kopyasını oluştur (`Ad (2)`; tüm biçimler, birleşmeler, notlar, filtre, dondurma, koşullu biçim ve açılır listeler kopyalanır; SQL sorguları kopyalanmaz, veriler değer olarak kalır), Sola / Sağa taşı, Sekme rengi, Gizle / Göster, Sil. Sekmeler fareyle sürüklenerek de sıralanır; sekme çubuğu çok sayfada yatay kaydırılır. **Ctrl+PageDown / Ctrl+PageUp** sonraki / önceki (görünür) sayfaya geçer. Sekme rengi sekmenin altında renkli şerit olarak görünür. Hepsi geri al / yinele kapsamındadır; **Ekle** sekmesindeki **📄 Sayfa ▾** menüsü yeni sayfa, yeniden adlandır, kopyasını oluştur ve sil işlemlerini verir

**SQL Server verisi (Excel)**
- Excel'de **Veri > SQL Server'dan** (Power Query dahil) ya da eski **Dış Veri Al** ile oluşturulmuş dosyalar açılır; dosyadaki bağlantılar (`xl/connections.xml`), sorgu tabloları ve Power Query (DataMashup) tanımları okunur. Sorgu alanları ızgarada hafif mavi, başlık satırı mavi alt çizgiyle gösterilir
- **Veri** sekmesindeki **⟳ Veri ▾** menüsü (ya da üst menüdeki **Veri**): **Tümünü güncelle** (Ctrl+Alt+F5), tek sorguyu güncelle (Alt+F5 ya da hücreye sağ tık), **Yeni SQL Server sorgusu…**, **Sorguları ve bağlantıları yönet…**
- Güncelleme sorguyu sunucuda çalıştırır, eski alanı temizler ve sonucu aynı yerden başlayarak yazar (başlık satırı dahil, satır sayısı değişebilir); geri alınabilir (Ctrl+Z)
- **Yeni sorgu:** sunucu, veritabanı, kimlik doğrulama (Windows ya da SQL Server kullanıcısı), SQL komutu ya da tablo/görünüm seçimi (**Listele** sunucudaki tabloları getirir), hedef sayfa ve hücre, **Bağlantıyı sına**; **Dosya açılınca otomatik güncelle** seçilirse dosya her açılışta sunucudan yenilenir
- Windows kimlik doğrulaması için ek sürücü gerekmez (Windows'taki .NET `System.Data.SqlClient` kullanılır, Excel'deki gibi oturum açan kullanıcıyla bağlanır). SQL Server kullanıcısıyla bağlanırken parola her oturumda sorulur; yalnızca **Parolayı dosyada sakla** işaretlenirse dosyaya yazılır
- Kaydedince bağlantılar ve sorgu tabloları .xlsx'e geri yazılır (Excel tablosu + `queryTable` + `connections.xml`); dosya Excel'de açılıp **Veri > Tümünü Yenile** ile de güncellenebilir. Power Query bağlantıları klasik OLE DB (SQLOLEDB) bağlantısına dönüştürülür

**Her iki editör**
- **Bul / Değiştir:** Ctrl+F arama çubuğunu açar (seçili metin ya da etkin hücre otomatik yazılır); yazarken eşleşmeler sarı, geçerli olan turuncu vurgulanır, sayaç "3 / 12" gösterir. Enter / F3 sonraki, Shift+Enter / Shift+F3 önceki, **Aa** büyük-küçük harf duyarlılığı (Türkçe İ/ı doğru işlenir), Esc kapatır ve bulunan yere gider. Ctrl+H değiştir satırını açar: **Değiştir** geçerli eşleşmeyi, **Tümünü değiştir** hepsini değiştirir (Word'de Ctrl+Z ile geri alınır). Excel'de hücre değerleri ve formül sonuçlarında arar; **Tüm sayfalar** kutusuyla diğer sayfalara da bakar
- **Yazdır / PDF'e aktar:** **Dosya ▾** menüsü > **Yazdır…** (Ctrl+P, sistem yazdırma penceresi) ve **PDF olarak dışa aktar…** (kaydetme diyaloğu; varsayılan ad belge adıdır). Ekran öğeleri (şerit, formül çubuğu, sekmeler, kılavuz çizgileri, seçim vurguları…) basılmaz; yakınlaştırma baskıyı etkilemez
  - **Word:** kâğıt boyutu ve kenar boşlukları belgenin sayfa düzeninden gelir (yatay / A5 / Letter dahil); elle konan sayfa sonları sayfa başlatır; tablo satırları ve resimler sayfa sınırında bölünmez. Üstbilgi / altbilgi her sayfada yinelenir, sayfa numarası ve toplam sayfa alanları gerçek sayfa numaralarıyla basılır. PDF'te üstbilgi / altbilgi tam biçimiyle (hizalama, kalın / italik, boyut, renk, resim) taşınır; sistem yazdırma penceresinde ise yalnızca düz metin + sayfa numarası (kenar kutularıyla, biçimsiz) basılır
  - **Excel:** önce küçük bir **Yazdırma seçenekleri** penceresi açılır: sayfa yönü, "tek sayfa genişliğine sığdır" ve hücre kılavuz çizgileri. Etkin sayfanın **kullanılan alanı** basılır (başlık harfleri / satır numaraları yok); gizli ve süzgeçle gizlenmiş satır / sütunlar atlanır, hücre biçimleri, kenarlıklar, dolgular, birleştirmeler, sayı biçimleri ve koşullu biçimler korunur. Sığdırma kapalıyken geniş tablo sayfa genişliğine göre sütun gruplarına bölünür (önce aşağı, sonra yana — Excel gibi). Her sayfanın altında sayfa adı ve "Sayfa X / Y" yazar. Kâğıt A4'tür
- Yakınlaştırma: **Görünüm** sekmesindeki − / % / + düğmeleri, Ctrl+fare tekerleği, Ctrl++ / Ctrl+− / Ctrl+0

## Kısayollar

| Kısayol | İşlev |
|---|---|
| Ctrl+O | Dosya aç |
| Ctrl+S | Kaydet |
| Ctrl+P | Yazdır (Dosya ▾ menüsünde PDF dışa aktarma da var) |
| Ctrl+Shift+S | Farklı kaydet |
| Ctrl+N | Yeni Word belgesi |
| Ctrl+Shift+N | Yeni Excel tablosu |
| Ctrl+B / I / U | Kalın / İtalik / Altı çizili |
| Ctrl+F / Ctrl+H | Bul / Bul ve değiştir |
| F3 / Shift+F3 | Sonraki / önceki eşleşme |
| Ctrl+Z / Ctrl+Y | Geri al / yinele (sol üstte ↶ ↷) |
| Ctrl+D / Ctrl+R | Aşağı / sağa doldur (Excel) |
| Alt+F5 / Ctrl+Alt+F5 | Seçili sorguyu / tüm SQL sorgularını güncelle (Excel) |
| Alt+= | Otomatik toplam (Excel) |
| Alt+↓ | Hücrenin açılır listesini aç (Excel) |
| Shift+F2 | Hücre notu ekle / düzenle (Excel) |
| Ctrl+PageDown / Ctrl+PageUp | Sonraki / önceki sayfa (Excel) |
| Ctrl+Shift+L | Filtreyi aç / kapat (Excel) |
| Alt+Enter | Hücre içinde satır sonu (Excel) |
| Ctrl+Shift+1 / 4 / 5 | Sayı / para (₺) / yüzde biçimi (Excel) |
| F2 / çift tık | Formül hücresini düzenle (Excel) |
| ↑ ↓ / Tab / Enter / Esc | Formül önerisi açıkken: gezin / tamamla / tamamla / kapat (Excel) |
| Tab | Tabloda sonraki hücre (Word) |
| Ctrl+K | Bağlantı ekle / düzenle (Word) |
| Ctrl+Enter | Sayfa sonu (Word) |
| Ctrl+Shift+= | Üst simge (Word; alt simge için kısayol yok, Ctrl+= yakınlaştırır) |
| Ctrl+tık | Bağlantıyı aç (Word) |
| Ctrl++ / Ctrl+− / Ctrl+0 | Yakınlaştır / uzaklaştır / sıfırla (Ctrl+tekerlek de çalışır) |
| Shift+ok / Shift+tık | Çoklu hücre seçimi (Excel) |
| Sağ tık | Satır / sütun / hücre menüsü (Excel) |

## Sınırlamalar

Yazdırma / PDF: Excel yalnızca etkin sayfayı basar, kâğıt A4'tür, yazdırma alanı ve satır / sütun başlığı yinelemesi yoktur; hücrenin dışına taşan uzun metin Excel'deki gibi komşu boş hücreye yayılmaz, kırpılır. Word'de resim sayfadan uzunsa sayfaya sığdırılmaz. Sistem yazdırma penceresi (Ctrl+P) otomatik testle doğrulanamadı: üretim PDF'iyle aynı sayfa düzeni ve kenar kutuları denendi, ancak pencerenin kendisi elle denenmelidir. Yazım denetimi: Türkçe sözlük işletim sisteminindir (Windows'ta Türkçe dil paketi yoksa Chromium sözlüğü indirir), Türkçe öneri üretilmez; sözlük indirmesi çevrimdışıyken yapılamaz. Otomatik kurtarma: kurtarılan Excel belgesinde "parolayı dosyada sakla" işaretli SQL bağlantılarının parolası kopyada bulunmadığı için, kurtarılan belge kaydedilirse parola yeniden sorulur ve dosyaya yazılmaz (yeniden girip kaydetmek gerekir).

Basit bir editördür: Word'de iç içe tablolar, bölümler (yalnızca son bölümün sayfa düzeni okunur / yazılır), ilk sayfa ve çift sayfa için farklı üstbilgi / altbilgi (okunmaz; açılışta uyarı verilir), üstbilgi / altbilgideki resim, köprü ve tablolar, sütunlu sayfa düzeni ve gerçek sayfalama (içerik tek uzun sayfa olarak akar; sayfa sayısı tahmindir) desteklenmez; Bul / Değiştir üstbilgi ve altbilgide aramaz; yatay yöne geçerken kenar boşlukları döndürülmez; tablo genişliği sayfa içerik genişliğiyle sınırlanır, `gridBefore` / `gridAfter` kullanan satırlar ve tabloda soldan yaslama dışındaki hizalamalar yok sayılır; resimlerde kırpma, döndürme, metin kaydırma (yüzen yerleşim) ve alt metin yoktur, uzak (http) resimler yapıştırılırken gömülmez; `.emf` / `.wmf` / `.svg` resimler açılırken atlanır; alan kodlu (`HYPERLINK` alanı) bağlantılar ve belge içi bağlantılar düz metin olur; iç içe liste düzeyleri tek düzeye iner; satır aralığı / girinti yalnızca belgede açıkça yazılmış değerlerle okunur (stillerden gelenler yok sayılır). Bu Word sürümü Microsoft Word ile açılarak doğrulanmadı (makinede Word yok); yazılan .docx'in XML'i ve `docx` kütüphanesi ile okuma-yazma turu denendi. Excel'de grafik yoktur; sayı biçimlerinde saat, bilimsel gösterim ve koşullu bölümler gösterilmez (kodları dosyada korunur), tarihler hücrede `gg.aa.yyyy` metni olarak tutulduğu için tarih biçimleri yalnızca bu metinlere ve tarih seri numaralarına uygulanır; ay/gün adları Türkçe gösterilir, Excel'de açınca dil ayarına göre değişebilir. Kaydırılmış hücrede elle verilen satır yüksekliği içerikten küçükse satır yine de içeriğe sığacak kadar uzar; kenarlık rengi sabit gridir (renk seçimi yok); birleşme kopyalanırken doldurma tutamacı birleşmeleri çoğaltmaz. Formül desteği yukarıdaki işlevlerle sınırlıdır (tanınmayan işlevler #AD? gösterir, ancak dosyada korunur ve Excel'de hesaplanır). Formül içinde sayı literallerinde ondalık ayırıcı nokta kullanılır (`1.5`; virgül bağımsız değişken ayırır); `METNEÇEVİR` biçim kodları Türkçe uygulamaya göre yazılır, Excel'de açınca dil ayarına göre farklı sonuç verebilir; tarih işlevleri yalnızca `gg.aa.yyyy` (ve `yyyy-aa-gg`) metinlerini tanır, saat bölümü yok sayılır; tüm sütun/satır başvuruları (`A:A`), adlandırılmış aralıklar ve dizi formülleri yoktur. "İnce" yazı yalnızca Light yüzü olan yazı tiplerinde (Calibri, Segoe UI) dosyaya yazılır. .xls ve .csv biçimlerinde hücre biçimleri kaydedilmez (.xls'te birleşmeler yazılır, .csv'de yazılmaz).

SQL Server: yalnızca SQL Server bağlantıları desteklenir (OLAP küpleri, metin/web kaynakları ve ODBC DSN adları çözülmez; DSN'li dosyalarda sunucu adı elle girilir). Power Query sorgularından yalnızca `Sql.Database(...)` kaynağı, `Query="..."` ya da `Schema/Item` gezintisi çıkarılabilir; dönüşümler (filtre, birleştirme vb.) aktarılmaz, komut gerekirse elle düzenlenir. Sorgu sonucu tablo sınırıyla (5000 satır × 256 sütun) kırpılır. .xls / .csv olarak kaydedilince bağlantılar yazılmaz. Sorgu alanı satır/sütun ekleme-silmeyle kayar, sürükleyerek taşımada güncellenmez.

Açılır liste: yalnızca liste türü doğrulama düzenlenir; adlandırılmış aralık ya da formül (`=DOLAYLI(...)`) kaynaklı listeler ve Excel'in giriş iletisi / hata iletisi metinleri düzenlenmez (dosyada korunur). Elle yazılan liste en çok 255 karakter olabilir (Excel sınırı); daha uzun listeler bir aralığa yazılmalıdır. Liste alanı kopyala-yapıştır ve doldurma tutamacıyla çoğalmaz, sürükleyerek satır/sütun taşımada güncellenmez. .xls / .csv olarak kaydedilince listeler yazılmaz.

Gizleme, filtre, dondurma, koşullu biçim: Filtre ölçütleri (seçilen değerler) dosyaya yazılmaz; yalnızca filtre aralığı ve gizli satırlar yazılır, dosya yeniden açıldığında gizli satırlar filtre ölçütsüz kalır. Yalnızca değer listesi filtresi vardır (metin/sayı/tarih filtreleri, renge göre filtre yok). Süzülmüş aralıkta kopyalama gizli satırları da alır. Filtre aralığı ve koşullu biçim aralıkları satır/sütun ekleme-silmeyle kayar, sürükleyerek taşımada yerinde kalır. Yinelenen/benzersiz kuralları dosyaya Excel'de "Formül" türünde (aynı sonuçla) yazılır; veri çubuğu, simge kümesi ve tanınmayan kurallar çizilmez ama dosyada aynen korunur. Boş hücreler "hücre değeri" kurallarıyla eşleşmez (Excel'den farklı). Dondurulan satır/sütun sayısı satır/sütun eklenince kaymaz (Excel gibi). .xls / .csv olarak kaydedilince bunların hiçbiri yazılmaz. Bu özellikler Excel ile doğrulanmadı (makinede Excel yok); dosya yapısı ExcelJS ile okuma-yazma turu testiyle denendi.

Hücre notları ve sekmeler: Not kutusu düz metindir (yazı biçimi, kutu boyutu ve konumu dosyaya yazılmaz; Excel'de varsayılan kutu boyutuyla açılır). Bul çubuğu ve Değiştir notların içinde aramaz. Dosyada hücre öğesi (`<c>`) bulunmayan notlu hücreler (ExcelJS sınırı) okunamayabilir; Yazgaç yazarken değersiz notlu hücreleri öğeyle birlikte yazar. Sürükleyerek satır/sütun taşıma, sıralama ve ekle-sil notu kaydırır; ancak birleştirme notu çapaya taşımaz. Dosyadaki "çok gizli" (`veryHidden`) sayfalar gizli kalır ve menüden gösterilemez (tekrar kaydedince korunur); gizli sayfalar Bul'da aranmaz. Sekme rengi yalnızca düz RGB renkleri okur (tema renkli sekmeler renksiz görünür ve renk kaydedilmez). .xls / .csv olarak kaydedilince notlar, sekme renkleri ve gizli sayfa durumu yazılmaz. Bu özellikler Excel ile doğrulanmadı (makinede Excel yok); ExcelJS ile okuma-yazma turu testiyle denendi.

## Dosyalar

- `main.js` – Electron ana süreç, menü, dosya diyalogları, komut satırı / çift tık ile dosya açma (tek örnek, çok pencere), yazdırma / PDF, yazım denetimi ayarı, otomatik kurtarma dosyaları
- `office.js` – Word/Excel okuma-yazma mantığı (.xlsx için `exceljs`, .xls/.csv için `xlsx`, .docx için `docx` + ham XML okuma)
- `veri-baglanti.js` – .xlsx içindeki SQL Server bağlantılarını, sorgu tablolarını ve Power Query tanımlarını okur; kaydederken geri yazar
- `sql.js`, `sql-sorgu.ps1` – SQL Server sorgularını Windows'taki .NET SqlClient ile (PowerShell üzerinden) çalıştırır
- `renderer.js` – Arayüz (Word ve Excel editörleri)
- `isitma.js` – Arka planda çalışan ısıtma süreci: açılışta ağır kütüphaneleri (`exceljs`, `xlsx`, `mammoth`, `docx`) önceden yükleyip disk önbelleğine alır, sonra kendiliğinden çıkar (açılışı hızlandırmak için)
- `index.html`, `style.css` – Arayüz yapısı ve görünümü (baskı görünümü `@media print` kurallarıyla)
- `build/` – Uygulama simgesi (icon-kaynak.png kaynağı, üretilen icon.png ve icon.ico), başlangıç ekranı logosu (logo.jpg) ve simge üretme betiği (make-icon.js)
- `kisayol-olustur.bat` – Masaüstü kısayolu oluşturur
- `kayit.ps1`, `kayit-ekle.bat`, `kayit-kaldir.bat` – Windows kaydı (Yüklü uygulamalar, Varsayılan uygulamalar, Birlikte aç) ekler / kaldırır
- `build/baslatici.cs` – `Yazgac.exe` başlatıcısının kaynağı (kayıt sırasında derlenir; exe git'e eklenmez)
- `ornekler/` – Test için oluşturulmuş örnek belgeler

## Kullanıcı verisi

Uygulama yalnızca Electron'un kullanıcı veri klasörüne (Electron `userData`; geliştirmede `%APPDATA%\yazgac`) yazar; proje / kurulum klasörüne yazmaz:

- `ayarlar.json` – yazım denetimi tercihi (açık / kapalı, diller)
- `kurtarma\<oturum-kimliği>.json` – kaydedilmemiş belgelerin otomatik kurtarma kopyaları (ilk satır üst veri, ikinci satır belge verisi)
- Sözlüğe eklenen kelimeler ve indirilen yazım sözlükleri (`Dictionaries`) Chromium tarafından aynı klasörde tutulur
