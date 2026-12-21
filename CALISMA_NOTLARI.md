# Servis Hakediş — Çalışma Notları

Bu dosya, Mac'te Claude ile yapılan çalışmanın özetidir. Windows'ta Claude'a
"CALISMA_NOTLARI.md dosyasını oku, kaldığımız yerden devam edelim" demen yeterli.

Son güncelleme: 21.12.2026

## Bağlam

- Proje: İş yerindeki servis hakediş uygulaması (C# Windows Forms, .NET Framework).
- Mentör kodu GitHub'a yükledi: https://github.com/melisbattaloglu/Servis_Hakedis
- Yapılacak işler, repodaki **Issue #1**'de yazıyordu (başlığı "23.11.2026").
- **GitHub'daki projeye hiç dokunulmadı.** Bütün değişiklikler yerel kopyada; commit ve push yapılmadı.
  Yükleme birlikte yapılacak.
- Bu klasörde `.git` var. Mentörün orijinaline göre değişiklikleri görmek için: `git status` ve `git diff`.

---

## 3. aşama (21.12.2026): Tam Modüler Veri, Profil Yönetimi ve Canlı Veri Düzenleyici

İstek: "Verileri statik değil modüler yapmak, istenildiği an tüm verileri ve kuralları kod derlemeden değiştirebilmek."

### Ne eklendi / değişti

1. **Çekirdek kurallar tamamen dinamikleştirildi (`Cekirdek/`):**
   - `HizmetTurleri`, `Tarifeler` ve `AracSiniflari` sabit/salt-okunur olmaktan çıkarılıp `HakedisKurallari` modeli üzerinden çalışma anında değiştirilebilir hale getirildi.
   - Yeni hizmet türleri (özel tarife, takvim türü, çarpan/bölen katsayısı, kısa kodlar, rapor grubu), yeni araç sınıfları (örn. 16, 35 kişilik vb.) ve tarife eş anlamlıları kod değiştirmeden eklenebilir.
   - İsteğe bağlı **"Ara km değerlerini bir üst barem kademesine yuvarla"** (`BaremAralikEslestir`) kuralı eklendi (varsayılan kapalı; Excel `SUMIFS` tam eşleşmesi korunur).
   - `HakedisHesaplayici` tüm kuralları dışarıdan (`HakedisKurallari` / `HakedisAyarlari.Kurallar`) alır.
2. **Kalıcı Profil & Parametre Deposu (`Veri/ParametreDeposu.cs`):**
   - Farklı dönem veya sözleşmeler için birden fazla profil (*"Varsayılan"*, *"2027 Ocak Tarifesi"* vb.) oluşturulup kaydedilebilir (`%AppData%\ServisHakedis\Profiller\`).
   - Profiller XML veya Excel (`.xlsx`) olarak dışa aktarılabilir; mevcut `HAKEDIS.xlsm`, veri şablonu veya JSON dosyalarından tek tıkla tarife/takvim/hat içe aktarılabilir.
   - Barem fiyatlarına tek tıkla **yüzdesel toplu zam / indirim (%)** uygulanabilir.
   - Kaynakta eksik olan tarife, takvim ve hat tabloları aktif profilden otomatik tamamlanabilir veya profildeki tarifelerin kaynaktaki eski tarifeleri ezmesi seçilebilir.
3. **Parametre, Tarife ve Kural Yönetimi Ekranı (`Arayuz/ParametreYonetimForm.cs`):**
   - Hem ilk ekrandan (`Form1`) hem de `HakedisForm` üst çubuğundan açılır (6 sekme):
     1. *Barem & Tarifeler* (düzenleme, toplu % zam/indirim, Excel/JSON içe-dışa aktarma)
     2. *Hizmet Türleri & Sınıflar* (hizmet ekleme/düzenleme, katsayılar, araç sınıfları, tarife eş anlamlıları)
     3. *Takvim & Genel Oranlar* (12 aylık iş günleri matrisi, KDV, tevkifat, sınıf bazlı ring km ücretleri)
     4. *Hat Listesi* (fazla mesai hat-km tablosu)
     5. *GPS Ekranı (1 Tek & Fiyat Listesi)* (`Form1`'deki sabit `N → Normal, 20` / `V1 → Vardiya, 20` eşleştirmeleri ve `FiyatListesi.xlsx` satırlarını uygulama içinden düzenleme)
     6. *Sütun Eşleştirme & SQL Sorguları* (`SutunEslestirme.txt`, `HakedisSorgulari.sql` ve `Form1` SQL sorgularını uygulama içinden düzenleme)
4. **Canlı Veri Düzenleyici (`Arayuz/VeriDuzenleyiciForm.cs` & `Veri/VeriTabloDonusturucu.cs`):**
   - `HakedisForm` üzerindeki **"Verileri Düzenle..."** düğmesiyle yüklenen kaynaklardaki **10 tablonun tamamı** (`Araclar`, `Tarifeler`, `Takvim`, `Ayarlar`, `Hatlar`, `Ring`, `Fazla Mesai`, `Ekstra`, `Ek Kalemler`, `Calisma Gunleri`) uygulama içinde hücre hücre değiştirilebilir, satır eklenip silinebilir, hiç dış dosya olmadan sıfırdan veri girilebilir, `.xlsx` veya `.json` olarak kaydedilip anında hesaplatılabilir.
5. **İlk Ekran (`Form1.cs`) statik kodlardan arındırıldı:**
   - Sabit geliştirici dosya yolu (`C:\Users\a15583\...`), sabit `switch` (`ConvertVardiyaKoduToExcelKey`), sabit `46/27/19` metin kontrolü ve sabit plaka/veri SQL sorguları kaldırılıp `ParametreDeposu.AktifProfil.GpsAyarlari`'na bağlandı.

Yeni eklenen dosyalar (eski tip `.csproj` kullanılıyorsa projeye eklenmeli):
- `Veri/ParametreDeposu.cs`
- `Veri/VeriTabloDonusturucu.cs`
- `Arayuz/ParametreYonetimForm.cs`
- `Arayuz/VeriDuzenleyiciForm.cs`

---

## 2. aşama (21.12.2026): HAKEDIS Excel'inin mantığı + modüler veri + kolay SQL

İstek: "Uygulamanın çalışma mantığını HAKEDIS_2026.xlsm gibi yap, SQL bağlamayı kolaylaştır,
her türlü dosya / veri tipi okunabilsin."

### Ne değişti (kısaca)

1. **Yeni ekran: "Hakediş (Excel Mantığı)"**
   - Giriş ekranındaki mavi düğmeyle açılır. Dosya: `Arayuz/HakedisForm.cs`.
   - Kaynak ekle (dosya, klasör, SQL) → **Hesapla** → sekmelerde sonuç → **Excel'e Aktar**.
   - Sekmeler: Araç Hakedişleri, Hesap Detayı, Uyarılar, Servis Raporu, SMS Metinleri.
   - Eski GPS / "1 Tek" ekranı olduğu gibi duruyor.
2. **Hesap, Excel'deki formüllerle aynı:** `Cekirdek/HakedisHesaplayici.cs`. Ayrıntısı aşağıda.
3. **Her türlü veri:** Kaynaklar şunlar olabilir:
   - HAKEDIS Excel'inin kendisi (.xlsm/.xlsx)
   - Uygulamanın veri şablonu
   - CSV / TXT / TSV, JSON, XML
   - Bunları içeren bir klasör
   - SQL Server

   Birden fazla kaynak birleştirilebilir; örneğin araçlar SQL'den, tarifeler Excel'den gelebilir.
4. **SQL kolaylığı:** **Bağlantı Ayarları** ekranı (`Arayuz/BaglantiAyarlariForm.cs`).
   - Sunucu yazılır, "Listele" ile veritabanı seçilir, Windows veya SQL kullanıcısı seçilir.
   - **Test Et** ve **Kaydet** ile ayar kaydedilir. App.config'i elle düzenlemek gerekmez.
   - Şifre hiçbir dosyaya yazılmaz.
   - Sorgular `SQL/HakedisSorgulari.sql` dosyasında, bölüm bölüm yazılır. `@Donem`, `@Yil`, `@Baslangic` ve `@Bitis` parametreleri kullanılabilir.

### Yeni klasörler ve dosyalar

| Dosya | Ne işe yarar |
|---|---|
| `Cekirdek/Modeller.cs` | Hesabın girdileri: araç, barem, hat, ring, FM, ekstra, ek kalem, takvim, ayarlar |
| `Cekirdek/Sonuclar.cs` | Sonuç sınıfları: araç hakedişi, detay satırı, uyarı, servis raporu |
| `Cekirdek/HizmetTurleri.cs` | NORMAL / NORMAL 1 / NORMAL 2 / VARDİYA 1 / VARDİYA 2 / TEKNOKENT kuralları (tablo hâlinde) |
| `Cekirdek/BaremTablosu.cs` | Barem fiyatı arama (Excel'deki SUMIFS) |
| `Cekirdek/HakedisHesaplayici.cs` | Hesabın tamamı; arayüzden ve veri kaynağından bağımsız |
| `Cekirdek/MetinYardimcisi.cs` | Sayı, tarih, sınıf, plaka okuma (1.250,50 / 1250.50 / %20 / "Otobüs" / "06 abc 123"…) |
| `Veri/VeriKaynaklari.cs` | `IHakedisVeriKaynagi`, `ITabloKaynagi` arayüzleri, kaynak birleştirme |
| `Veri/TabloKaynaklari.cs` | Excel, CSV, XML, JSON, SQL ve klasör okuyucuları; dosya türüne göre kaynak seçen fabrika |
| `Veri/HakedisExcelKaynagi.cs` | HAKEDIS_2026.xlsm düzenini doğrudan okur |
| `Veri/HakedisTabloEslestirici.cs` | Tabloları adına veya sütunlarına bakarak modele çevirir |
| `Veri/SutunEslestirme.cs` | Tablo ve sütun adlarının eş anlamlıları |
| `Veri/BaglantiYoneticisi.cs` | SQL bağlantı ayarını okur, kaydeder ve test eder |
| `Raporlama/SonucTablolari.cs` | Ekran ve Excel için tablolar, SMS metni (yalnızca metin, gönderim yok) |
| `Raporlama/HakedisExcelRaporu.cs` | Biçimli Excel raporu (5 sayfa) |
| `Raporlama/SablonOlusturucu.cs` | Boş veri şablonu, örnek veri, örnek SQL dosyası |
| `Arayuz/HakedisForm.cs` | Yeni ekran. Designer dosyası yok; kontroller kodda oluşturuluyor |
| `Arayuz/BaglantiAyarlariForm.cs` | Bağlantı ayarları ekranı. Designer dosyası yok |
| `SQL/HakedisSorgulari.sql` | Örnek sorgu dosyası. Hepsi yorum satırında; tablolarınıza göre açılacak |
| `Sablonlar/Hakedis_Veri_Sablonu.xlsx` | Boş veri şablonu (uygulamadan da oluşturulabilir) |
| `Sablonlar/Hakedis_Ornek_Veri.xlsx` | Uydurma örnek veri, denemek için |
| `Ayarlar/SutunEslestirme.ornek.txt` | Farklı sütun adlarını kod değiştirmeden tanıtmak için örnek |

Form1 değişiklikleri:
- Bağlantı kodu `BaglantiYoneticisi`'ne taşındı.
- Bağlanılamayınca "Bağlantı ayarlarını aç / Tekrar dene / Devam et" seçenekleri çıkıyor.
- 2 yeni düğme eklendi: **Bağlantı Ayarları** ve **Hakediş (Excel Mantığı) Ekranını Aç**.

### Excel'den alınan hesap kuralları

Kaynak: HAKEDIS_2026.xlsm'deki formüller birebir incelendi.

| Kalem | Formül | Excel'deki yeri |
|---|---|---|
| Hizmet tutarı | gün × barem(tarife, dönem, km, sınıf) × tek sefer / 2 | TUTAR O/S/W/AA/AE/AI |
| Gün | Plakaya özel "erken çıkış gün sayısı" varsa o, yoksa AYARLAR'daki aylık iş günü | TUTAR I/J/K, AYARLAR K1:V6 |
| NORMAL, NORMAL 1, NORMAL 2 | AKINCI baremi; NORMAL iş günü | |
| VARDİYA 1 / 2 | VARDİYA baremi; VARDİYA 1 / VARDİYA 2 iş günü | |
| TEKNOKENT | Araca özel barem varsa o (AYARLAR AM:AN), yoksa TEKNOKENT baremi | |
| Hafta sonu ilave | vardiya baremi (Vardiya 1 km) × ilave tek sefer / 2 | BAŞLIKLAR W, X |
| Ring | günlük km × km ücreti × gün + ilave sefer × 4 × km ücreti | RING S–Y |
| Fazla mesai | Sefer başına FAZLAMESAİ baremi; km hat listesinden; yalnızca dönem ayındaki seferler | FMESAI, ARAC K |
| Ekstra çalışma | gün × tek / 2 × barem, ya da elle yazılmış tutar (sticker vb.); kesinti ayrı | EXSTRA 1/2 |
| Matrah | normal + vardiya + teknokent + ring + FM + hafta sonu + vardiya yardım + ekstra − kesinti | ARAC P |
| KDV / tevkifat / genel toplam | KDV = matrah × %20; tevkifat = KDV × 5/10 (= matrah × %10); genel toplam = matrah + KDV − tevkifat (= matrah × 1,1) | SOLUCAN |

Excel'e özgü ayrıntılar (aynen korundu):
- Barem tablolarının AY sütunu `=$E$5` olduğu için tablolar her dönemde geçerli sayılıyor.
- ARAC sayfasında NORMAL 1, NORMAL 2, VARDİYA 1 ve VARDİYA 2 "Vardiya" sütununda toplanıyor.
- EXSTRA 1'de normal bacaklar, 5. satırdan sonra FAZLAMESAİ baremini kullanıyor. Uygulama hangi baremin kullanıldığını formül metninden okuyor.
- Servis raporundaki km tablosuna NORMAL 1 girmiyor, hafta sonu ilave giriyor.

Excel'den farklı olan tek nokta:
- Excel yalnızca TUTAR sayfasında listelenen plakaları hesaplar.
- Uygulama BAŞLIKLAR'daki bütün araçları hesaplar ve fark varsa "Bilgi" uyarısı verir.

### Doğrulama (Mac'te)

- WinForms projesi .NET 8 ve **C# 7.3** ile derlendi: **0 hata, 0 uyarı**.
- Test programında **187 kontrolün tamamı geçti**:
  - **Sayı, tarih, sınıf ve plaka okuma:**
    - 1.250,50 / 1250.50 / 1,5 / 1,250 / %20 / "Otobüs" / "27 kişilik"
    - 03.12.2026, Excel seri numarası, "Aralık", "V1"
  - **Elle hesaplanmış örnek:** Değerler kâğıt üstünde hesaplandı.
    - 46 kişilik, 40 km, 22 gün, 2 tek sefer = 22 × 6 × 2 / 2 = **132**
    - Genel toplam = matrah × 1,1
  - **Aynı veri 6 kaynaktan aynı sonucu verdi:**
    - Excel şablonu
    - CSV klasörü (`;` ayırıcı, virgüllü ondalık, ters sütun sırası, büyük harfli başlıklar)
    - JSON
    - XML
    - Birleşik kaynak: araçlar adı tanınmayan bir CSV'den `SutunEslestirme.txt` ile, gerisi Excel'den
    - Uzun biçim (SQL'den gelir gibi)
  - **HAKEDIS_2026.xlsm düzeni:**
    - Kopyasına uydurma 2 plaka yazıldı.
    - Uygulamanın sonucu, Excel formüllerini adım adım izleyen ayrı bir Python hesabıyla **birebir aynı çıktı**:
      - 06 TST 001: matrah 6.115,10
      - 06 TST 002: matrah 3.513,00
    - Kontrol edilenler: G…P sütunları, FM sefer sayısı ve genel toplam.
  - Eski `FiyatListesi.xlsx` de tarife olarak okunabiliyor.
  - Excel raporu incelendi: tablolar, formüllü toplam satırı, ₺ biçimi, imza alanı, yatay yazdırma.
- **Test edilmedi:**
  - Ekranlar (Mac'te WinForms çalışmıyor)
  - Gerçek SQL Server bağlantısı
  - Gerçek verili HAKEDIS dosyası (şablonda plakalar boş)
  - Excel'in kendisiyle yeniden hesaplatma

### İş bilgisayarında yapılacaklar

1. **Yeni dosyaları projeye ekle.** Repoda `.csproj` yok; mentörün projesi eski tip .csproj ise yeni dosyaları kendisi görmez.
   - Visual Studio → Solution Explorer → sağ tık → **Add → Existing Item**
   - `Cekirdek`, `Veri`, `Raporlama` ve `Arayuz` klasörlerindeki tüm `.cs` dosyalarını seç.
   - Ya da .csproj'a şunları ekle:
     ```xml
     <Compile Include="Cekirdek\*.cs" />
     <Compile Include="Veri\*.cs" />
     <Compile Include="Raporlama\*.cs" />
     <Compile Include="Arayuz\*.cs" />
     ```
2. **Referanslar** (Add Reference → Assemblies). Çoğu WinForms projesinde zaten vardır:
   - `System.Configuration`
   - `System.Xml.Linq`
   - `System.Data`

   ClosedXML zaten NuGet'te var. Kod ClosedXML'in eski ve yeni sürümlerinde çalışacak şekilde yazıldı.
3. Şu dosyaların özelliğinde **Copy to Output Directory → Copy if newer** seç:
   - `SQL\HakedisSorgulari.sql`
   - `TUSAS_logo.png`
   - `FiyatListesi.xlsx`
4. Derle → **Hakediş (Excel Mantığı) Ekranını Aç** → **Örnek Veriyle Dene**. Sonuçlar şöyle olmalı:
   - 06 ORN 001 matrahı 131,20
   - Toplam matrah 9.358,80
5. Gerçek HAKEDIS dosyasıyla dene:
   - **Dosya Ekle** ile HAKEDIS_2026.xlsm'yi seç → **Hesapla**.
   - Excel'deki ARAC sayfasının P sütunu (matrah) ile karşılaştır.
6. SQL:
   - **Bağlantı Ayarları** → sunucu → Listele → veritabanı → Test Et → Kaydet.
   - `SQL\HakedisSorgulari.sql` içinde kullanılacak bölümlerin yorumunu kaldırıp tablo adlarını düzelt.
   - **SQL Ekle** → **Hesapla**.

### Mentöre sorulacaklar (yeni)

1. HAKEDIS Excel'indeki kuralların uygulamada aynen kullanılması doğru mu? Özellikle şu Excel ayrıntıları:
   - Teknokent'in normal iş gününü kullanması
   - NORMAL 1'in servis raporuna girmemesi
2. Hangi veriler SQL'de var? (araç listesi, hat km'leri, fazla mesai kayıtları...) Tablo ve sütun adları neler?
3. TUTAR sayfasında olmayan ama BAŞLIKLAR'da olan araçlar ödenmemeli mi? Uygulama şu an hesaplıyor ve uyarıyor.
4. SMS: Excel makrosu SMS'i kurum içi bir servisle gönderiyordu. Uygulama yalnızca metni hazırlıyor, **göndermiyor**. Gönderim istenirse onaylı yöntem ne?

### Bilerek yapılmayanlar

- **SMS gönderimi yok.** Makrodaki gönderim adresi koda alınmadı.
- Gerçek kişi, telefon ve plaka verisi kodda, testte veya şablonda yok. Şablondaki plakalar ve isimler uydurma.
- **Tarifeler sayfasındaki sayılar örnektir.** Excel şablonundaki örnek sayılardan alındı; gerçek baremler yazılmalı.

---

## 1. aşama (25.11.2026): Issue #1 ve ilk iyileştirmeler

### Issue #1 (mentörün istedikleri)
1. **Boş sefer fiyatı**
   - Giriş veya çıkış "Boş Sefer" ise 1 boş sefer sayılır. Bu kural, mentörün özet SQL'indeki `OR` ile aynı.
   - Fiyat `FiyatListesi.xlsx` içindeki `Boş Sefer | -` satırından, araç kapasitesine göre alınır (19 Minibüs, 27 Midibüs, 46 Otobüs).
   - Detay modunda "Boş Sefer Tutarı" sütunu eklenir. "Toplam Tutar" = hakediş + boş sefer.
   - Özet modunda tutar `Toplam Boş Sefer × fiyat` olarak hesaplanır. Özet sorgusunda kapasite olmadığı için bu hesap yalnızca 3 araç tipinin boş sefer fiyatı aynıyken yapılır; şu an hepsi 500.
2. **TUSAŞ logosu:** Giriş ekranında sağ üstte `pictureBoxLogo` var. Logo exe'nin yanındaki `TUSAS_logo.png` dosyasından okunur. Dosya yoksa alan gizlenir.
3. **Excel'e Kaydet** butonu sonuç ekranında (`btnExcelKaydet`).
4. **İptal butonu** (`btnIptal`): Hesaplama `Task.Run` ile arka planda çalışır. İptal edilince `CancellationToken` tetiklenir ve `cmd.Cancel()` ile SQL sorgusu da durdurulur.

### Ek iyileştirmeler
- **Fiyatı bulunamayan satırlar:** Hesap sonunda nedenleriyle birlikte uyarı çıkar. Bu satırlar tabloda kırmızı gösterilir.
- **Genel toplam:** Tablonun altındaki `lblToplam` etiketinde satır sayısı ve tutar toplamları gösterilir.
- **Biçimli Excel çıktısı:**
  - Başlık, logo
  - Formüllü GENEL TOPLAM satırı
  - ₺ ve tarih biçimleri
  - İmza alanları
  - Yatay yazdırma
- **Fiyat listesinin yeri:** Önce exe klasöründe, sonra eski sabit yolda aranır. İkisinde de yoksa kullanıcıya dosya seçtirilir.
- **Bağlantı ayarı:** Bağlantı koda yazılmıyor. Açılışta test ediliyor; 2. aşamada Bağlantı Ayarları ekranı eklendi.

### Mentöre sorulacaklar (1. aşamadan)
1. Bir seferde giriş "1 Tek", çıkış "Boş Sefer" ise şu an ikisi de ödeniyor. Bu doğru mu?
2. "1 Tek (GPS Hatalı)" seferler normal sefer gibi ödeniyor. Bu bilerek mi yapıldı?
3. Eski ekran her hattı 20 km fiyatından hesaplıyor. Yeni ekranda km, araç listesinden veya hat tablosundan geliyor.
4. GitHub'a nasıl yüklenmeli: ayrı bir branch ve PR olarak mı, yoksa doğrudan mı?

## Sonra yapılabilecekler

- Eski GPS ekranının verisini ("1 Tek" sayıları) yeni hesaba bağlamak. Örneğin SQL'den gelen sefer sayısı, gün = 1 olacak şekilde aktarılabilir.
- Hakediş geçmişini veritabanına kaydetmek ve aylar arasında karşılaştırmak.
- Repoyu tamamlamak: `.sln`, `.csproj`, `Program.cs`, `.gitignore`.
- Kontrolleri anlamlı isimlerle yeniden adlandırmak (`button1` → `btnHesapla` gibi).
- Hesaplayıcı için Windows'ta gerçek birim test projesi (Mac'teki test programı repoda değil).

## Teknik notlar (Claude için)

- `.cs` dosyaları **UTF-8 BOM ve CRLF** satır sonu kullanıyor. Bu korunmalı, yoksa `git diff` her satırı değişmiş gösterir.
- Hedef .NET Framework olduğu için **C# 7.3** ile uyumlu yazıldı: `out var`, tuple ve nullable reference type kullanılmadı.
- ClosedXML çağrıları sürümden bağımsız: `DataType`, `GetDouble`, `CachedValue`. `XLCellValue` kullanılmadı.
- Mac'teki doğrulama projeleri repoda değil; geçici klasördeydi:
  - net8.0-windows derleme projesi
  - net8.0 konsol test programı
  - Python ile Excel formülü kontrolü
- Kullanıcı GitHub'a kendisi yükleyecek: **sormadan commit veya push yapılmamalı.**
