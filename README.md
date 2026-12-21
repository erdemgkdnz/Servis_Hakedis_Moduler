# Servis Hakediş Uygulaması (Modüler Sürüm)

C# Windows Forms (.NET Framework / C# 7.3 uyumlu) servis hakediş hesaplama ve yönetim uygulaması.

## Özellikler

- **Tam Modüler Kural ve Veri Yönetimi (`Arayuz/ParametreYonetimForm.cs`):**
  - Kod derlemeden (build almadan) tüm **barem tarifeleri**, **hizmet türleri** (tarife, takvim türü, çarpan/bölen katsayıları, kısa kodlar), **araç sınıfları** (46/27/19 veya özel kapasiteler), **12 aylık iş günü takvimi**, **hat listesi**, **ring km ücretleri**, **GPS vardiya kodu eşleştirmeleri**, **FiyatListesi.xlsx**, **sütun eşleştirmeleri** ve **SQL sorguları** uygulama içinden değiştirilebilir.
  - Farklı dönem ve sözleşmeler için **profil yönetimi** (*Kaydet, Farklı Kaydet, XML/Excel İçe & Dışa Aktar*).
  - Barem ve fiyat listelerine tek tıkla **yüzdesel toplu zam / indirim (%)** uygulama.
- **Canlı Veri Düzenleyici (`Arayuz/VeriDuzenleyiciForm.cs`):**
  - Yüklenen kaynaklardaki veya sıfırdan girilen tüm tabloları (`Araclar`, `Tarifeler`, `Takvim`, `Ayarlar`, `Hatlar`, `Ring`, `Fazla Mesai`, `Ekstra`, `Ek Kalemler`, `Calisma Gunleri`) uygulama içinde hücre hücre düzenleme, `.xlsx` / `.json` olarak dışa aktarma ve anında yeniden hesaplatma.
- **Çoklu Veri Kaynağı Desteği (`Veri/`):**
  - `HAKEDIS_2026.xlsm` düzeni, veri şablonu (`.xlsx`), `CSV / TXT / TSV`, `JSON`, `XML`, klasör ve `SQL Server` kaynaklarını tek başına veya birleştirerek okuma.
- **Biçimli Raporlama (`Raporlama/`):**
  - Araç Hakedişleri Özeti, Hesap Detayı, Uyarılar, Servis Raporu ve SMS Metinleri sekmeleri ile formüllü/biçimli Excel çıktısı.

Ayrıntılı kurulum ve teknik notlar için `CALISMA_NOTLARI.md` dosyasına bakabilirsiniz.