using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;

namespace Servis_Hakedis_Uygulamasi
{
    /// <summary>Veri setleri (tablo türleri). Her kaynak bu tablolardan istediklerini verebilir.</summary>
    public static class VeriSetleri
    {
        public const string Ayarlar = "Ayarlar";
        public const string Takvim = "Takvim";
        public const string Tarifeler = "Tarifeler";
        public const string Araclar = "Araclar";
        public const string AracHizmetleri = "AracHizmetleri";
        public const string Hatlar = "Hatlar";
        public const string Ring = "Ring";
        public const string FazlaMesai = "FazlaMesai";
        public const string Ekstra = "Ekstra";
        public const string EkKalemler = "EkKalemler";
        public const string CalismaGunleri = "CalismaGunleri";

        public static readonly string[] Tumu =
        {
            Ayarlar, Takvim, Tarifeler, Araclar, AracHizmetleri, Hatlar, Ring, FazlaMesai, Ekstra, EkKalemler, CalismaGunleri
        };
    }

    /// <summary>
    /// Tablo ve sütun adlarının eş anlamlıları. Kaynaktaki sütun adı bunlardan biriyse (büyük/küçük harf,
    /// Türkçe karakter, boşluk ve noktalama farkı gözetilmeden) eşleşir. Sütun sırası önemsizdir.
    ///
    /// Kurumunuzdaki farklı adları kod değiştirmeden eklemek için uygulama klasörüne
    /// "SutunEslestirme.txt" koyun (örnek: Ayarlar\SutunEslestirme.ornek.txt).
    /// </summary>
    public class SutunEslestirmeAyarlari
    {
        public const string DosyaAdi = "SutunEslestirme.txt";

        private readonly Dictionary<string, List<string>> tabloAdlari = new Dictionary<string, List<string>>();
        private readonly Dictionary<string, List<string>> alanlar = new Dictionary<string, List<string>>();

        public static SutunEslestirmeAyarlari Varsayilan()
        {
            SutunEslestirmeAyarlari a = new SutunEslestirmeAyarlari();

            a.Tablo(VeriSetleri.Ayarlar, "Ayarlar", "Ayar", "Settings", "Parametreler", "Genel Ayarlar");
            a.Tablo(VeriSetleri.Takvim, "Takvim", "İş Günleri", "Calisma Takvimi", "Gün Sayıları", "Aylık İş Günü");
            a.Tablo(VeriSetleri.Tarifeler, "Tarifeler", "Tarife", "Barem", "Baremler", "Barem Ücretler", "Fiyat Listesi", "Fiyatlar");
            a.Tablo(VeriSetleri.Araclar, "Araclar", "Araçlar", "Araç Listesi", "Başlıklar", "Servisler", "Araç", "Vehicles");
            a.Tablo(VeriSetleri.AracHizmetleri, "Arac Hizmetleri", "Araç Hizmetleri", "Hizmetler", "Seferler", "Güzergahlar");
            a.Tablo(VeriSetleri.Hatlar, "Hatlar", "Hat Listesi", "Hat", "Güzergah Listesi");
            a.Tablo(VeriSetleri.Ring, "Ring", "Ringler", "Ring Seferleri");
            a.Tablo(VeriSetleri.FazlaMesai, "Fazla Mesai", "FMesai", "FM", "Fazla Mesailer", "Fazla Mesai Seferleri");
            a.Tablo(VeriSetleri.Ekstra, "Ekstra", "Extra", "Exstra", "Ekstra Çalışma", "Farklı Çalışma", "Exstra Farklı Çalışma");
            a.Tablo(VeriSetleri.EkKalemler, "Ek Kalemler", "Kesintiler", "Kesinti", "Ek Ödemeler", "Vardiya Yardım");
            a.Tablo(VeriSetleri.CalismaGunleri, "Calisma Gunleri", "Çalışma Günleri", "Erken Çıkış", "Gün Düzeltme", "Plaka Günleri");

            // Ortak alanlar
            a.Alan("*.Plaka", "Plaka", "Araç Plakası", "Plaka No", "Plate", "Arac Plaka");
            a.Alan("*.Sinif", "Sınıf", "Araç Sınıfı", "Sinifi", "Koltuk", "Koltuk Sayısı", "Kapasite", "Servis Kapasitesi", "Araç Tipi");
            a.Alan("*.Aciklama", "Açıklama", "Not", "Notlar", "Detay", "Description");
            a.Alan("*.Km", "Km", "Kilometre", "Mesafe", "Barem Km");
            a.Alan("*.Gun", "Gün", "Gün Sayısı", "Çalışma Günü", "İş Günü");
            a.Alan("*.Donem", "Dönem", "Ay", "Hakediş Ayı", "Month");
            a.Alan("*.Tur", "Tür", "Tip", "Hizmet", "Hizmet Türü", "Kalem", "Çalışma Türü");

            // Ayarlar (Ayar | Değer şeklinde veya tek satır)
            a.Alan("Ayarlar.Ad", "Ayar", "Ad", "Parametre", "Anahtar", "Key", "Name");
            a.Alan("Ayarlar.Deger", "Değer", "Value", "Deger");
            a.Alan("Ayarlar.Donem", "Dönem", "Ay", "Hakediş Ayı");
            a.Alan("Ayarlar.Yil", "Yıl", "Hakediş Yılı", "Year");
            a.Alan("Ayarlar.KdvOrani", "KDV Oranı", "KDV", "KDV %");
            a.Alan("Ayarlar.TevkifatOrani", "Tevkifat Oranı", "Tevkifat", "KDV Tevkifat Oranı");
            a.Alan("Ayarlar.RingIlaveSeferKm", "Ring İlave Sefer Km", "İlave Sefer Km");
            a.Alan("Ayarlar.VarsayilanIsGunu", "Varsayılan İş Günü", "İş Günü", "Çalışma Günü");
            a.Alan("Ayarlar.RingKmUcreti", "Ring Km Ücreti", "Ring Ücreti", "Ring");

            // Takvim
            a.Alan("Takvim.Tur", "Tür", "Hizmet", "Çalışma Türü", "Vardiya");
            a.Alan("Takvim.Gun", "Gün", "İş Günü", "Gün Sayısı", "Çalışma Günü");

            // Tarifeler
            a.Alan("Tarifeler.Tarife", "Tarife", "Barem", "Tarife Adı", "Servis Tipi", "Hizmet");
            a.Alan("Tarifeler.Fiyat", "Fiyat", "Ücret", "Birim Fiyat", "Barem Ücret", "Tutar");

            // Araçlar
            a.Alan("Araclar.ServisNo", "Servis No", "Servis", "Servis Kodu", "Servis Numarası", "Hat No");
            a.Alan("Araclar.AdSoyad", "Ad Soyad", "Adı Soyadı", "Sürücü", "Şoför", "Firma", "Araç Sahibi", "Yüklenici");
            a.Alan("Araclar.Telefon", "Telefon", "Tel", "Cep", "GSM", "Cep Telefonu");
            a.Alan("Araclar.Bolge", "Bölge", "Semt", "Bölge/Hat", "Güzergah");
            a.Alan("Araclar.TeknokentOzelBarem", "Teknokent Özel Barem", "Teknokent Barem", "Özel Barem");
            a.Alan("Araclar.VardiyaIlaveTekSefer", "Vardiya İlave Tek Sefer", "İlave Vardiya Sefer", "Hafta Sonu İlave Sefer", "İlave Tek Sefer");

            // Araç hizmetleri (uzun biçim: Plaka | Hizmet | Km | Tek Sefer)
            a.Alan("AracHizmetleri.Tur", "Hizmet", "Hizmet Türü", "Tür", "Çalışma", "Vardiya Grubu", "Servis Tipi");
            a.Alan("AracHizmetleri.TekSefer", "Tek Sefer", "Tek", "Tek Seferi", "Sefer", "Sefer Sayısı", "Toplam 1 Tek");

            // Hatlar
            a.Alan("Hatlar.HatNo", "Hat No", "Hat", "Hat Kodu", "No");
            a.Alan("Hatlar.HatAdi", "Hat Adı", "Ad", "Güzergah", "Hat Ismi");

            // Ring
            a.Alan("Ring.GunlukKm", "Günlük Km", "Km", "Toplam Km");
            a.Alan("Ring.GunSayisi", "Gün Sayısı", "Gün");
            a.Alan("Ring.IlaveSefer", "İlave Sefer", "Ek Sefer");
            a.Alan("Ring.IlaveKm", "İlave Km", "Ek Km");

            // Fazla mesai
            a.Alan("FazlaMesai.Tarih", "Tarih", "Sefer Tarihi", "Date");
            a.Alan("FazlaMesai.HatNo", "Hat No", "Hat", "Hat Kodu");

            // Ekstra
            a.Alan("Ekstra.Tarife", "Tarife", "Barem", "Çalışma Türü", "Tür");
            a.Alan("Ekstra.TekSefer", "Tek Sefer", "Tek", "Sefer");
            a.Alan("Ekstra.SabitTutar", "Sabit Tutar", "Tutar", "Ücret");
            a.Alan("Ekstra.Kesinti", "Kesinti");
            a.Alan("Ekstra.Aciklama", "Açıklama", "Bölge/Hat", "Çalışma", "Not");

            // Ek kalemler
            a.Alan("EkKalemler.Tur", "Tür", "Kalem", "Tip", "Hareket");
            a.Alan("EkKalemler.Tutar", "Tutar", "Ücret", "Miktar", "Kesinti");

            // Çalışma günleri
            a.Alan("CalismaGunleri.Tur", "Tür", "Hizmet", "Grup");
            a.Alan("CalismaGunleri.Gun", "Gün", "Gün Sayısı", "Erken Çıkış Gün Sayısı");

            return a;
        }

        /// <summary>Varsayılanlara uygulama klasöründeki ve kullanıcı ayarlarındaki SutunEslestirme.txt dosyasını ekler (varsa).</summary>
        public static SutunEslestirmeAyarlari Yukle(string klasor)
        {
            SutunEslestirmeAyarlari a = Varsayilan();
            if (!string.IsNullOrEmpty(klasor))
            {
                string yol = Path.Combine(klasor, DosyaAdi);
                if (File.Exists(yol))
                    a.DosyadanEkle(yol);
            }
            if (File.Exists(ParametreDeposu.KullaniciSutunEslestirmeDosyasi))
                a.DosyadanEkle(ParametreDeposu.KullaniciSutunEslestirmeDosyasi);
            return a;
        }

        /// <summary>
        /// Satır biçimi:
        ///   Araclar = MOBILEUNIT, ARAC_LISTESI          (tablo adı eş anlamlıları)
        ///   Araclar.Plaka = PLATE, ARAC_PLAKA           (sütun eş anlamlıları)
        ///   *.Sinif = KOLTUK_ADEDI                      (her tabloda geçerli)
        /// # ile başlayan satırlar açıklamadır.
        /// </summary>
        public void DosyadanEkle(string yol)
        {
            foreach (string hamSatir in File.ReadAllLines(yol, Encoding.UTF8))
            {
                string satir = hamSatir.Trim();
                if (satir.Length == 0 || satir.StartsWith("#") || satir.StartsWith("//"))
                    continue;

                int esit = satir.IndexOf('=');
                if (esit <= 0)
                    continue;

                string sol = satir.Substring(0, esit).Trim();
                string[] adlar = satir.Substring(esit + 1).Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries)
                                      .Select(x => x.Trim()).Where(x => x.Length > 0).ToArray();
                if (adlar.Length == 0)
                    continue;

                if (sol.Contains("."))
                    Alan(sol, adlar);
                else
                    Tablo(TabloAdiniBul(sol) ?? sol, adlar);
            }
        }

        public void Tablo(string veriSeti, params string[] adlar)
        {
            Ekle(tabloAdlari, veriSeti, adlar);
        }

        public void Alan(string anahtar, params string[] adlar)
        {
            int nokta = anahtar.IndexOf('.');
            string tablo = anahtar.Substring(0, nokta).Trim();
            string alan = anahtar.Substring(nokta + 1).Trim();
            if (tablo != "*")
                tablo = TabloAdiniBul(tablo) ?? tablo;
            Ekle(alanlar, tablo + "." + alan, adlar);
        }

        private static void Ekle(Dictionary<string, List<string>> sozluk, string anahtar, string[] adlar)
        {
            List<string> liste;
            if (!sozluk.TryGetValue(anahtar, out liste))
            {
                liste = new List<string>();
                sozluk[anahtar] = liste;
            }
            // Dosyadan eklenenler önce denensin diye başa eklenir
            int sira = 0;
            foreach (string ad in adlar)
            {
                string k = MetinYardimcisi.Anahtar(ad);
                if (k.Length == 0)
                    continue;
                liste.Remove(k);
                liste.Insert(Math.Min(sira++, liste.Count), k);
            }
        }

        /// <summary>Tablo adından veri setini bulur ("BAŞLIKLAR" → Araclar). Bulamazsa null.</summary>
        public string TabloAdiniBul(string tabloAdi)
        {
            string k = MetinYardimcisi.Anahtar(tabloAdi);
            if (k.Length == 0)
                return null;

            foreach (KeyValuePair<string, List<string>> t in tabloAdlari)
            {
                if (MetinYardimcisi.Anahtar(t.Key) == k || t.Value.Contains(k))
                    return t.Key;
            }
            // "01_Araclar", "Araclar_Aralik" gibi adlar
            foreach (KeyValuePair<string, List<string>> t in tabloAdlari)
            {
                foreach (string ad in t.Value)
                {
                    if (ad.Length >= 5 && k.Contains(ad))
                        return t.Key;
                }
            }
            return null;
        }

        /// <summary>Bilinen tüm sütun adları (Excel'de başlık satırını bulmak için).</summary>
        public HashSet<string> TumAlanAdlari()
        {
            HashSet<string> sonuc = new HashSet<string>();
            foreach (List<string> liste in alanlar.Values)
                sonuc.UnionWith(liste);
            return sonuc;
        }

        /// <summary>Bir alanın eş anlamlıları: önce tabloya özel olanlar, sonra ortak (*) olanlar.</summary>
        public IList<string> AlanAdlari(string veriSeti, string alan)
        {
            List<string> sonuc = new List<string>();
            List<string> liste;
            if (alanlar.TryGetValue(veriSeti + "." + alan, out liste))
                sonuc.AddRange(liste);
            if (alanlar.TryGetValue("*." + alan, out liste))
                sonuc.AddRange(liste.Where(x => !sonuc.Contains(x)));
            string kendisi = MetinYardimcisi.Anahtar(alan);
            if (!sonuc.Contains(kendisi))
                sonuc.Add(kendisi);
            return sonuc;
        }
    }
}
