using System;
using System.Collections.Generic;

namespace Servis_Hakedis_Uygulamasi
{
    // Hakediş hesabının girdileri. Hangi kaynaktan (Excel, CSV, JSON, XML, SQL...) okunduğundan bağımsızdır:
    // her veri kaynağı bu sınıfları doldurur, hesaplayıcı yalnızca bu sınıfları bilir.

    /// <summary>Bir servis aracı ve yaptığı hizmetler (Excel: BAŞLIKLAR sayfası).</summary>
    public class Arac
    {
        public Arac()
        {
            Calismalar = new Dictionary<string, HizmetCalismasi>();
        }

        public string Plaka { get; set; }
        public string ServisNo { get; set; }
        public string AdSoyad { get; set; }
        public string Telefon { get; set; }
        public string Bolge { get; set; }

        /// <summary>Koltuk kapasitesi: 46 otobüs, 27 midibüs, 19 minibüs.</summary>
        public int? Sinif { get; set; }

        /// <summary>Hizmet türü koduna göre km ve tek sefer bilgisi (örn. "NORMAL", "VARDİYA 1").</summary>
        public Dictionary<string, HizmetCalismasi> Calismalar { get; private set; }

        /// <summary>Teknokent için araca özel barem (Excel: AYARLAR!AM:AN). Boşsa teknokent tarifesi kullanılır.</summary>
        public decimal? TeknokentOzelBarem { get; set; }

        /// <summary>Hafta sonu ilave vardiya tek sefer sayısı (Excel: BAŞLIKLAR!W).</summary>
        public decimal VardiyaIlaveTekSefer { get; set; }

        /// <summary>Kaynakta kaçıncı sırada olduğu (rapor sırası için).</summary>
        public int Sira { get; set; }
    }

    public class HizmetCalismasi
    {
        public string TurKodu { get; set; }
        public decimal Km { get; set; }
        public decimal TekSefer { get; set; }
    }

    /// <summary>Barem tarifesinin bir satırı: tarife + dönem + km için sınıf bazında fiyatlar (Excel: AYARLAR!B15:X31).</summary>
    public class BaremSatiri
    {
        public BaremSatiri()
        {
            Fiyatlar = new Dictionary<int, decimal>();
        }

        public string Tarife { get; set; }

        /// <summary>Ay (1-12). Boşsa her dönem için geçerlidir.</summary>
        public int? Donem { get; set; }

        public decimal Km { get; set; }

        /// <summary>Sınıf (46/27/19...) → fiyat.</summary>
        public Dictionary<int, decimal> Fiyatlar { get; private set; }

        public BaremSatiri Kopya()
        {
            BaremSatiri b = new BaremSatiri { Tarife = Tarife, Donem = Donem, Km = Km };
            foreach (KeyValuePair<int, decimal> p in Fiyatlar)
                b.Fiyatlar[p.Key] = p.Value;
            return b;
        }
    }

    /// <summary>Hat tanımı: hat no → hat adı ve km (Excel: AYARLAR!AH:AJ). Fazla mesai km'si buradan bulunur.</summary>
    public class Hat
    {
        public string HatNo { get; set; }
        public string HatAdi { get; set; }
        public decimal Km { get; set; }

        public Hat Kopya()
        {
            return new Hat { HatNo = HatNo, HatAdi = HatAdi, Km = Km };
        }
    }

    /// <summary>Ring çalışması (Excel: RING sayfası).</summary>
    public class RingKaydi
    {
        public string Plaka { get; set; }
        public int? Sinif { get; set; }
        public decimal GunlukKm { get; set; }
        public decimal GunSayisi { get; set; }
        public decimal IlaveKm { get; set; }

        /// <summary>İlave sefer sayısı; her sefer ayarlardaki "ring ilave sefer km" kadar sayılır (Excel: RING!U, V = U*4).</summary>
        public decimal IlaveSefer { get; set; }

        public string Aciklama { get; set; }
    }

    /// <summary>Tek bir fazla mesai seferi (Excel: FMESAI sayfası).</summary>
    public class FazlaMesaiKaydi
    {
        public DateTime? Tarih { get; set; }
        public int? Donem { get; set; }
        public string Plaka { get; set; }
        public string HatNo { get; set; }

        /// <summary>Doğrudan km girildiyse hat tablosuna bakılmaz.</summary>
        public decimal? Km { get; set; }

        public int? Sinif { get; set; }
        public string Aciklama { get; set; }
    }

    /// <summary>
    /// Ekstra / farklı çalışma satırı (Excel: EXSTRA FARKLI ÇALIŞMA 1 ve 2).
    /// Excel'deki 4 bacaklı satırlar burada her bacak için ayrı satır olur.
    /// </summary>
    public class EkstraCalisma
    {
        public string Plaka { get; set; }
        public string Aciklama { get; set; }
        public string Tarife { get; set; }
        public int? Sinif { get; set; }
        public decimal Km { get; set; }
        public decimal TekSefer { get; set; }
        public decimal Gun { get; set; }

        /// <summary>Doluysa hesap yapılmaz, bu tutar yazılır (Excel'de elle yazılmış tutarlar, örn. sticker ücreti).</summary>
        public decimal? SabitTutar { get; set; }

        public decimal Kesinti { get; set; }
    }

    /// <summary>Plakaya elle eklenen tutar: kesinti, vardiya yardım, ek ödeme...</summary>
    public class EkKalem
    {
        public string Plaka { get; set; }
        public string Tur { get; set; }
        public decimal Tutar { get; set; }
        public string Aciklama { get; set; }
    }

    /// <summary>Plakaya özel gün sayısı (Excel: TUTAR sayfası "Erken çıkış gün sayısı"). Takvimdeki iş gününün yerine geçer.</summary>
    public class CalismaGunu
    {
        public string Plaka { get; set; }

        /// <summary>Grup ("NORMAL", "VARDİYA", "TEKNOKENT") veya hizmet türü ("VARDİYA 1").</summary>
        public string Tur { get; set; }

        public decimal Gun { get; set; }
    }

    /// <summary>Ay bazında iş günü (Excel: AYARLAR!K1:V6).</summary>
    public class TakvimGunu
    {
        public int? Donem { get; set; }
        public string Tur { get; set; }
        public decimal Gun { get; set; }

        public TakvimGunu Kopya()
        {
            return new TakvimGunu { Donem = Donem, Tur = Tur, Gun = Gun };
        }
    }

    public class HakedisAyarlari
    {
        public HakedisAyarlari()
        {
            Donem = DateTime.Today.Month;
            Yil = DateTime.Today.Year;
            KdvOrani = 0.20m;
            TevkifatOrani = 0.50m;
            RingIlaveSeferKm = 4m;
            VarsayilanIsGunu = 22m;
            RingKmUcretleri = new Dictionary<int, decimal>();
            Kurallar = HakedisKurallari.Aktif.Kopya();
        }

        /// <summary>Hakediş ayı (1-12).</summary>
        public int Donem { get; set; }

        public int Yil { get; set; }

        public decimal KdvOrani { get; set; }

        /// <summary>KDV'nin ne kadarının tevkif edileceği (servis taşımacılığında 5/10 = 0,50).</summary>
        public decimal TevkifatOrani { get; set; }

        /// <summary>Sınıf → ring km ücreti (Excel: AYARLAR!D13:F13).</summary>
        public Dictionary<int, decimal> RingKmUcretleri { get; private set; }

        /// <summary>Ring "ilave sefer" girildiğinde sefer başına sayılan km (Excel: RING!V = U*4).</summary>
        public decimal RingIlaveSeferKm { get; set; }

        /// <summary>Takvimde gün bulunamazsa kullanılan iş günü.</summary>
        public decimal VarsayilanIsGunu { get; set; }

        /// <summary>Ayarlar tablosundan okunan değerler (kaynak + değer), raporda göstermek için.</summary>
        public string Kaynak { get; set; }

        /// <summary>Hesaplamada kullanılacak hizmet türü, tarife ve sınıf kuralları.</summary>
        public HakedisKurallari Kurallar { get; set; }

        public HakedisAyarlari Kopya()
        {
            HakedisAyarlari k = new HakedisAyarlari
            {
                Donem = Donem,
                Yil = Yil,
                KdvOrani = KdvOrani,
                TevkifatOrani = TevkifatOrani,
                RingIlaveSeferKm = RingIlaveSeferKm,
                VarsayilanIsGunu = VarsayilanIsGunu,
                Kaynak = Kaynak,
                Kurallar = (Kurallar ?? HakedisKurallari.Aktif).Kopya()
            };
            foreach (KeyValuePair<int, decimal> p in RingKmUcretleri)
                k.RingKmUcretleri[p.Key] = p.Value;
            return k;
        }
    }

    /// <summary>Hesaplayıcının tüm girdileri.</summary>
    public class HakedisVerisi
    {
        public HakedisVerisi()
        {
            Araclar = new List<Arac>();
            Baremler = new List<BaremSatiri>();
            Hatlar = new List<Hat>();
            RingKayitlari = new List<RingKaydi>();
            FazlaMesaiKayitlari = new List<FazlaMesaiKaydi>();
            EkstraCalismalar = new List<EkstraCalisma>();
            EkKalemler = new List<EkKalem>();
            CalismaGunleri = new List<CalismaGunu>();
            Takvim = new List<TakvimGunu>();
            Ayarlar = new HakedisAyarlari();
            Uyarilar = new List<Uyari>();
        }

        public List<Arac> Araclar { get; private set; }
        public List<BaremSatiri> Baremler { get; private set; }
        public List<Hat> Hatlar { get; private set; }
        public List<RingKaydi> RingKayitlari { get; private set; }
        public List<FazlaMesaiKaydi> FazlaMesaiKayitlari { get; private set; }
        public List<EkstraCalisma> EkstraCalismalar { get; private set; }
        public List<EkKalem> EkKalemler { get; private set; }
        public List<CalismaGunu> CalismaGunleri { get; private set; }
        public List<TakvimGunu> Takvim { get; private set; }
        public HakedisAyarlari Ayarlar { get; set; }

        /// <summary>Veri okunurken oluşan uyarılar (bulunamayan sütun, okunamayan sayı...).</summary>
        public List<Uyari> Uyarilar { get; private set; }
    }
}
