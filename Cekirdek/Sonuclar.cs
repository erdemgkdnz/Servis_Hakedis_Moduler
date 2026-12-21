using System.Collections.Generic;
using System.Linq;

namespace Servis_Hakedis_Uygulamasi
{
    public enum UyariSeviyesi
    {
        Bilgi,
        Uyari,
        Hata
    }

    public class Uyari
    {
        public Uyari(UyariSeviyesi seviye, string konu, string mesaj, string plaka = null)
        {
            Seviye = seviye;
            Konu = konu;
            Mesaj = mesaj;
            Plaka = plaka ?? "";
        }

        public UyariSeviyesi Seviye { get; private set; }
        public string Konu { get; private set; }
        public string Mesaj { get; private set; }
        public string Plaka { get; private set; }

        public string SeviyeAdi
        {
            get
            {
                switch (Seviye)
                {
                    case UyariSeviyesi.Hata: return "Hata";
                    case UyariSeviyesi.Uyari: return "Uyarı";
                    default: return "Bilgi";
                }
            }
        }

        public override string ToString()
        {
            return SeviyeAdi + " [" + Konu + "] " + (Plaka.Length > 0 ? Plaka + ": " : "") + Mesaj;
        }
    }

    /// <summary>Hesabın bir kalemi (Excel: TUTAR sayfasındaki bir blok, bir FM seferi, bir ekstra çalışma bacağı...).</summary>
    public class HesapSatiri
    {
        public string Plaka { get; set; }
        public string AdSoyad { get; set; }
        public string Kalem { get; set; }
        public string Tarife { get; set; }
        public int? Sinif { get; set; }
        public decimal? Km { get; set; }
        public decimal? TekSefer { get; set; }
        public decimal? Gun { get; set; }
        public decimal? BirimFiyat { get; set; }
        public decimal Tutar { get; set; }
        public string Aciklama { get; set; }

        /// <summary>Fiyat bulunamadığı için tutarı 0 hesaplanan satır.</summary>
        public bool FiyatYok { get; set; }

        /// <summary>Hangi özet sütununa gittiği.</summary>
        public string OzetSutunu { get; set; }
    }

    /// <summary>Plaka bazında hakediş (Excel: ARAC + SOLUCAN sayfaları).</summary>
    public class AracHakedisi
    {
        public int Sira { get; set; }
        public string Plaka { get; set; }
        public string ServisNo { get; set; }
        public string AdSoyad { get; set; }
        public string Telefon { get; set; }
        public int? Sinif { get; set; }

        public decimal CalismaGunu { get; set; }
        public decimal Barem { get; set; }

        public decimal Normal { get; set; }
        public decimal Vardiya { get; set; }
        public decimal Teknokent { get; set; }
        public decimal Ring { get; set; }
        public int FazlaMesaiSeferSayisi { get; set; }
        public decimal FazlaMesai { get; set; }
        public decimal HaftaSonuIlave { get; set; }
        public decimal VardiyaYardim { get; set; }
        public decimal Ekstra { get; set; }
        public decimal Kesinti { get; set; }

        public decimal Matrah { get; set; }
        public decimal Kdv { get; set; }
        public decimal Tevkifat { get; set; }
        public decimal GenelToplam { get; set; }

        /// <summary>Araç listesinde olmayan ama başka tablolarda (FM, ring, ekstra...) geçen plaka.</summary>
        public bool AracListesindeYok { get; set; }

        public bool FiyatEksik { get; set; }
    }

    /// <summary>Servis raporu (Excel: SERVİS RAPORU sayfası).</summary>
    public class ServisRaporu
    {
        public ServisRaporu()
        {
            AracSayilari = new SortedDictionary<int, int>();
            HatSayilari = new Dictionary<string, SortedDictionary<int, int>>();
            KmDagilimi = new SortedDictionary<decimal, KmRaporSatiri>();
        }

        /// <summary>Sınıf → araç sayısı.</summary>
        public SortedDictionary<int, int> AracSayilari { get; private set; }

        /// <summary>Rapor grubu (Normal/Vardiya/Teknokent) → sınıf → hat sayısı.</summary>
        public Dictionary<string, SortedDictionary<int, int>> HatSayilari { get; private set; }

        /// <summary>Barem km → grup bazında koltuk, hat ve tutar.</summary>
        public SortedDictionary<decimal, KmRaporSatiri> KmDagilimi { get; private set; }

        public int ToplamKoltuk { get; set; }
        public decimal Matrah { get; set; }
        public decimal Kdv { get; set; }
        public decimal MatrahArtiKdv { get; set; }
    }

    public class KmRaporSatiri
    {
        public KmRaporSatiri()
        {
            Koltuk = new Dictionary<string, int>();
            HatSayisi = new Dictionary<string, int>();
            Tutar = new Dictionary<string, decimal>();
        }

        public decimal Km { get; set; }
        public Dictionary<string, int> Koltuk { get; private set; }
        public Dictionary<string, int> HatSayisi { get; private set; }
        public Dictionary<string, decimal> Tutar { get; private set; }
    }

    public class HakedisSonucu
    {
        public HakedisSonucu()
        {
            Araclar = new List<AracHakedisi>();
            Detaylar = new List<HesapSatiri>();
            Uyarilar = new List<Uyari>();
            Rapor = new ServisRaporu();
        }

        public HakedisAyarlari Ayarlar { get; set; }
        public List<AracHakedisi> Araclar { get; private set; }
        public List<HesapSatiri> Detaylar { get; private set; }
        public List<Uyari> Uyarilar { get; private set; }
        public ServisRaporu Rapor { get; private set; }

        /// <summary>Plakası olmadığı için hiçbir araca yazılamayan satırların toplamı (matraha girmez).</summary>
        public decimal PlakasizTutar { get; set; }

        public decimal ToplamMatrah { get { return Araclar.Sum(a => a.Matrah); } }
        public decimal ToplamKdv { get { return Araclar.Sum(a => a.Kdv); } }
        public decimal ToplamTevkifat { get { return Araclar.Sum(a => a.Tevkifat); } }
        public decimal ToplamGenel { get { return Araclar.Sum(a => a.GenelToplam); } }
    }
}
