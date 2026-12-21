using System.Collections.Generic;
using System.Linq;

namespace Servis_Hakedis_Uygulamasi
{
    /// <summary>Barem tarifelerinin adları. Kaynaktaki farklı yazımlar (AKINCI, Normal, FM...) bu adlara çevrilir.</summary>
    public static class Tarifeler
    {
        public const string Normal = "NORMAL";
        public const string Vardiya = "VARDİYA";
        public const string Teknokent = "TEKNOKENT";
        public const string FazlaMesai = "FAZLA MESAİ";
        public const string BosSefer = "BOŞ SEFER";

        private static readonly Dictionary<string, string> esAnlamlilar = new Dictionary<string, string>
        {
            { "normal", Normal }, { "akinci", Normal }, { "akincinormal", Normal }, { "barem", Normal },
            { "vardiya", Vardiya },
            { "teknokent", Teknokent }, { "tekno", Teknokent },
            { "fazlamesai", FazlaMesai }, { "fm", FazlaMesai }, { "fmesai", FazlaMesai },
            { "bossefer", BosSefer }
        };

        /// <summary>Tarife adını standart ada çevirir; tanınmayan ad olduğu gibi (büyük harfle) kalır.</summary>
        public static string Standart(string ad)
        {
            string anahtar = MetinYardimcisi.Anahtar(ad);
            string standart;
            if (esAnlamlilar.TryGetValue(anahtar, out standart))
                return standart;
            return string.IsNullOrWhiteSpace(ad) ? "" : ad.Trim().ToUpperInvariant();
        }
    }

    /// <summary>Hakediş özetindeki toplam sütunları (Excel'deki ARAC sayfasının sütunları).</summary>
    public enum OzetKolonu
    {
        Normal,
        Vardiya,
        Teknokent
    }

    /// <summary>
    /// Bir servis hizmet türü: hangi tarifeyle fiyatlanacağı, gün sayısının takvimde hangi satırdan alınacağı vb.
    /// Excel'deki TUTAR sayfasının NORMAL / NORMAL 1 / NORMAL 2 / VARDİYA 1 / VARDİYA 2 / TEKNOKENT bloklarına karşılık gelir.
    /// Yeni bir hizmet türü eklemek için listeye bir satır eklemek yeterlidir.
    /// </summary>
    public sealed class HizmetTuru
    {
        public HizmetTuru(string kod, string tarife, string takvimTuru, string gunGrubu, OzetKolonu ozetKolonu, string raporGrubu)
        {
            Kod = kod;
            Tarife = tarife;
            TakvimTuru = takvimTuru;
            GunGrubu = gunGrubu;
            OzetKolonu = ozetKolonu;
            RaporGrubu = raporGrubu;
        }

        /// <summary>Hizmetin adı, örn. "VARDİYA 1". Araç tablosunda "Vardiya 1 Km" / "Vardiya 1 Tek Sefer" sütunları bu adla aranır.</summary>
        public string Kod { get; private set; }

        /// <summary>Barem fiyatının alındığı tarife.</summary>
        public string Tarife { get; private set; }

        /// <summary>Varsayılan gün sayısının takvimde arandığı tür (Excel: AYARLAR!K1:V6).</summary>
        public string TakvimTuru { get; private set; }

        /// <summary>Plakaya özel gün sayısı girildiğinde hangi gruba uygulanacağı (Excel: TUTAR sayfası "Erken çıkış gün sayısı" sütunları).</summary>
        public string GunGrubu { get; private set; }

        /// <summary>Hakediş özetinde toplandığı sütun.</summary>
        public OzetKolonu OzetKolonu { get; private set; }

        /// <summary>Servis raporundaki hat sayımında hangi gruba sayıldığı (null: sayılmaz).</summary>
        public string RaporGrubu { get; private set; }

        public override string ToString()
        {
            return Kod;
        }
    }

    public static class HizmetTurleri
    {
        public const string Normal = "NORMAL";
        public const string Normal1 = "NORMAL 1";
        public const string Normal2 = "NORMAL 2";
        public const string Vardiya1 = "VARDİYA 1";
        public const string Vardiya2 = "VARDİYA 2";
        public const string Teknokent = "TEKNOKENT";

        public const string GrupNormal = "NORMAL";
        public const string GrupVardiya = "VARDİYA";
        public const string GrupTeknokent = "TEKNOKENT";

        /// <summary>
        /// HAKEDIS Excel'indeki hesap kuralları:
        /// - NORMAL, NORMAL 1, NORMAL 2: AKINCI (normal) baremi, normal iş günü. NORMAL 1 ve 2, ARAC sayfasında "VARDİYA" sütununa toplanır.
        /// - VARDİYA 1 / VARDİYA 2: vardiya baremi, takvimdeki "VARDİYA 1" / "VARDİYA 2" iş günü.
        /// - TEKNOKENT: teknokent baremi (veya araca özel barem), normal iş günü.
        /// </summary>
        public static readonly IList<HizmetTuru> Tumu = new List<HizmetTuru>
        {
            new HizmetTuru(Normal,    Tarifeler.Normal,    "NORMAL",    GrupNormal,    OzetKolonu.Normal,    "Normal"),
            new HizmetTuru(Normal1,   Tarifeler.Normal,    "NORMAL",    GrupNormal,    OzetKolonu.Vardiya,   null),
            new HizmetTuru(Normal2,   Tarifeler.Normal,    "NORMAL",    GrupNormal,    OzetKolonu.Vardiya,   "Vardiya"),
            new HizmetTuru(Vardiya1,  Tarifeler.Vardiya,   "VARDİYA 1", GrupVardiya,   OzetKolonu.Vardiya,   "Vardiya"),
            new HizmetTuru(Vardiya2,  Tarifeler.Vardiya,   "VARDİYA 2", GrupVardiya,   OzetKolonu.Vardiya,   null),
            new HizmetTuru(Teknokent, Tarifeler.Teknokent, "NORMAL",    GrupTeknokent, OzetKolonu.Teknokent, "Teknokent"),
        };

        public static HizmetTuru Bul(string kod)
        {
            string anahtar = MetinYardimcisi.Anahtar(kod);
            return Tumu.FirstOrDefault(t => MetinYardimcisi.Anahtar(t.Kod) == anahtar);
        }

        /// <summary>"Normal", "Vardiya", "Teknokent" gibi grup adını veya tür kodunu standart hale getirir.</summary>
        public static string GrupVeyaTur(string ad)
        {
            string anahtar = MetinYardimcisi.Anahtar(ad);
            HizmetTuru tur = Bul(ad);
            if (tur != null)
                return tur.Kod;
            if (anahtar.StartsWith("normal") || anahtar.StartsWith("akinci")) return GrupNormal;
            if (anahtar.StartsWith("vardiya")) return GrupVardiya;
            if (anahtar.StartsWith("tekno")) return GrupTeknokent;
            return ad == null ? "" : ad.Trim().ToUpperInvariant();
        }
    }
}
