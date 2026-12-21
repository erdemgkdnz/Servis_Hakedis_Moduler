using System;
using System.Collections.Generic;
using System.Linq;

namespace Servis_Hakedis_Uygulamasi
{
    /// <summary>Kullanıcı tarafından eklenip düzenlenebilen barem tarifesi ve eş anlamlıları.</summary>
    public class TarifeTanimi
    {
        public TarifeTanimi()
        {
            Kod = "";
            EsAnlamlilar = "";
        }

        public TarifeTanimi(string kod, string esAnlamlilar)
        {
            Kod = kod ?? "";
            EsAnlamlilar = esAnlamlilar ?? "";
        }

        public string Kod { get; set; }

        /// <summary>Virgülle ayrılmış alternatif yazımlar (örn. "akıncı, akıncı normal, barem").</summary>
        public string EsAnlamlilar { get; set; }

        public TarifeTanimi Kopya()
        {
            return new TarifeTanimi(Kod, EsAnlamlilar);
        }
    }

    /// <summary>Barem tarifelerinin adları. Kaynaktaki farklı yazımlar (AKINCI, Normal, FM...) tanımlı eş anlamlılara göre çevrilir.</summary>
    public static class Tarifeler
    {
        public const string Normal = "NORMAL";
        public const string Vardiya = "VARDİYA";
        public const string Teknokent = "TEKNOKENT";
        public const string FazlaMesai = "FAZLA MESAİ";
        public const string BosSefer = "BOŞ SEFER";

        public static List<TarifeTanimi> Varsayilanlar()
        {
            return new List<TarifeTanimi>
            {
                new TarifeTanimi(Normal, "normal, akıncı, akıncı normal, barem"),
                new TarifeTanimi(Vardiya, "vardiya"),
                new TarifeTanimi(Teknokent, "teknokent, tekno"),
                new TarifeTanimi(FazlaMesai, "fazla mesai, fm, fmesai"),
                new TarifeTanimi(BosSefer, "boş sefer, bossefer")
            };
        }

        public static IList<TarifeTanimi> AktifListe
        {
            get
            {
                HakedisKurallari k = HakedisKurallari.Aktif;
                return k != null && k.Tarifeler != null && k.Tarifeler.Count > 0
                    ? (IList<TarifeTanimi>)k.Tarifeler
                    : Varsayilanlar();
            }
        }

        /// <summary>Tarife adını standart ada çevirir; tanınmayan ad olduğu gibi (büyük harfle) kalır.</summary>
        public static string Standart(string ad, IList<TarifeTanimi> tanimlar = null)
        {
            string anahtar = MetinYardimcisi.Anahtar(ad);
            if (anahtar.Length == 0)
                return "";

            IList<TarifeTanimi> liste = tanimlar ?? AktifListe;
            foreach (TarifeTanimi t in liste)
            {
                if (string.IsNullOrWhiteSpace(t.Kod))
                    continue;
                string standartKod = t.Kod.Trim().ToUpperInvariant();
                if (MetinYardimcisi.Anahtar(standartKod) == anahtar)
                    return standartKod;

                if (!string.IsNullOrWhiteSpace(t.EsAnlamlilar))
                {
                    string[] parcalar = t.EsAnlamlilar.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries);
                    foreach (string p in parcalar)
                    {
                        if (MetinYardimcisi.Anahtar(p) == anahtar)
                            return standartKod;
                    }
                }
            }
            return string.IsNullOrWhiteSpace(ad) ? "" : ad.Trim().ToUpperInvariant();
        }
    }

    /// <summary>Hakediş özetindeki toplam sütunları (Excel'deki ARAC sayfasının sütunları).</summary>
    public enum OzetKolonu
    {
        Normal,
        Vardiya,
        Teknokent,
        Ekstra
    }

    /// <summary>
    /// Bir servis hizmet türü: hangi tarifeyle fiyatlanacağı, gün sayısının takvimde hangi satırdan alınacağı,
    /// katsayı/bölen kuralları vb. Kullanıcı uygulama içinden yeni hizmet türü ekleyebilir veya mevcutları değiştirebilir.
    /// </summary>
    public class HizmetTuru
    {
        public HizmetTuru()
        {
            Kod = "";
            Tarife = Tarifeler.Normal;
            TakvimTuru = "NORMAL";
            GunGrubu = HizmetTurleri.GrupNormal;
            OzetKolonu = OzetKolonu.Normal;
            RaporGrubu = "Normal";
            Carpan = 1m;
            Bolen = 2m;
            KisaKodlar = "";
            ServisRaporuTutarinaDahil = true;
            Aktif = true;
        }

        public HizmetTuru(string kod, string tarife, string takvimTuru, string gunGrubu, OzetKolonu ozetKolonu, string raporGrubu,
            string kisaKodlar = "", bool servisRaporuTutarinaDahil = true, decimal carpan = 1m, decimal bolen = 2m)
        {
            Kod = kod ?? "";
            Tarife = tarife ?? "";
            TakvimTuru = takvimTuru ?? "";
            GunGrubu = gunGrubu ?? "";
            OzetKolonu = ozetKolonu;
            RaporGrubu = raporGrubu;
            KisaKodlar = kisaKodlar ?? "";
            ServisRaporuTutarinaDahil = servisRaporuTutarinaDahil;
            Carpan = carpan;
            Bolen = bolen <= 0m ? 1m : bolen;
            Aktif = true;
        }

        /// <summary>Hizmetin adı, örn. "VARDİYA 1". Araç tablosunda "Vardiya 1 Km" / "Vardiya 1 Tek Sefer" sütunları bu adla aranır.</summary>
        public string Kod { get; set; }

        /// <summary>Barem fiyatının alındığı tarife.</summary>
        public string Tarife { get; set; }

        /// <summary>Varsayılan gün sayısının takvimde arandığı tür (Excel: AYARLAR!K1:V6).</summary>
        public string TakvimTuru { get; set; }

        /// <summary>Plakaya özel gün sayısı girildiğinde hangi gruba uygulanacağı (Excel: TUTAR sayfası "Erken çıkış gün sayısı" sütunları).</summary>
        public string GunGrubu { get; set; }

        /// <summary>Hakediş özetinde toplandığı sütun.</summary>
        public OzetKolonu OzetKolonu { get; set; }

        /// <summary>Servis raporundaki hat sayımında hangi gruba sayıldığı (null veya boş: sayılmaz).</summary>
        public string RaporGrubu { get; set; }

        /// <summary>Formül çarpanı: gün × barem × tek sefer × Çarpan / Bölen (varsayılan 1).</summary>
        public decimal Carpan { get; set; }

        /// <summary>Formül böleni: tek sefer çift yön hesabı için varsayılan 2.</summary>
        public decimal Bolen { get; set; }

        /// <summary>Uzun biçimli tablolarda tanınacak kısa kodlar (virgülle ayrılmış: "v, v1, vardiya").</summary>
        public string KisaKodlar { get; set; }

        /// <summary>Servis raporu km tutar dağılımına dahil edilip edilmeyeceği (Excel'de NORMAL 1 dahil edilmez).</summary>
        public bool ServisRaporuTutarinaDahil { get; set; }

        /// <summary>Pasif yapılırsa hesaplamada atlanır.</summary>
        public bool Aktif { get; set; }

        public HizmetTuru Kopya()
        {
            return new HizmetTuru
            {
                Kod = Kod,
                Tarife = Tarife,
                TakvimTuru = TakvimTuru,
                GunGrubu = GunGrubu,
                OzetKolonu = OzetKolonu,
                RaporGrubu = string.IsNullOrWhiteSpace(RaporGrubu) ? null : RaporGrubu.Trim(),
                Carpan = Carpan,
                Bolen = Bolen <= 0m ? 1m : Bolen,
                KisaKodlar = KisaKodlar ?? "",
                ServisRaporuTutarinaDahil = ServisRaporuTutarinaDahil,
                Aktif = Aktif
            };
        }

        public override string ToString()
        {
            return Kod;
        }
    }

    /// <summary>
    /// Uygulamanın hesaplama kuralları, hizmet türleri, tarifeler ve araç sınıflarını bir arada tutan modüler yapı.
    /// İstenildiği an arayüzden veya JSON profilinden değiştirilebilir.
    /// </summary>
    public class HakedisKurallari
    {
        private static HakedisKurallari aktif;

        public HakedisKurallari()
        {
            HizmetTurleri = new List<HizmetTuru>();
            Tarifeler = new List<TarifeTanimi>();
            AracSiniflari = new List<AracSinifiTanimi>();
            HaftaSonuKmHizmeti = Servis_Hakedis_Uygulamasi.HizmetTurleri.Vardiya1;
            HaftaSonuTarifesi = Servis_Hakedis_Uygulamasi.Tarifeler.Vardiya;
            HaftaSonuCarpan = 1m;
            HaftaSonuBolen = 2m;
            FazlaMesaiTarifesi = Servis_Hakedis_Uygulamasi.Tarifeler.FazlaMesai;
            FazlaMesaiCarpan = 1m;
            VarsayilanEkstraTarifesi = Servis_Hakedis_Uygulamasi.Tarifeler.Vardiya;
        }

        public List<HizmetTuru> HizmetTurleri { get; set; }
        public List<TarifeTanimi> Tarifeler { get; set; }
        public List<AracSinifiTanimi> AracSiniflari { get; set; }

        /// <summary>Hafta sonu ilave seferin km bilgisini alacağı hizmet kodu (varsayılan: VARDİYA 1).</summary>
        public string HaftaSonuKmHizmeti { get; set; }

        /// <summary>Hafta sonu ilave seferin fiyatlanacağı tarife (varsayılan: VARDİYA).</summary>
        public string HaftaSonuTarifesi { get; set; }

        public decimal HaftaSonuCarpan { get; set; }
        public decimal HaftaSonuBolen { get; set; }

        /// <summary>Fazla mesai seferlerinin fiyatlanacağı tarife (varsayılan: FAZLA MESAİ).</summary>
        public string FazlaMesaiTarifesi { get; set; }

        public decimal FazlaMesaiCarpan { get; set; }

        /// <summary>Ekstra çalışmada tarife belirtilmezse kullanılacak tarife (varsayılan: VARDİYA).</summary>
        public string VarsayilanEkstraTarifesi { get; set; }

        /// <summary>
        /// False (varsayılan): Excel'deki SUMIFS gibi km tam eşleşmelidir.
        /// True: Ara km değerleri tarifedeki bir üst km kademesinden fiyatlanır (örn. 43 km → 50 km baremi).
        /// </summary>
        public bool BaremAralikEslestir { get; set; }

        public static HakedisKurallari Aktif
        {
            get
            {
                if (aktif == null)
                    aktif = Varsayilan();
                return aktif;
            }
            set
            {
                aktif = value ?? Varsayilan();
            }
        }

        public static HakedisKurallari Varsayilan()
        {
            HakedisKurallari k = new HakedisKurallari();
            k.HizmetTurleri = Servis_Hakedis_Uygulamasi.HizmetTurleri.Varsayilanlar();
            k.Tarifeler = Servis_Hakedis_Uygulamasi.Tarifeler.Varsayilanlar();
            k.AracSiniflari = Servis_Hakedis_Uygulamasi.AracSiniflari.Varsayilanlar();
            return k;
        }

        public HakedisKurallari Kopya()
        {
            HakedisKurallari k = new HakedisKurallari
            {
                HaftaSonuKmHizmeti = HaftaSonuKmHizmeti,
                HaftaSonuTarifesi = HaftaSonuTarifesi,
                HaftaSonuCarpan = HaftaSonuCarpan,
                HaftaSonuBolen = HaftaSonuBolen <= 0m ? 1m : HaftaSonuBolen,
                FazlaMesaiTarifesi = FazlaMesaiTarifesi,
                FazlaMesaiCarpan = FazlaMesaiCarpan,
                VarsayilanEkstraTarifesi = VarsayilanEkstraTarifesi,
                BaremAralikEslestir = BaremAralikEslestir
            };
            if (HizmetTurleri != null)
                foreach (HizmetTuru h in HizmetTurleri)
                    k.HizmetTurleri.Add(h.Kopya());
            if (Tarifeler != null)
                foreach (TarifeTanimi t in Tarifeler)
                    k.Tarifeler.Add(t.Kopya());
            if (AracSiniflari != null)
                foreach (AracSinifiTanimi s in AracSiniflari)
                    k.AracSiniflari.Add(s.Kopya());
            return k;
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
        /// HAKEDIS Excel'indeki varsayılan hesap kuralları:
        /// - NORMAL, NORMAL 1, NORMAL 2: AKINCI (normal) baremi, normal iş günü. NORMAL 1 ve 2, ARAC sayfasında "VARDİYA" sütununa toplanır.
        /// - VARDİYA 1 / VARDİYA 2: vardiya baremi, takvimdeki "VARDİYA 1" / "VARDİYA 2" iş günü.
        /// - TEKNOKENT: teknokent baremi (veya araca özel barem), normal iş günü.
        /// </summary>
        public static List<HizmetTuru> Varsayilanlar()
        {
            return new List<HizmetTuru>
            {
                new HizmetTuru(Normal,    Tarifeler.Normal,    "NORMAL",    GrupNormal,    OzetKolonu.Normal,    "Normal",    "n, akıncı, normal mesai, mesai", true),
                new HizmetTuru(Normal1,   Tarifeler.Normal,    "NORMAL",    GrupNormal,    OzetKolonu.Vardiya,   null,        "n1",                             false),
                new HizmetTuru(Normal2,   Tarifeler.Normal,    "NORMAL",    GrupNormal,    OzetKolonu.Vardiya,   "Vardiya",   "n2, vardiya yardım",             true),
                new HizmetTuru(Vardiya1,  Tarifeler.Vardiya,   "VARDİYA 1", GrupVardiya,   OzetKolonu.Vardiya,   "Vardiya",   "v, v1, vardiya",                 true),
                new HizmetTuru(Vardiya2,  Tarifeler.Vardiya,   "VARDİYA 2", GrupVardiya,   OzetKolonu.Vardiya,   null,        "v2",                             true),
                new HizmetTuru(Teknokent, Tarifeler.Teknokent, "NORMAL",    GrupTeknokent, OzetKolonu.Teknokent, "Teknokent", "t, tk, tekno",                   true),
            };
        }

        public static IList<HizmetTuru> Tumu
        {
            get
            {
                HakedisKurallari k = HakedisKurallari.Aktif;
                return k != null && k.HizmetTurleri != null && k.HizmetTurleri.Count > 0
                    ? (IList<HizmetTuru>)k.HizmetTurleri.Where(h => h.Aktif).ToList()
                    : Varsayilanlar();
            }
        }

        public static HizmetTuru Bul(string kod, IList<HizmetTuru> liste = null)
        {
            string anahtar = MetinYardimcisi.Anahtar(kod);
            if (anahtar.Length == 0)
                return null;
            IList<HizmetTuru> kaynak = liste ?? Tumu;
            return kaynak.FirstOrDefault(t => t.Aktif && MetinYardimcisi.Anahtar(t.Kod) == anahtar);
        }

        /// <summary>Tam kod veya tanımlı kısa kodlarla (N, V1, V2, T...) hizmet türünü bulur.</summary>
        public static HizmetTuru KisaKoddanBul(string ad, IList<HizmetTuru> liste = null)
        {
            HizmetTuru tam = Bul(ad, liste);
            if (tam != null)
                return tam;

            string anahtar = MetinYardimcisi.Anahtar(ad);
            if (anahtar.Length == 0)
                return null;

            IList<HizmetTuru> kaynak = liste ?? Tumu;
            foreach (HizmetTuru t in kaynak)
            {
                if (!t.Aktif || string.IsNullOrWhiteSpace(t.KisaKodlar))
                    continue;
                string[] kodlar = t.KisaKodlar.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries);
                foreach (string k in kodlar)
                {
                    if (MetinYardimcisi.Anahtar(k) == anahtar)
                        return t;
                }
            }
            return null;
        }

        /// <summary>"Normal", "Vardiya", "Teknokent" gibi grup adını veya tür kodunu standart hale getirir.</summary>
        public static string GrupVeyaTur(string ad, IList<HizmetTuru> liste = null)
        {
            string anahtar = MetinYardimcisi.Anahtar(ad);
            HizmetTuru tur = Bul(ad, liste);
            if (tur != null)
                return tur.Kod;
            if (anahtar.StartsWith("normal") || anahtar.StartsWith("akinci")) return GrupNormal;
            if (anahtar.StartsWith("vardiya")) return GrupVardiya;
            if (anahtar.StartsWith("tekno")) return GrupTeknokent;
            return ad == null ? "" : ad.Trim().ToUpperInvariant();
        }
    }
}
