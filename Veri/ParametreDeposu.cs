using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Xml.Linq;
using ClosedXML.Excel;

namespace Servis_Hakedis_Uygulamasi
{
    /// <summary>İlk ekrandaki (GPS / 1 Tek) vardiya grubu kodunun fiyat listesi satırına eşleşmesi.</summary>
    public class VardiyaKodEslestirme
    {
        public string VardiyaKodu { get; set; }
        public string ServisTipi { get; set; }
        public string Kilometre { get; set; }

        public string ExcelAnahtari()
        {
            return (ServisTipi ?? "").Trim() + ", " + (Kilometre ?? "").Trim();
        }

        public VardiyaKodEslestirme Kopya()
        {
            return new VardiyaKodEslestirme
            {
                VardiyaKodu = VardiyaKodu,
                ServisTipi = ServisTipi,
                Kilometre = Kilometre
            };
        }
    }

    /// <summary>İlk ekrandaki FiyatListesi.xlsx satırı (uygulama içinden düzenlenebilir).</summary>
    public class GpsFiyatSatiri
    {
        public string ServisTipi { get; set; }
        public string Kilometre { get; set; }
        public decimal MinibusFiyat { get; set; }
        public decimal MidibusFiyat { get; set; }
        public decimal OtobusFiyat { get; set; }

        public string Anahtar()
        {
            return (ServisTipi ?? "").Trim() + ", " + (Kilometre ?? "").Trim();
        }

        public GpsFiyatSatiri Kopya()
        {
            return new GpsFiyatSatiri
            {
                ServisTipi = ServisTipi,
                Kilometre = Kilometre,
                MinibusFiyat = MinibusFiyat,
                MidibusFiyat = MidibusFiyat,
                OtobusFiyat = OtobusFiyat
            };
        }
    }

    /// <summary>İlk ekranın (Form1 - GPS/SQL hakediş) modüler parametreleri.</summary>
    public class GpsEkraniAyarlari
    {
        public GpsEkraniAyarlari()
        {
            BosSeferAnahtari = "Boş Sefer, -";
            BosSeferDurumMetni = "Boş Sefer";
            TekSeferDurumMetni = "1 Tek";
            FiyatListesiYolu = "";
            PlakaSorgusu = "SELECT DISTINCT PLATE FROM MOBILEUNIT WHERE PLATE IS NOT NULL ORDER BY PLATE";
            BaseQuery = "";
            VardiyaKodlari = new List<VardiyaKodEslestirme>();
            FiyatSatirlari = new List<GpsFiyatSatiri>();
        }

        public string BosSeferAnahtari { get; set; }
        public string BosSeferDurumMetni { get; set; }
        public string TekSeferDurumMetni { get; set; }
        public string FiyatListesiYolu { get; set; }
        public string PlakaSorgusu { get; set; }
        public string BaseQuery { get; set; }
        public List<VardiyaKodEslestirme> VardiyaKodlari { get; set; }
        public List<GpsFiyatSatiri> FiyatSatirlari { get; set; }

        public static GpsEkraniAyarlari Varsayilan()
        {
            GpsEkraniAyarlari a = new GpsEkraniAyarlari();
            a.VardiyaKodlari = new List<VardiyaKodEslestirme>
            {
                new VardiyaKodEslestirme { VardiyaKodu = "N",   ServisTipi = "Normal",  Kilometre = "20" },
                new VardiyaKodEslestirme { VardiyaKodu = "V1",  ServisTipi = "Vardiya", Kilometre = "20" },
                new VardiyaKodEslestirme { VardiyaKodu = "V2",  ServisTipi = "Vardiya", Kilometre = "20" },
                new VardiyaKodEslestirme { VardiyaKodu = "V3",  ServisTipi = "Vardiya", Kilometre = "20" },
                new VardiyaKodEslestirme { VardiyaKodu = "19F", ServisTipi = "Vardiya", Kilometre = "20" }
            };
            return a;
        }

        public string VardiyaAnahtariBul(string kod)
        {
            if (string.IsNullOrWhiteSpace(kod))
                return string.Empty;
            string aranan = MetinYardimcisi.Anahtar(kod);
            if (VardiyaKodlari != null)
            {
                foreach (VardiyaKodEslestirme e in VardiyaKodlari)
                {
                    if (!string.IsNullOrWhiteSpace(e.VardiyaKodu) && MetinYardimcisi.Anahtar(e.VardiyaKodu) == aranan)
                        return e.ExcelAnahtari();
                }
            }
            return kod.Trim();
        }

        public GpsEkraniAyarlari Kopya()
        {
            GpsEkraniAyarlari k = new GpsEkraniAyarlari
            {
                BosSeferAnahtari = BosSeferAnahtari,
                BosSeferDurumMetni = BosSeferDurumMetni,
                TekSeferDurumMetni = TekSeferDurumMetni,
                FiyatListesiYolu = FiyatListesiYolu,
                PlakaSorgusu = PlakaSorgusu,
                BaseQuery = BaseQuery
            };
            if (VardiyaKodlari != null)
                foreach (VardiyaKodEslestirme v in VardiyaKodlari)
                    k.VardiyaKodlari.Add(v.Kopya());
            if (FiyatSatirlari != null)
                foreach (GpsFiyatSatiri f in FiyatSatirlari)
                    k.FiyatSatirlari.Add(f.Kopya());
            return k;
        }
    }

    /// <summary>
    /// Kaydedilebilir ve değiştirilebilir tam hakediş profili:
    /// hesap kuralları, hizmet türleri, araç sınıfları, barem tarifeleri, aylık iş günü takvimi,
    /// hat listesi, genel oranlar ve GPS ekranı ayarları.
    /// </summary>
    public class HakedisProfili
    {
        public HakedisProfili()
        {
            Ad = ParametreDeposu.VarsayilanProfilAdi;
            Kurallar = HakedisKurallari.Varsayilan();
            VarsayilanKdvOrani = 0.20m;
            VarsayilanTevkifatOrani = 0.50m;
            RingIlaveSeferKm = 4m;
            VarsayilanIsGunu = 22m;
            RingKmUcretleri = new Dictionary<int, decimal>();
            Baremler = new List<BaremSatiri>();
            Takvim = new List<TakvimGunu>();
            Hatlar = new List<Hat>();
            EksikVerileriProfildenTamamla = true;
            ProfilTarifeleriniZorla = false;
            GpsAyarlari = GpsEkraniAyarlari.Varsayilan();
        }

        public string Ad { get; set; }
        public HakedisKurallari Kurallar { get; set; }
        public decimal VarsayilanKdvOrani { get; set; }
        public decimal VarsayilanTevkifatOrani { get; set; }
        public decimal RingIlaveSeferKm { get; set; }
        public decimal VarsayilanIsGunu { get; set; }
        public Dictionary<int, decimal> RingKmUcretleri { get; private set; }
        public List<BaremSatiri> Baremler { get; set; }
        public List<TakvimGunu> Takvim { get; set; }
        public List<Hat> Hatlar { get; set; }

        /// <summary>Kaynakta tarife, takvim veya hat tablosu yoksa profildeki kayıtlı tabloları kullanır.</summary>
        public bool EksikVerileriProfildenTamamla { get; set; }

        /// <summary>True ise kaynaktan gelen tarife ve takvimi ezerek her zaman bu profildeki tarife/takvimi uygular.</summary>
        public bool ProfilTarifeleriniZorla { get; set; }

        public GpsEkraniAyarlari GpsAyarlari { get; set; }

        public static HakedisProfili Varsayilan()
        {
            HakedisProfili p = new HakedisProfili();
            p.RingKmUcretleri[AracSiniflari.Otobus] = 15m;
            p.RingKmUcretleri[AracSiniflari.Midibus] = 12m;
            p.RingKmUcretleri[AracSiniflari.Minibus] = 8m;

            foreach (string tur in new[] { "NORMAL", "VARDİYA 1", "VARDİYA 2" })
            {
                for (int ay = 1; ay <= 12; ay++)
                    p.Takvim.Add(new TakvimGunu { Tur = tur, Donem = ay, Gun = 22m });
            }

            foreach (object[] s in SablonOlusturucu.VarsayilanOrnekTarifeSatirlari())
            {
                BaremSatiri b = new BaremSatiri
                {
                    Tarife = Convert.ToString(s[0], CultureInfo.InvariantCulture),
                    Donem = s[1] == null ? (int?)null : Convert.ToInt32(s[1], CultureInfo.InvariantCulture),
                    Km = Convert.ToDecimal(s[2], CultureInfo.InvariantCulture)
                };
                b.Fiyatlar[AracSiniflari.Otobus] = Convert.ToDecimal(s[3], CultureInfo.InvariantCulture);
                b.Fiyatlar[AracSiniflari.Midibus] = Convert.ToDecimal(s[4], CultureInfo.InvariantCulture);
                b.Fiyatlar[AracSiniflari.Minibus] = Convert.ToDecimal(s[5], CultureInfo.InvariantCulture);
                p.Baremler.Add(b);
            }

            p.Hatlar.Add(new Hat { HatNo = "1", HatAdi = "ÖRNEK HAT 1", Km = 90m });
            p.Hatlar.Add(new Hat { HatNo = "2", HatAdi = "ÖRNEK HAT 2", Km = 110m });
            p.Hatlar.Add(new Hat { HatNo = "3", HatAdi = "ÖRNEK HAT 3", Km = 60m });
            return p;
        }

        /// <summary>Barem fiyatlarına toplu zam veya indirim uygular (örn. %25 zam için 25, %10 indirim için -10).</summary>
        public void BaremYuzdeUygula(decimal yuzde, string yalnizcaTarife = null, int ondalikBasamak = 2)
        {
            if (Baremler == null)
                return;
            decimal carpan = 1m + (yuzde / 100m);
            foreach (BaremSatiri b in Baremler)
            {
                if (!string.IsNullOrWhiteSpace(yalnizcaTarife) && !MetinYardimcisi.AyniMi(b.Tarife, yalnizcaTarife))
                    continue;
                List<int> anahtarlar = b.Fiyatlar.Keys.ToList();
                foreach (int sinif in anahtarlar)
                    b.Fiyatlar[sinif] = Math.Round(b.Fiyatlar[sinif] * carpan, ondalikBasamak, MidpointRounding.AwayFromZero);
            }
        }

        /// <summary>Hesaplama öncesinde profil kurallarını ve eksik/zorunlu tabloları HakedisVerisi'ne uygular.</summary>
        public void VeriyeUygula(HakedisVerisi veri)
        {
            if (veri == null)
                return;
            if (veri.Ayarlar == null)
                veri.Ayarlar = new HakedisAyarlari();

            veri.Ayarlar.Kurallar = (Kurallar ?? HakedisKurallari.Varsayilan()).Kopya();

            if (ProfilTarifeleriniZorla)
            {
                if (Baremler != null && Baremler.Count > 0)
                {
                    veri.Baremler.Clear();
                    foreach (BaremSatiri b in Baremler)
                        veri.Baremler.Add(b.Kopya());
                }
                if (Takvim != null && Takvim.Count > 0)
                {
                    veri.Takvim.Clear();
                    foreach (TakvimGunu t in Takvim)
                        veri.Takvim.Add(t.Kopya());
                }
                if (Hatlar != null && Hatlar.Count > 0)
                {
                    veri.Hatlar.Clear();
                    foreach (Hat h in Hatlar)
                        veri.Hatlar.Add(h.Kopya());
                }
                veri.Ayarlar.RingKmUcretleri.Clear();
                foreach (KeyValuePair<int, decimal> r in RingKmUcretleri)
                    veri.Ayarlar.RingKmUcretleri[r.Key] = r.Value;
                veri.Ayarlar.RingIlaveSeferKm = RingIlaveSeferKm;
                veri.Ayarlar.VarsayilanIsGunu = VarsayilanIsGunu;
            }
            else if (EksikVerileriProfildenTamamla)
            {
                if (veri.Baremler.Count == 0 && Baremler != null && Baremler.Count > 0)
                {
                    foreach (BaremSatiri b in Baremler)
                        veri.Baremler.Add(b.Kopya());
                }
                if (veri.Takvim.Count == 0 && Takvim != null && Takvim.Count > 0)
                {
                    foreach (TakvimGunu t in Takvim)
                        veri.Takvim.Add(t.Kopya());
                }
                if (veri.Hatlar.Count == 0 && Hatlar != null && Hatlar.Count > 0)
                {
                    foreach (Hat h in Hatlar)
                        veri.Hatlar.Add(h.Kopya());
                }
                if (veri.Ayarlar.RingKmUcretleri.Count == 0 && RingKmUcretleri.Count > 0)
                {
                    foreach (KeyValuePair<int, decimal> r in RingKmUcretleri)
                        veri.Ayarlar.RingKmUcretleri[r.Key] = r.Value;
                }
                if (string.IsNullOrEmpty(veri.Ayarlar.Kaynak))
                {
                    veri.Ayarlar.RingIlaveSeferKm = RingIlaveSeferKm;
                    veri.Ayarlar.VarsayilanIsGunu = VarsayilanIsGunu;
                }
            }
        }

        public HakedisProfili Kopya()
        {
            HakedisProfili k = new HakedisProfili
            {
                Ad = Ad,
                Kurallar = (Kurallar ?? HakedisKurallari.Varsayilan()).Kopya(),
                VarsayilanKdvOrani = VarsayilanKdvOrani,
                VarsayilanTevkifatOrani = VarsayilanTevkifatOrani,
                RingIlaveSeferKm = RingIlaveSeferKm,
                VarsayilanIsGunu = VarsayilanIsGunu,
                EksikVerileriProfildenTamamla = EksikVerileriProfildenTamamla,
                ProfilTarifeleriniZorla = ProfilTarifeleriniZorla,
                GpsAyarlari = (GpsAyarlari ?? GpsEkraniAyarlari.Varsayilan()).Kopya()
            };
            foreach (KeyValuePair<int, decimal> r in RingKmUcretleri)
                k.RingKmUcretleri[r.Key] = r.Value;
            if (Baremler != null)
                foreach (BaremSatiri b in Baremler)
                    k.Baremler.Add(b.Kopya());
            if (Takvim != null)
                foreach (TakvimGunu t in Takvim)
                    k.Takvim.Add(t.Kopya());
            if (Hatlar != null)
                foreach (Hat h in Hatlar)
                    k.Hatlar.Add(h.Kopya());
            return k;
        }
    }

    /// <summary>
    /// Tüm modüler profilleri, kuralları, sütun eşleştirmelerini ve FiyatListesi verilerini
    /// okuyan, kaydeden ve içe/dışa aktaran yönetim sınıfı.
    /// </summary>
    public static class ParametreDeposu
    {
        public const string VarsayilanProfilAdi = "Varsayılan";

        private static HakedisProfili aktifProfil;

        public static string ProfilKlasoru
        {
            get { return Path.Combine(BaglantiYoneticisi.AyarKlasoru, "Profiller"); }
        }

        public static string AktifProfilBilgiDosyasi
        {
            get { return Path.Combine(BaglantiYoneticisi.AyarKlasoru, "aktif_profil.txt"); }
        }

        public static string KullaniciSutunEslestirmeDosyasi
        {
            get { return Path.Combine(BaglantiYoneticisi.AyarKlasoru, SutunEslestirmeAyarlari.DosyaAdi); }
        }

        public static string GpsSqlDosyasiYolu(string uygulamaKlasoru)
        {
            string kullanici = Path.Combine(BaglantiYoneticisi.AyarKlasoru, "GpsSorgulari.sql");
            if (File.Exists(kullanici))
                return kullanici;
            return Path.Combine(uygulamaKlasoru ?? "", @"SQL\GpsSorgulari.sql");
        }

        public static HakedisProfili AktifProfil
        {
            get
            {
                if (aktifProfil == null)
                    aktifProfil = BaslangicProfiliniYukle();
                return aktifProfil;
            }
        }

        public static void AktifProfiliAyarla(HakedisProfili profil, bool kaydet = true)
        {
            aktifProfil = profil ?? HakedisProfili.Varsayilan();
            HakedisKurallari.Aktif = (aktifProfil.Kurallar ?? HakedisKurallari.Varsayilan()).Kopya();
            if (kaydet)
            {
                ProfilKaydet(aktifProfil);
                try
                {
                    Directory.CreateDirectory(BaglantiYoneticisi.AyarKlasoru);
                    File.WriteAllText(AktifProfilBilgiDosyasi, aktifProfil.Ad ?? VarsayilanProfilAdi, Encoding.UTF8);
                }
                catch
                {
                    // Yazılamazsa oturum boyunca bellekte devam eder
                }
            }
        }

        private static HakedisProfili BaslangicProfiliniYukle()
        {
            try
            {
                string ad = File.Exists(AktifProfilBilgiDosyasi)
                    ? File.ReadAllText(AktifProfilBilgiDosyasi, Encoding.UTF8).Trim()
                    : VarsayilanProfilAdi;
                if (string.IsNullOrWhiteSpace(ad))
                    ad = VarsayilanProfilAdi;

                string yol = ProfilDosyaYolu(ad);
                if (File.Exists(yol))
                {
                    HakedisProfili yuklenen = DosyadanYukle(yol);
                    HakedisKurallari.Aktif = yuklenen.Kurallar.Kopya();
                    return yuklenen;
                }
            }
            catch
            {
                // Bozuk profil dosyasında varsayılanlarla açılır
            }

            HakedisProfili varsayilan = HakedisProfili.Varsayilan();
            HakedisKurallari.Aktif = varsayilan.Kurallar.Kopya();
            return varsayilan;
        }

        public static List<string> ProfilAdlari()
        {
            List<string> adlar = new List<string>();
            try
            {
                if (Directory.Exists(ProfilKlasoru))
                {
                    foreach (string dosya in Directory.GetFiles(ProfilKlasoru, "*.xml").OrderBy(f => f))
                    {
                        try
                        {
                            XElement kok = XDocument.Load(dosya).Root;
                            string ad = kok != null ? MetinAttr(kok, "Ad") : null;
                            if (string.IsNullOrWhiteSpace(ad))
                                ad = Path.GetFileNameWithoutExtension(dosya);
                            if (!adlar.Any(x => string.Equals(x, ad, StringComparison.OrdinalIgnoreCase)))
                                adlar.Add(ad);
                        }
                        catch
                        {
                            // Bozuk dosya listeyi engellemez
                        }
                    }
                }
            }
            catch
            {
            }

            if (!adlar.Any(x => string.Equals(x, VarsayilanProfilAdi, StringComparison.OrdinalIgnoreCase)))
                adlar.Insert(0, VarsayilanProfilAdi);
            if (aktifProfil != null && !string.IsNullOrWhiteSpace(aktifProfil.Ad)
                && !adlar.Any(x => string.Equals(x, aktifProfil.Ad, StringComparison.OrdinalIgnoreCase)))
                adlar.Add(aktifProfil.Ad);

            return adlar;
        }

        public static HakedisProfili ProfilYukle(string ad)
        {
            if (string.IsNullOrWhiteSpace(ad))
                return HakedisProfili.Varsayilan();
            string yol = ProfilDosyaYolu(ad);
            if (File.Exists(yol))
                return DosyadanYukle(yol);
            HakedisProfili p = HakedisProfili.Varsayilan();
            p.Ad = ad.Trim();
            return p;
        }

        public static void ProfilKaydet(HakedisProfili profil)
        {
            if (profil == null)
                return;
            if (string.IsNullOrWhiteSpace(profil.Ad))
                profil.Ad = VarsayilanProfilAdi;
            Directory.CreateDirectory(ProfilKlasoru);
            DosyayaKaydet(profil, ProfilDosyaYolu(profil.Ad));
        }

        public static void ProfilSil(string ad)
        {
            if (string.IsNullOrWhiteSpace(ad) || string.Equals(ad.Trim(), VarsayilanProfilAdi, StringComparison.OrdinalIgnoreCase))
                return;
            string yol = ProfilDosyaYolu(ad);
            if (File.Exists(yol))
                File.Delete(yol);
        }

        public static string ProfilDosyaYolu(string ad)
        {
            string temiz = DosyaAdiTemizle(ad);
            return Path.Combine(ProfilKlasoru, temiz + ".xml");
        }

        // ------------------------------------------------------------------ XML / Excel / JSON serileştirme

        public static void DosyayaKaydet(HakedisProfili p, string yol)
        {
            string uzanti = Path.GetExtension(yol).ToLowerInvariant();
            if (uzanti == ".xlsx")
            {
                ProfilExceleAktar(p, yol);
                return;
            }

            HakedisKurallari k = p.Kurallar ?? HakedisKurallari.Varsayilan();
            GpsEkraniAyarlari g = p.GpsAyarlari ?? GpsEkraniAyarlari.Varsayilan();

            XElement kok = new XElement("HakedisProfili",
                new XAttribute("Ad", p.Ad ?? VarsayilanProfilAdi),
                new XElement("Genel",
                    new XAttribute("KdvOrani", S(p.VarsayilanKdvOrani)),
                    new XAttribute("TevkifatOrani", S(p.VarsayilanTevkifatOrani)),
                    new XAttribute("RingIlaveSeferKm", S(p.RingIlaveSeferKm)),
                    new XAttribute("VarsayilanIsGunu", S(p.VarsayilanIsGunu)),
                    new XAttribute("EksikVerileriProfildenTamamla", p.EksikVerileriProfildenTamamla ? "true" : "false"),
                    new XAttribute("ProfilTarifeleriniZorla", p.ProfilTarifeleriniZorla ? "true" : "false"),
                    p.RingKmUcretleri.Select(r => new XElement("RingUcreti",
                        new XAttribute("Sinif", r.Key),
                        new XAttribute("Ucret", S(r.Value))))),
                new XElement("Kurallar",
                    new XAttribute("HaftaSonuKmHizmeti", k.HaftaSonuKmHizmeti ?? ""),
                    new XAttribute("HaftaSonuTarifesi", k.HaftaSonuTarifesi ?? ""),
                    new XAttribute("HaftaSonuCarpan", S(k.HaftaSonuCarpan)),
                    new XAttribute("HaftaSonuBolen", S(k.HaftaSonuBolen)),
                    new XAttribute("FazlaMesaiTarifesi", k.FazlaMesaiTarifesi ?? ""),
                    new XAttribute("FazlaMesaiCarpan", S(k.FazlaMesaiCarpan)),
                    new XAttribute("VarsayilanEkstraTarifesi", k.VarsayilanEkstraTarifesi ?? ""),
                    new XAttribute("BaremAralikEslestir", k.BaremAralikEslestir ? "true" : "false"),
                    new XElement("AracSiniflari",
                        (k.AracSiniflari ?? new List<AracSinifiTanimi>()).Select(s => new XElement("Sinif",
                            new XAttribute("Kapasite", s.Kapasite),
                            new XAttribute("Ad", s.Ad ?? ""),
                            new XAttribute("AnahtarKelimeler", s.AnahtarKelimeler ?? "")))),
                    new XElement("TarifeTanimlari",
                        (k.Tarifeler ?? new List<TarifeTanimi>()).Select(t => new XElement("Tarife",
                            new XAttribute("Kod", t.Kod ?? ""),
                            new XAttribute("EsAnlamlilar", t.EsAnlamlilar ?? "")))),
                    new XElement("HizmetTurleri",
                        (k.HizmetTurleri ?? new List<HizmetTuru>()).Select(h => new XElement("Hizmet",
                            new XAttribute("Kod", h.Kod ?? ""),
                            new XAttribute("Tarife", h.Tarife ?? ""),
                            new XAttribute("TakvimTuru", h.TakvimTuru ?? ""),
                            new XAttribute("GunGrubu", h.GunGrubu ?? ""),
                            new XAttribute("OzetKolonu", h.OzetKolonu.ToString()),
                            new XAttribute("RaporGrubu", h.RaporGrubu ?? ""),
                            new XAttribute("Carpan", S(h.Carpan)),
                            new XAttribute("Bolen", S(h.Bolen)),
                            new XAttribute("KisaKodlar", h.KisaKodlar ?? ""),
                            new XAttribute("ServisRaporuTutarinaDahil", h.ServisRaporuTutarinaDahil ? "true" : "false"),
                            new XAttribute("Aktif", h.Aktif ? "true" : "false"))))),
                new XElement("Baremler",
                    (p.Baremler ?? new List<BaremSatiri>()).Select(b => new XElement("Barem",
                        new XAttribute("Tarife", b.Tarife ?? ""),
                        new XAttribute("Donem", b.Donem.HasValue ? b.Donem.Value.ToString(CultureInfo.InvariantCulture) : ""),
                        new XAttribute("Km", S(b.Km)),
                        b.Fiyatlar.Select(f => new XElement("Fiyat",
                            new XAttribute("Sinif", f.Key),
                            new XAttribute("Tutar", S(f.Value))))))),
                new XElement("Takvim",
                    (p.Takvim ?? new List<TakvimGunu>()).Select(t => new XElement("Gun",
                        new XAttribute("Tur", t.Tur ?? ""),
                        new XAttribute("Donem", t.Donem.HasValue ? t.Donem.Value.ToString(CultureInfo.InvariantCulture) : ""),
                        new XAttribute("Deger", S(t.Gun))))),
                new XElement("Hatlar",
                    (p.Hatlar ?? new List<Hat>()).Select(h => new XElement("Hat",
                        new XAttribute("No", h.HatNo ?? ""),
                        new XAttribute("Ad", h.HatAdi ?? ""),
                        new XAttribute("Km", S(h.Km))))),
                new XElement("GpsEkrani",
                    new XAttribute("BosSeferAnahtari", g.BosSeferAnahtari ?? "Boş Sefer, -"),
                    new XAttribute("BosSeferDurumMetni", g.BosSeferDurumMetni ?? "Boş Sefer"),
                    new XAttribute("TekSeferDurumMetni", g.TekSeferDurumMetni ?? "1 Tek"),
                    new XAttribute("FiyatListesiYolu", g.FiyatListesiYolu ?? ""),
                    new XElement("PlakaSorgusu", g.PlakaSorgusu ?? ""),
                    new XElement("BaseQuery", g.BaseQuery ?? ""),
                    new XElement("VardiyaKodlari",
                        (g.VardiyaKodlari ?? new List<VardiyaKodEslestirme>()).Select(v => new XElement("Eslestirme",
                            new XAttribute("Kod", v.VardiyaKodu ?? ""),
                            new XAttribute("ServisTipi", v.ServisTipi ?? ""),
                            new XAttribute("Km", v.Kilometre ?? "")))),
                    new XElement("FiyatListesi",
                        (g.FiyatSatirlari ?? new List<GpsFiyatSatiri>()).Select(f => new XElement("Satir",
                            new XAttribute("ServisTipi", f.ServisTipi ?? ""),
                            new XAttribute("Km", f.Kilometre ?? ""),
                            new XAttribute("Minibus", S(f.MinibusFiyat)),
                            new XAttribute("Midibus", S(f.MidibusFiyat)),
                            new XAttribute("Otobus", S(f.OtobusFiyat)))))));

            string klasor = Path.GetDirectoryName(yol);
            if (!string.IsNullOrEmpty(klasor))
                Directory.CreateDirectory(klasor);
            new XDocument(kok).Save(yol);
        }

        public static HakedisProfili DosyadanYukle(string yol)
        {
            string uzanti = Path.GetExtension(yol).ToLowerInvariant();
            if (uzanti == ".xlsx" || uzanti == ".xlsm" || uzanti == ".json")
            {
                HakedisProfili p = AktifProfil.Kopya();
                p.Ad = Path.GetFileNameWithoutExtension(yol);
                KaynaktanProfileAktar(p, yol);
                return p;
            }

            XElement kok = XDocument.Load(yol).Root;
            if (kok == null)
                return HakedisProfili.Varsayilan();

            HakedisProfili profil = new HakedisProfili();
            profil.Ad = MetinAttr(kok, "Ad", Path.GetFileNameWithoutExtension(yol));

            XElement genel = kok.Element("Genel");
            if (genel != null)
            {
                profil.VarsayilanKdvOrani = SayiAttr(genel, "KdvOrani", 0.20m);
                profil.VarsayilanTevkifatOrani = SayiAttr(genel, "TevkifatOrani", 0.50m);
                profil.RingIlaveSeferKm = SayiAttr(genel, "RingIlaveSeferKm", 4m);
                profil.VarsayilanIsGunu = SayiAttr(genel, "VarsayilanIsGunu", 22m);
                profil.EksikVerileriProfildenTamamla = BoolAttr(genel, "EksikVerileriProfildenTamamla", true);
                profil.ProfilTarifeleriniZorla = BoolAttr(genel, "ProfilTarifeleriniZorla", false);
                foreach (XElement r in genel.Elements("RingUcreti"))
                {
                    int? sinif = TamSayiAttr(r, "Sinif");
                    if (sinif.HasValue)
                        profil.RingKmUcretleri[sinif.Value] = SayiAttr(r, "Ucret", 0m);
                }
            }

            XElement kurallarEl = kok.Element("Kurallar");
            if (kurallarEl != null)
            {
                HakedisKurallari k = new HakedisKurallari
                {
                    HaftaSonuKmHizmeti = MetinAttr(kurallarEl, "HaftaSonuKmHizmeti", HizmetTurleri.Vardiya1),
                    HaftaSonuTarifesi = MetinAttr(kurallarEl, "HaftaSonuTarifesi", Tarifeler.Vardiya),
                    HaftaSonuCarpan = SayiAttr(kurallarEl, "HaftaSonuCarpan", 1m),
                    HaftaSonuBolen = SayiAttr(kurallarEl, "HaftaSonuBolen", 2m),
                    FazlaMesaiTarifesi = MetinAttr(kurallarEl, "FazlaMesaiTarifesi", Tarifeler.FazlaMesai),
                    FazlaMesaiCarpan = SayiAttr(kurallarEl, "FazlaMesaiCarpan", 1m),
                    VarsayilanEkstraTarifesi = MetinAttr(kurallarEl, "VarsayilanEkstraTarifesi", Tarifeler.Vardiya),
                    BaremAralikEslestir = BoolAttr(kurallarEl, "BaremAralikEslestir", false)
                };

                XElement siniflarEl = kurallarEl.Element("AracSiniflari");
                if (siniflarEl != null)
                {
                    foreach (XElement s in siniflarEl.Elements("Sinif"))
                    {
                        int? kap = TamSayiAttr(s, "Kapasite");
                        if (kap.HasValue && kap.Value > 0)
                            k.AracSiniflari.Add(new AracSinifiTanimi(kap.Value, MetinAttr(s, "Ad"), MetinAttr(s, "AnahtarKelimeler")));
                    }
                }
                if (k.AracSiniflari.Count == 0)
                    k.AracSiniflari = AracSiniflari.Varsayilanlar();

                XElement tarifelerEl = kurallarEl.Element("TarifeTanimlari");
                if (tarifelerEl != null)
                {
                    foreach (XElement t in tarifelerEl.Elements("Tarife"))
                    {
                        string kod = MetinAttr(t, "Kod");
                        if (!string.IsNullOrWhiteSpace(kod))
                            k.Tarifeler.Add(new TarifeTanimi(kod, MetinAttr(t, "EsAnlamlilar")));
                    }
                }
                if (k.Tarifeler.Count == 0)
                    k.Tarifeler = Tarifeler.Varsayilanlar();

                XElement hizmetlerEl = kurallarEl.Element("HizmetTurleri");
                if (hizmetlerEl != null)
                {
                    foreach (XElement h in hizmetlerEl.Elements("Hizmet"))
                    {
                        string kod = MetinAttr(h, "Kod");
                        if (string.IsNullOrWhiteSpace(kod))
                            continue;
                        OzetKolonu kolon;
                        if (!Enum.TryParse(MetinAttr(h, "OzetKolonu", "Normal"), true, out kolon))
                            kolon = OzetKolonu.Normal;
                        string raporGrubu = MetinAttr(h, "RaporGrubu");
                        k.HizmetTurleri.Add(new HizmetTuru
                        {
                            Kod = kod,
                            Tarife = MetinAttr(h, "Tarife", Tarifeler.Normal),
                            TakvimTuru = MetinAttr(h, "TakvimTuru", "NORMAL"),
                            GunGrubu = MetinAttr(h, "GunGrubu", HizmetTurleri.GrupNormal),
                            OzetKolonu = kolon,
                            RaporGrubu = string.IsNullOrWhiteSpace(raporGrubu) ? null : raporGrubu,
                            Carpan = SayiAttr(h, "Carpan", 1m),
                            Bolen = SayiAttr(h, "Bolen", 2m),
                            KisaKodlar = MetinAttr(h, "KisaKodlar"),
                            ServisRaporuTutarinaDahil = BoolAttr(h, "ServisRaporuTutarinaDahil", true),
                            Aktif = BoolAttr(h, "Aktif", true)
                        });
                    }
                }
                if (k.HizmetTurleri.Count == 0)
                    k.HizmetTurleri = HizmetTurleri.Varsayilanlar();

                profil.Kurallar = k;
            }

            XElement baremlerEl = kok.Element("Baremler");
            if (baremlerEl != null)
            {
                foreach (XElement b in baremlerEl.Elements("Barem"))
                {
                    BaremSatiri satir = new BaremSatiri
                    {
                        Tarife = MetinAttr(b, "Tarife"),
                        Donem = TamSayiAttr(b, "Donem"),
                        Km = SayiAttr(b, "Km", 0m)
                    };
                    foreach (XElement f in b.Elements("Fiyat"))
                    {
                        int? sinif = TamSayiAttr(f, "Sinif");
                        if (sinif.HasValue)
                            satir.Fiyatlar[sinif.Value] = SayiAttr(f, "Tutar", 0m);
                    }
                    if (!string.IsNullOrWhiteSpace(satir.Tarife))
                        profil.Baremler.Add(satir);
                }
            }

            XElement takvimEl = kok.Element("Takvim");
            if (takvimEl != null)
            {
                foreach (XElement g in takvimEl.Elements("Gun"))
                {
                    profil.Takvim.Add(new TakvimGunu
                    {
                        Tur = MetinAttr(g, "Tur"),
                        Donem = TamSayiAttr(g, "Donem"),
                        Gun = SayiAttr(g, "Deger", 22m)
                    });
                }
            }

            XElement hatlarEl = kok.Element("Hatlar");
            if (hatlarEl != null)
            {
                foreach (XElement h in hatlarEl.Elements("Hat"))
                {
                    profil.Hatlar.Add(new Hat
                    {
                        HatNo = MetinAttr(h, "No"),
                        HatAdi = MetinAttr(h, "Ad"),
                        Km = SayiAttr(h, "Km", 0m)
                    });
                }
            }

            XElement gpsEl = kok.Element("GpsEkrani");
            if (gpsEl != null)
            {
                GpsEkraniAyarlari g = new GpsEkraniAyarlari
                {
                    BosSeferAnahtari = MetinAttr(gpsEl, "BosSeferAnahtari", "Boş Sefer, -"),
                    BosSeferDurumMetni = MetinAttr(gpsEl, "BosSeferDurumMetni", "Boş Sefer"),
                    TekSeferDurumMetni = MetinAttr(gpsEl, "TekSeferDurumMetni", "1 Tek"),
                    FiyatListesiYolu = MetinAttr(gpsEl, "FiyatListesiYolu", ""),
                    PlakaSorgusu = ElementMetin(gpsEl, "PlakaSorgusu", "SELECT DISTINCT PLATE FROM MOBILEUNIT WHERE PLATE IS NOT NULL ORDER BY PLATE"),
                    BaseQuery = ElementMetin(gpsEl, "BaseQuery", "")
                };

                XElement vk = gpsEl.Element("VardiyaKodlari");
                if (vk != null)
                {
                    foreach (XElement e in vk.Elements("Eslestirme"))
                    {
                        g.VardiyaKodlari.Add(new VardiyaKodEslestirme
                        {
                            VardiyaKodu = MetinAttr(e, "Kod"),
                            ServisTipi = MetinAttr(e, "ServisTipi"),
                            Kilometre = MetinAttr(e, "Km")
                        });
                    }
                }
                if (g.VardiyaKodlari.Count == 0)
                    g.VardiyaKodlari = GpsEkraniAyarlari.Varsayilan().VardiyaKodlari;

                XElement fl = gpsEl.Element("FiyatListesi");
                if (fl != null)
                {
                    foreach (XElement f in fl.Elements("Satir"))
                    {
                        g.FiyatSatirlari.Add(new GpsFiyatSatiri
                        {
                            ServisTipi = MetinAttr(f, "ServisTipi"),
                            Kilometre = MetinAttr(f, "Km"),
                            MinibusFiyat = SayiAttr(f, "Minibus", 0m),
                            MidibusFiyat = SayiAttr(f, "Midibus", 0m),
                            OtobusFiyat = SayiAttr(f, "Otobus", 0m)
                        });
                    }
                }
                profil.GpsAyarlari = g;
            }

            return profil;
        }

        /// <summary>Bir HAKEDIS Excel'i, şablon, CSV veya JSON dosyasındaki tarife/takvim/hat/ayar verilerini profile aktarır.</summary>
        public static void KaynaktanProfileAktar(HakedisProfili hedef, string yol)
        {
            IHakedisVeriKaynagi kaynak = VeriKaynagiFabrikasi.Olustur(yol, SutunEslestirmeAyarlari.Varsayilan());
            HakedisVerisi v = kaynak.Oku(CancellationToken.None);
            if (v.Baremler.Count > 0)
            {
                hedef.Baremler.Clear();
                foreach (BaremSatiri b in v.Baremler)
                    hedef.Baremler.Add(b.Kopya());
            }
            if (v.Takvim.Count > 0)
            {
                hedef.Takvim.Clear();
                foreach (TakvimGunu t in v.Takvim)
                    hedef.Takvim.Add(t.Kopya());
            }
            if (v.Hatlar.Count > 0)
            {
                hedef.Hatlar.Clear();
                foreach (Hat h in v.Hatlar)
                    hedef.Hatlar.Add(h.Kopya());
            }
            if (v.Ayarlar.RingKmUcretleri.Count > 0)
            {
                hedef.RingKmUcretleri.Clear();
                foreach (KeyValuePair<int, decimal> r in v.Ayarlar.RingKmUcretleri)
                    hedef.RingKmUcretleri[r.Key] = r.Value;
            }
            if (!string.IsNullOrEmpty(v.Ayarlar.Kaynak))
            {
                hedef.VarsayilanKdvOrani = v.Ayarlar.KdvOrani;
                hedef.VarsayilanTevkifatOrani = v.Ayarlar.TevkifatOrani;
                hedef.RingIlaveSeferKm = v.Ayarlar.RingIlaveSeferKm;
                hedef.VarsayilanIsGunu = v.Ayarlar.VarsayilanIsGunu;
            }
        }

        public static void ProfilExceleAktar(HakedisProfili p, string yol)
        {
            HakedisVerisi v = new HakedisVerisi();
            v.Ayarlar.KdvOrani = p.VarsayilanKdvOrani;
            v.Ayarlar.TevkifatOrani = p.VarsayilanTevkifatOrani;
            v.Ayarlar.RingIlaveSeferKm = p.RingIlaveSeferKm;
            v.Ayarlar.VarsayilanIsGunu = p.VarsayilanIsGunu;
            v.Ayarlar.Kurallar = p.Kurallar;
            foreach (KeyValuePair<int, decimal> r in p.RingKmUcretleri)
                v.Ayarlar.RingKmUcretleri[r.Key] = r.Value;
            v.Baremler.AddRange(p.Baremler);
            v.Takvim.AddRange(p.Takvim);
            v.Hatlar.AddRange(p.Hatlar);

            DataSet ds = new DataSet();
            ds.Tables.Add(VeriTabloDonusturucu.AyarlarTablosu(v.Ayarlar, p.Kurallar));
            ds.Tables.Add(VeriTabloDonusturucu.TakvimTablosu(v.Takvim, p.Kurallar));
            ds.Tables.Add(VeriTabloDonusturucu.TarifelerTablosu(v.Baremler, p.Kurallar));
            ds.Tables.Add(VeriTabloDonusturucu.HatlarTablosu(v.Hatlar));
            VeriTabloDonusturucu.ExceleKaydet(ds, yol);
        }

        // ------------------------------------------------------------------ FiyatListesi.xlsx (1. ekran) okuma/yazma

        public static List<GpsFiyatSatiri> FiyatListesiExcelOku(string dosyaYolu)
        {
            List<GpsFiyatSatiri> liste = new List<GpsFiyatSatiri>();
            if (string.IsNullOrWhiteSpace(dosyaYolu) || !File.Exists(dosyaYolu))
                return liste;

            using (XLWorkbook wb = new XLWorkbook(dosyaYolu))
            {
                IXLWorksheet ws = wb.Worksheet(1);
                IXLCell son = ws.LastCellUsed();
                if (son == null)
                    return liste;
                int sonSatir = son.Address.RowNumber;
                for (int r = 2; r <= sonSatir; r++)
                {
                    string tip = MetinYardimcisi.Metin(ExcelYardimcisi.Deger(ws.Cell(r, 1)));
                    string km = MetinYardimcisi.Metin(ExcelYardimcisi.Deger(ws.Cell(r, 2)));
                    if (tip.Length == 0 && km.Length == 0)
                        continue;
                    liste.Add(new GpsFiyatSatiri
                    {
                        ServisTipi = tip,
                        Kilometre = km.Length == 0 ? "-" : km,
                        MinibusFiyat = MetinYardimcisi.SayiVeyaSifir(ExcelYardimcisi.Deger(ws.Cell(r, 3))),
                        MidibusFiyat = MetinYardimcisi.SayiVeyaSifir(ExcelYardimcisi.Deger(ws.Cell(r, 4))),
                        OtobusFiyat = MetinYardimcisi.SayiVeyaSifir(ExcelYardimcisi.Deger(ws.Cell(r, 5)))
                    });
                }
            }
            return liste;
        }

        public static void FiyatListesiExcelKaydet(IList<GpsFiyatSatiri> satirlar, string dosyaYolu)
        {
            using (XLWorkbook wb = new XLWorkbook())
            {
                IXLWorksheet ws = wb.Worksheets.Add("Sheet1");
                string[] basliklar = { "Servis Tipi", "Kilometre", "Minibüs", "Midibüs", "Otobüs" };
                for (int c = 0; c < basliklar.Length; c++)
                    ws.Cell(1, c + 1).Value = basliklar[c];
                ws.Range(1, 1, 1, 5).Style.Font.Bold = true;

                int r = 2;
                if (satirlar != null)
                {
                    foreach (GpsFiyatSatiri s in satirlar)
                    {
                        if (string.IsNullOrWhiteSpace(s.ServisTipi))
                            continue;
                        ws.Cell(r, 1).Value = s.ServisTipi.Trim();
                        decimal? kmSayi = MetinYardimcisi.Sayi(s.Kilometre);
                        if (kmSayi.HasValue && (s.Kilometre ?? "").Trim() != "-")
                            ws.Cell(r, 2).Value = (double)kmSayi.Value;
                        else
                            ws.Cell(r, 2).Value = string.IsNullOrWhiteSpace(s.Kilometre) ? "-" : s.Kilometre.Trim();
                        ws.Cell(r, 3).Value = (double)s.MinibusFiyat;
                        ws.Cell(r, 4).Value = (double)s.MidibusFiyat;
                        ws.Cell(r, 5).Value = (double)s.OtobusFiyat;
                        r++;
                    }
                }
                ws.Columns(1, 5).AdjustToContents();
                wb.SaveAs(dosyaYolu);
            }
        }

        // ------------------------------------------------------------------ Sütun eşleştirme metni

        public static string SutunEslestirmeMetniniOku(string uygulamaKlasoru)
        {
            if (File.Exists(KullaniciSutunEslestirmeDosyasi))
                return File.ReadAllText(KullaniciSutunEslestirmeDosyasi, Encoding.UTF8);

            if (!string.IsNullOrEmpty(uygulamaKlasoru))
            {
                string yerel = Path.Combine(uygulamaKlasoru, SutunEslestirmeAyarlari.DosyaAdi);
                if (File.Exists(yerel))
                    return File.ReadAllText(yerel, Encoding.UTF8);
                string ornek = Path.Combine(uygulamaKlasoru, @"Ayarlar\SutunEslestirme.ornek.txt");
                if (File.Exists(ornek))
                    return File.ReadAllText(ornek, Encoding.UTF8);
            }
            return "# Örnek:\r\n# Araclar = MOBILEUNIT, ARAC_LISTESI\r\n# Araclar.Plaka = PLATE\r\n";
        }

        public static void SutunEslestirmeMetniniKaydet(string metin)
        {
            Directory.CreateDirectory(BaglantiYoneticisi.AyarKlasoru);
            File.WriteAllText(KullaniciSutunEslestirmeDosyasi, metin ?? "", new UTF8Encoding(true));
        }

        // ------------------------------------------------------------------ yardımcılar

        private static string S(decimal d)
        {
            return d.ToString(CultureInfo.InvariantCulture);
        }

        private static string MetinAttr(XElement e, string ad, string varsayilan = "")
        {
            XAttribute a = e.Attribute(ad);
            return a == null ? varsayilan : a.Value;
        }

        private static string ElementMetin(XElement e, string ad, string varsayilan = "")
        {
            XElement alt = e.Element(ad);
            return alt == null ? varsayilan : alt.Value;
        }

        private static decimal SayiAttr(XElement e, string ad, decimal varsayilan)
        {
            XAttribute a = e.Attribute(ad);
            decimal d;
            if (a != null && decimal.TryParse(a.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out d))
                return d;
            return varsayilan;
        }

        private static int? TamSayiAttr(XElement e, string ad)
        {
            XAttribute a = e.Attribute(ad);
            int i;
            if (a != null && !string.IsNullOrWhiteSpace(a.Value) && int.TryParse(a.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out i))
                return i;
            return null;
        }

        private static bool BoolAttr(XElement e, string ad, bool varsayilan)
        {
            XAttribute a = e.Attribute(ad);
            if (a == null || string.IsNullOrWhiteSpace(a.Value))
                return varsayilan;
            return string.Equals(a.Value, "true", StringComparison.OrdinalIgnoreCase) || a.Value == "1";
        }

        private static string DosyaAdiTemizle(string ad)
        {
            if (string.IsNullOrWhiteSpace(ad))
                return "Profil";
            StringBuilder sb = new StringBuilder();
            foreach (char c in ad.Trim())
            {
                if (Path.GetInvalidFileNameChars().Contains(c))
                    sb.Append('_');
                else
                    sb.Append(c);
            }
            return sb.Length == 0 ? "Profil" : sb.ToString();
        }
    }
}
