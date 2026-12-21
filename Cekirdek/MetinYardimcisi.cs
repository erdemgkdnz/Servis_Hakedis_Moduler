using System;
using System.Globalization;
using System.Text;

namespace Servis_Hakedis_Uygulamasi
{
    /// <summary>
    /// Farklı kaynaklardan gelen metin ve sayıları ortak biçime çeviren yardımcı metotlar.
    /// Sütun adları "ARAÇ SINIFI", "Arac Sinifi", "arac_sinifi" gibi farklı yazılsa da aynı kabul edilir.
    /// </summary>
    public static class MetinYardimcisi
    {
        private static readonly CultureInfo Turkce = new CultureInfo("tr-TR");

        /// <summary>Türkçe karakterleri sadeleştirir, büyük/küçük harf, boşluk ve noktalama farklarını kaldırır.</summary>
        public static string Anahtar(string metin)
        {
            if (string.IsNullOrWhiteSpace(metin))
                return "";

            StringBuilder sb = new StringBuilder(metin.Length);
            foreach (char c in metin.Trim())
            {
                switch (c)
                {
                    case 'ç': case 'Ç': sb.Append('c'); break;
                    case 'ğ': case 'Ğ': sb.Append('g'); break;
                    case 'ı': case 'I': case 'İ': case 'i': sb.Append('i'); break;
                    case 'ö': case 'Ö': sb.Append('o'); break;
                    case 'ş': case 'Ş': sb.Append('s'); break;
                    case 'ü': case 'Ü': sb.Append('u'); break;
                    default:
                        if (char.IsLetterOrDigit(c))
                            sb.Append(char.ToLowerInvariant(c));
                        break;
                }
            }
            return sb.ToString();
        }

        public static bool AyniMi(string a, string b)
        {
            return Anahtar(a) == Anahtar(b);
        }

        public static string Metin(object deger)
        {
            if (deger == null || deger == DBNull.Value)
                return "";
            return Convert.ToString(deger, CultureInfo.InvariantCulture).Trim();
        }

        /// <summary>
        /// Sayıyı esnek biçimde okur: 1250,50 / 1.250,50 / 1250.50 / "1.250 TL" / "%20" gibi yazımları tanır.
        /// Okunamazsa null döner.
        /// </summary>
        public static decimal? Sayi(object deger)
        {
            if (deger == null || deger == DBNull.Value)
                return null;

            if (deger is decimal) return (decimal)deger;
            if (deger is double) return (decimal)(double)deger;
            if (deger is float) return (decimal)(float)deger;
            if (deger is int) return (int)deger;
            if (deger is long) return (long)deger;
            if (deger is short) return (short)deger;
            if (deger is byte) return (byte)deger;
            if (deger is bool) return (bool)deger ? 1 : 0;

            string s = Metin(deger);
            if (s.Length == 0 || s == "-")
                return null;

            bool yuzde = s.Contains("%");
            StringBuilder sb = new StringBuilder();
            foreach (char c in s)
            {
                if (char.IsDigit(c) || c == ',' || c == '.' || c == '-')
                    sb.Append(c);
            }
            s = sb.ToString();
            if (s.Length == 0 || s == "-")
                return null;

            int virgul = s.LastIndexOf(',');
            int nokta = s.LastIndexOf('.');

            string normal;
            if (virgul >= 0 && nokta >= 0)
            {
                // İkisi de varsa sonda olan ondalık ayıracıdır
                normal = virgul > nokta
                    ? s.Replace(".", "").Replace(',', '.')
                    : s.Replace(",", "");
            }
            else if (virgul >= 0)
            {
                // Tek virgül ve arkasında 3 hane yoksa ondalık kabul edilir (1,5 / 12,75); "1,250" binlik sayılır
                normal = BinlikMi(s, ',') ? s.Replace(",", "") : s.Replace(',', '.');
            }
            else if (nokta >= 0)
            {
                normal = BinlikMi(s, '.') ? s.Replace(".", "") : s;
            }
            else
            {
                normal = s;
            }

            decimal sonuc;
            if (!decimal.TryParse(normal, NumberStyles.Number, CultureInfo.InvariantCulture, out sonuc))
                return null;

            return yuzde ? sonuc / 100m : sonuc;
        }

        // "1.250" veya "12.500.000" gibi, ayıracın her seferinde tam 3 hane ayırdığı yazımlar binliktir
        private static bool BinlikMi(string s, char ayirac)
        {
            string[] parcalar = s.TrimStart('-').Split(ayirac);
            if (parcalar.Length < 2)
                return false;
            if (parcalar.Length > 2)
                return true;
            return parcalar[1].Length == 3 && parcalar[0].Length >= 1 && parcalar[0].Length <= 3 && parcalar[0] != "0";
        }

        public static decimal SayiVeyaSifir(object deger)
        {
            decimal? s = Sayi(deger);
            return s.HasValue ? s.Value : 0m;
        }

        public static int? TamSayi(object deger)
        {
            decimal? s = Sayi(deger);
            if (!s.HasValue)
                return null;
            return (int)Math.Round(s.Value, MidpointRounding.AwayFromZero);
        }

        /// <summary>Tarihi okur: DateTime, Excel seri numarası veya "01.12.2026" / "2026-12-01" gibi metin.</summary>
        public static DateTime? Tarih(object deger)
        {
            if (deger == null || deger == DBNull.Value)
                return null;
            if (deger is DateTime)
                return (DateTime)deger;

            if (deger is double || deger is decimal || deger is int)
            {
                double seri = Convert.ToDouble(deger, CultureInfo.InvariantCulture);
                if (seri > 20000 && seri < 80000)
                    return DateTime.FromOADate(seri);
                return null;
            }

            string s = Metin(deger);
            if (s.Length == 0)
                return null;

            DateTime t;
            string[] bicimler = { "dd.MM.yyyy", "d.M.yyyy", "dd/MM/yyyy", "d/M/yyyy", "yyyy-MM-dd", "yyyy-MM-ddTHH:mm:ss", "dd.MM.yyyy HH:mm", "dd.MM.yyyy HH:mm:ss" };
            if (DateTime.TryParseExact(s, bicimler, CultureInfo.InvariantCulture, DateTimeStyles.None, out t))
                return t;
            if (DateTime.TryParse(s, Turkce, DateTimeStyles.None, out t))
                return t;
            if (DateTime.TryParse(s, CultureInfo.InvariantCulture, DateTimeStyles.None, out t))
                return t;
            return null;
        }

        /// <summary>
        /// Araç sınıfını (koltuk kapasitesi) okur: 46 / 27 / 19 gibi sayılar,
        /// "Otobüs" / "Midibüs" / "Minibüs" yazıları, tanımlı özel sınıflar veya "27 kişilik" gibi metinler.
        /// </summary>
        public static int? Sinif(object deger, System.Collections.Generic.IList<AracSinifiTanimi> siniflar = null)
        {
            if (deger == null || deger == DBNull.Value)
                return null;

            string anahtar = Anahtar(Metin(deger));
            if (anahtar.Length == 0)
                return null;

            int? eslesen = AracSiniflari.AnahtardanBul(anahtar, siniflar);
            if (eslesen.HasValue)
                return eslesen.Value;

            StringBuilder rakamlar = new StringBuilder();
            foreach (char c in anahtar)
            {
                if (char.IsDigit(c)) rakamlar.Append(c);
                else if (rakamlar.Length > 0) break;
            }

            int sinif;
            if (rakamlar.Length > 0 && int.TryParse(rakamlar.ToString(), out sinif) && sinif > 0)
                return sinif;
            return null;
        }

        /// <summary>Plakayı karşılaştırma için sadeleştirir: "06 abc 123" ile "06ABC123" aynı kabul edilir.</summary>
        public static string PlakaAnahtari(string plaka)
        {
            return Anahtar(plaka).ToUpperInvariant();
        }

        /// <summary>Plakayı ekranda gösterilecek biçime getirir (büyük harf, tek boşluk).</summary>
        public static string PlakaDuzenle(string plaka)
        {
            if (string.IsNullOrWhiteSpace(plaka))
                return "";
            string[] parcalar = plaka.Trim().ToUpper(Turkce).Split(new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
            return string.Join(" ", parcalar);
        }

        /// <summary>SMS gibi Türkçe karakter desteklemeyen yerler için harfleri sadeleştirir.</summary>
        public static string AsciiYap(string metin)
        {
            if (string.IsNullOrEmpty(metin))
                return "";
            StringBuilder sb = new StringBuilder(metin.Length);
            foreach (char c in metin)
            {
                switch (c)
                {
                    case 'ç': sb.Append('c'); break;
                    case 'Ç': sb.Append('C'); break;
                    case 'ğ': sb.Append('g'); break;
                    case 'Ğ': sb.Append('G'); break;
                    case 'ı': sb.Append('i'); break;
                    case 'İ': sb.Append('I'); break;
                    case 'ö': sb.Append('o'); break;
                    case 'Ö': sb.Append('O'); break;
                    case 'ş': sb.Append('s'); break;
                    case 'Ş': sb.Append('S'); break;
                    case 'ü': sb.Append('u'); break;
                    case 'Ü': sb.Append('U'); break;
                    default: sb.Append(c); break;
                }
            }
            return sb.ToString();
        }

        public static string Para(decimal tutar)
        {
            return tutar.ToString("N2", Turkce);
        }
    }

    /// <summary>Kullanıcı tarafından eklenip değiştirilebilen araç sınıfı (kapasite) tanımı.</summary>
    public class AracSinifiTanimi
    {
        public AracSinifiTanimi()
        {
            Ad = "";
            AnahtarKelimeler = "";
        }

        public AracSinifiTanimi(int kapasite, string ad, string anahtarKelimeler)
        {
            Kapasite = kapasite;
            Ad = ad ?? "";
            AnahtarKelimeler = anahtarKelimeler ?? "";
        }

        public int Kapasite { get; set; }
        public string Ad { get; set; }

        /// <summary>Virgülle ayrılmış eş anlamlılar (örn. "otobüs, büyük otobüs").</summary>
        public string AnahtarKelimeler { get; set; }

        public AracSinifiTanimi Kopya()
        {
            return new AracSinifiTanimi(Kapasite, Ad, AnahtarKelimeler);
        }
    }

    public static class AracSiniflari
    {
        public const int Otobus = 46;
        public const int Midibus = 27;
        public const int Minibus = 19;

        public static System.Collections.Generic.List<AracSinifiTanimi> Varsayilanlar()
        {
            return new System.Collections.Generic.List<AracSinifiTanimi>
            {
                new AracSinifiTanimi(Otobus, "Otobüs", "otobus"),
                new AracSinifiTanimi(Midibus, "Midibüs", "midibus"),
                new AracSinifiTanimi(Minibus, "Minibüs", "minibus")
            };
        }

        public static System.Collections.Generic.IList<AracSinifiTanimi> AktifListe
        {
            get
            {
                HakedisKurallari k = HakedisKurallari.Aktif;
                return k != null && k.AracSiniflari != null && k.AracSiniflari.Count > 0
                    ? (System.Collections.Generic.IList<AracSinifiTanimi>)k.AracSiniflari
                    : Varsayilanlar();
            }
        }

        public static string Ad(int? sinif, System.Collections.Generic.IList<AracSinifiTanimi> siniflar = null)
        {
            if (!sinif.HasValue) return "";
            System.Collections.Generic.IList<AracSinifiTanimi> liste = siniflar ?? AktifListe;
            foreach (AracSinifiTanimi t in liste)
            {
                if (t.Kapasite == sinif.Value && !string.IsNullOrWhiteSpace(t.Ad))
                    return t.Ad;
            }
            switch (sinif.Value)
            {
                case Otobus: return "Otobüs";
                case Midibus: return "Midibüs";
                case Minibus: return "Minibüs";
                default: return sinif.Value + " kişilik";
            }
        }

        public static int? AnahtardanBul(string anahtar, System.Collections.Generic.IList<AracSinifiTanimi> siniflar = null)
        {
            if (string.IsNullOrEmpty(anahtar))
                return null;

            System.Collections.Generic.IList<AracSinifiTanimi> liste = siniflar ?? AktifListe;
            foreach (AracSinifiTanimi t in liste)
            {
                if (t.Kapasite <= 0)
                    continue;
                string adAnahtar = MetinYardimcisi.Anahtar(t.Ad);
                if (adAnahtar.Length >= 3 && !TumRakamMi(adAnahtar) && anahtar.Contains(adAnahtar))
                    return t.Kapasite;

                if (!string.IsNullOrWhiteSpace(t.AnahtarKelimeler))
                {
                    string[] parcalar = t.AnahtarKelimeler.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries);
                    foreach (string p in parcalar)
                    {
                        string pk = MetinYardimcisi.Anahtar(p);
                        if (pk.Length == 0)
                            continue;
                        if (anahtar == pk || (pk.Length >= 3 && !TumRakamMi(pk) && anahtar.Contains(pk)))
                            return t.Kapasite;
                    }
                }
            }
            return null;
        }

        public static bool SinifSutunAdiMi(string sutunAdi, System.Collections.Generic.IList<AracSinifiTanimi> siniflar = null)
        {
            string k = MetinYardimcisi.Anahtar(sutunAdi);
            if (k.Length == 0)
                return false;
            if (TumRakamMi(k))
                return true;
            return AnahtardanBul(k, siniflar).HasValue;
        }

        private static bool TumRakamMi(string s)
        {
            for (int i = 0; i < s.Length; i++)
            {
                if (!char.IsDigit(s[i]))
                    return false;
            }
            return s.Length > 0;
        }
    }
}
