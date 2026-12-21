using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Linq;
using System.Text;

namespace Servis_Hakedis_Uygulamasi
{
    /// <summary>Hesap sonucunu ekranda ve Excel'de gösterilecek tablolara çevirir.</summary>
    public static class SonucTablolari
    {
        public const string DurumSutunu = "Durum";

        public static readonly string[] AyAdlari =
        {
            "Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran", "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık"
        };

        public static string AyAdi(int ay)
        {
            return ay >= 1 && ay <= 12 ? AyAdlari[ay - 1] : ay.ToString();
        }

        /// <summary>Para olarak biçimlenecek sütunlar.</summary>
        public static readonly HashSet<string> ParaSutunlari = new HashSet<string>
        {
            "Barem", "Normal", "Vardiya", "Teknokent", "Ring", "Fazla Mesai", "Hafta Sonu İlave", "Vardiya Yardım",
            "Ekstra", "Kesinti", "Matrah", "KDV", "Tevkifat", "Genel Toplam", "Birim Fiyat", "Tutar",
            "Normal Tutar", "Vardiya Tutar", "Teknokent Tutar", "Toplam Tutar"
        };

        /// <summary>Toplam satırında toplanacak sütunlar.</summary>
        public static readonly HashSet<string> ToplamSutunlari = new HashSet<string>
        {
            "Normal", "Vardiya", "Teknokent", "Ring", "FM Sefer", "Fazla Mesai", "Hafta Sonu İlave", "Vardiya Yardım",
            "Ekstra", "Kesinti", "Matrah", "KDV", "Tevkifat", "Genel Toplam", "Tutar",
            "Normal Koltuk", "Normal Hat", "Normal Tutar", "Vardiya Koltuk", "Vardiya Hat", "Vardiya Tutar",
            "Teknokent Koltuk", "Teknokent Hat", "Teknokent Tutar", "Toplam Tutar", "Adet"
        };

        /// <summary>Plaka bazında hakediş (Excel: ARAC / SOLUCAN).</summary>
        public static DataTable AracOzeti(HakedisSonucu s)
        {
            DataTable t = new DataTable("Araç Hakedişleri");
            t.Columns.Add("Sıra", typeof(int));
            t.Columns.Add("Plaka", typeof(string));
            t.Columns.Add("Servis No", typeof(string));
            t.Columns.Add("Ad Soyad", typeof(string));
            t.Columns.Add("Sınıf", typeof(string));
            t.Columns.Add("Çalışma Günü", typeof(decimal));
            t.Columns.Add("Barem", typeof(decimal));
            foreach (string c in new[] { "Normal", "Vardiya", "Teknokent", "Ring" })
                t.Columns.Add(c, typeof(decimal));
            t.Columns.Add("FM Sefer", typeof(int));
            foreach (string c in new[] { "Fazla Mesai", "Hafta Sonu İlave", "Vardiya Yardım", "Ekstra", "Kesinti", "Matrah", "KDV", "Tevkifat", "Genel Toplam" })
                t.Columns.Add(c, typeof(decimal));
            t.Columns.Add(DurumSutunu, typeof(string));

            foreach (AracHakedisi a in s.Araclar)
            {
                List<string> durum = new List<string>();
                if (a.FiyatEksik) durum.Add("Fiyat eksik");
                if (a.AracListesindeYok) durum.Add("Araç listesinde yok");

                t.Rows.Add(a.Sira, a.Plaka, a.ServisNo, a.AdSoyad, a.Sinif.HasValue ? a.Sinif.Value.ToString() : "",
                    a.CalismaGunu, a.Barem, a.Normal, a.Vardiya, a.Teknokent, a.Ring, a.FazlaMesaiSeferSayisi, a.FazlaMesai,
                    a.HaftaSonuIlave, a.VardiyaYardim, a.Ekstra, a.Kesinti, a.Matrah, a.Kdv, a.Tevkifat, a.GenelToplam,
                    string.Join(", ", durum));
            }
            return t;
        }

        public static DataTable Detay(HakedisSonucu s)
        {
            DataTable t = new DataTable("Hesap Detayı");
            t.Columns.Add("Plaka", typeof(string));
            t.Columns.Add("Ad Soyad", typeof(string));
            t.Columns.Add("Kalem", typeof(string));
            t.Columns.Add("Tarife", typeof(string));
            t.Columns.Add("Sınıf", typeof(string));
            t.Columns.Add("Km", typeof(decimal));
            t.Columns.Add("Tek Sefer", typeof(decimal));
            t.Columns.Add("Gün", typeof(decimal));
            t.Columns.Add("Birim Fiyat", typeof(decimal));
            t.Columns.Add("Tutar", typeof(decimal));
            t.Columns.Add("Açıklama", typeof(string));
            t.Columns.Add(DurumSutunu, typeof(string));

            foreach (HesapSatiri d in s.Detaylar)
            {
                t.Rows.Add(d.Plaka, d.AdSoyad, d.Kalem, d.Tarife, d.Sinif.HasValue ? d.Sinif.Value.ToString() : "",
                    Bos(d.Km), Bos(d.TekSefer), Bos(d.Gun), Bos(d.BirimFiyat), d.Tutar, d.Aciklama,
                    d.FiyatYok ? "FİYAT YOK" : "");
            }
            return t;
        }

        public static DataTable Uyarilar(HakedisSonucu s)
        {
            DataTable t = new DataTable("Uyarılar");
            t.Columns.Add("Seviye", typeof(string));
            t.Columns.Add("Konu", typeof(string));
            t.Columns.Add("Plaka", typeof(string));
            t.Columns.Add("Mesaj", typeof(string));
            foreach (Uyari u in s.Uyarilar.OrderByDescending(x => x.Seviye))
                t.Rows.Add(u.SeviyeAdi, u.Konu, u.Plaka, u.Mesaj);
            return t;
        }

        /// <summary>Barem km bazında koltuk, hat ve tutar dağılımı (Excel: SERVİS RAPORU).</summary>
        public static DataTable KmDagilimi(HakedisSonucu s)
        {
            List<string> gruplar = new List<string> { "Normal", "Vardiya", "Teknokent" };
            foreach (KmRaporSatiri k in s.Rapor.KmDagilimi.Values)
            {
                foreach (string g in k.Koltuk.Keys.Concat(k.HatSayisi.Keys).Concat(k.Tutar.Keys))
                {
                    if (!string.IsNullOrWhiteSpace(g) && !gruplar.Contains(g))
                    {
                        gruplar.Add(g);
                        ParaSutunlari.Add(g + " Tutar");
                        ToplamSutunlari.Add(g + " Koltuk");
                        ToplamSutunlari.Add(g + " Hat");
                        ToplamSutunlari.Add(g + " Tutar");
                    }
                }
            }

            DataTable t = new DataTable("Servis Raporu");
            t.Columns.Add("Barem Km", typeof(decimal));
            foreach (string g in gruplar)
            {
                t.Columns.Add(g + " Koltuk", typeof(int));
                t.Columns.Add(g + " Hat", typeof(int));
                t.Columns.Add(g + " Tutar", typeof(decimal));
            }
            t.Columns.Add("Toplam Tutar", typeof(decimal));

            foreach (KmRaporSatiri k in s.Rapor.KmDagilimi.Values)
            {
                DataRow r = t.NewRow();
                r["Barem Km"] = k.Km;
                decimal toplam = 0m;
                foreach (string g in gruplar)
                {
                    int koltuk, hat;
                    decimal tutar;
                    k.Koltuk.TryGetValue(g, out koltuk);
                    k.HatSayisi.TryGetValue(g, out hat);
                    k.Tutar.TryGetValue(g, out tutar);
                    r[g + " Koltuk"] = koltuk;
                    r[g + " Hat"] = hat;
                    r[g + " Tutar"] = tutar;
                    toplam += tutar;
                }
                r["Toplam Tutar"] = toplam;
                t.Rows.Add(r);
            }
            return t;
        }

        public static DataTable AracSayilari(HakedisSonucu s)
        {
            DataTable t = new DataTable("Araç Sayıları");
            t.Columns.Add("Sınıf", typeof(string));
            t.Columns.Add("Adet", typeof(int));
            foreach (string g in s.Rapor.HatSayilari.Keys.OrderBy(x => x))
                t.Columns.Add(g + " Hat", typeof(int));

            foreach (KeyValuePair<int, int> a in s.Rapor.AracSayilari)
            {
                DataRow r = t.NewRow();
                r["Sınıf"] = AracSiniflari.Ad(a.Key) + " (" + a.Key + ")";
                r["Adet"] = a.Value;
                foreach (KeyValuePair<string, SortedDictionary<int, int>> g in s.Rapor.HatSayilari)
                {
                    int hat;
                    g.Value.TryGetValue(a.Key, out hat);
                    r[g.Key + " Hat"] = hat;
                }
                t.Rows.Add(r);
            }
            return t;
        }

        public static string RaporOzeti(HakedisSonucu s)
        {
            StringBuilder sb = new StringBuilder();
            HakedisAyarlari a = s.Ayarlar;
            sb.AppendLine("Dönem: " + AyAdi(a.Donem) + " " + a.Yil + "    KDV: %" + (a.KdvOrani * 100m).ToString("0.##")
                          + "    Tevkifat: KDV'nin " + Kesir(a.TevkifatOrani));
            sb.AppendLine("Araç sayısı: " + s.Araclar.Count + "    Toplam koltuk (hat bazında): " + s.Rapor.ToplamKoltuk.ToString("N0", Tr));
            sb.AppendLine("Matrah: " + MetinYardimcisi.Para(s.ToplamMatrah) + " TL    KDV: " + MetinYardimcisi.Para(s.ToplamKdv)
                          + " TL    Matrah + KDV: " + MetinYardimcisi.Para(s.ToplamMatrah + s.ToplamKdv) + " TL");
            sb.AppendLine("Tevkifat: " + MetinYardimcisi.Para(s.ToplamTevkifat) + " TL    Ödenecek (Genel Toplam): " + MetinYardimcisi.Para(s.ToplamGenel) + " TL");
            if (s.PlakasizTutar != 0m)
                sb.AppendLine("Plakası olmadığı için hiçbir araca yazılmayan tutar: " + MetinYardimcisi.Para(s.PlakasizTutar) + " TL");
            return sb.ToString();
        }

        /// <summary>0,5 → "5/10", 0,2 → "2/10".</summary>
        public static string Kesir(decimal oran)
        {
            decimal onda = oran * 10m;
            if (onda == Math.Round(onda))
                return ((int)onda) + "/10";
            return "%" + (oran * 100m).ToString("0.##");
        }

        private static readonly CultureInfo Tr = new CultureInfo("tr-TR");

        private static object Bos(decimal? d)
        {
            return d.HasValue ? (object)d.Value : DBNull.Value;
        }
    }

    /// <summary>
    /// Araç sahiplerine gönderilecek hakediş bilgilendirme metni (Excel'deki SMS makrosunun ürettiği metnin aynısı).
    /// Uygulama SMS GÖNDERMEZ; metinler kopyalanıp kurumun onaylı gönderim aracıyla iletilebilir.
    /// </summary>
    public static class SmsMetni
    {
        private static readonly string[] Aylar =
        {
            "Ocak", "Subat", "Mart", "Nisan", "Mayis", "Haziran", "Temmuz", "Agustos", "Eylul", "Ekim", "Kasim", "Aralik"
        };

        public static string Olustur(AracHakedisi a, HakedisAyarlari ayar)
        {
            string ay = ayar.Donem >= 1 && ayar.Donem <= 12 ? Aylar[ayar.Donem - 1] : ayar.Donem.ToString();
            StringBuilder sb = new StringBuilder();
            sb.Append("Sn ").Append(a.AdSoyad).Append(' ').Append(ay).Append(" ayi ").Append(a.Plaka)
              .Append(" plakali (").Append(a.ServisNo).Append(") hakedis bilgileriniz asagidaki gibidir. Iyi gunler dileriz.");
            sb.AppendLine();
            sb.AppendLine();
            Satir(sb, "Calisma Gunu", a.CalismaGunu.ToString("0.##"), false);
            Satir(sb, "Normal Mesai", P(a.Normal), true);
            Satir(sb, "Vardiya", P(a.Vardiya), true);
            Satir(sb, "Haftasonu Ilave Vrd", P(a.HaftaSonuIlave), true);
            Satir(sb, "Vrd Yrd", P(a.VardiyaYardim), true);
            Satir(sb, "Teknokent Tutar", P(a.Teknokent), true);
            Satir(sb, "FM Tutar", P(a.FazlaMesai), true);
            Satir(sb, "Ring", P(a.Ring), true);
            Satir(sb, "Barem", P(a.Barem), true);
            Satir(sb, "Extra Calisma", P(a.Ekstra), true);
            Satir(sb, "Kesinti", P(a.Kesinti), true);
            Satir(sb, "Matrah", P(a.Matrah), true);
            Satir(sb, "Tevkifat(" + (ayar.KdvOrani * ayar.TevkifatOrani * 100m).ToString("0.##") + ")", P(a.Tevkifat), true);
            Satir(sb, "KDV(" + (ayar.KdvOrani * 100m).ToString("0.##") + ")", P(a.Kdv), true);
            Satir(sb, "G. Toplam", P(a.GenelToplam), true);
            return MetinYardimcisi.AsciiYap(sb.ToString().TrimEnd());
        }

        public static string Tumu(HakedisSonucu s)
        {
            StringBuilder sb = new StringBuilder();
            foreach (AracHakedisi a in s.Araclar.Where(x => !x.AracListesindeYok))
            {
                sb.AppendLine("==== " + a.Plaka + (string.IsNullOrEmpty(a.Telefon) ? "" : "  (tel: " + TelefonMaskele(a.Telefon) + ")"));
                sb.AppendLine(Olustur(a, s.Ayarlar));
                sb.AppendLine();
            }
            sb.AppendLine("Toplam Matrah: " + MetinYardimcisi.Para(s.ToplamMatrah) + " TL");
            return sb.ToString();
        }

        /// <summary>Ekranda telefonun yalnızca son 4 hanesi görünür.</summary>
        public static string TelefonMaskele(string tel)
        {
            string rakam = new string((tel ?? "").Where(char.IsDigit).ToArray());
            if (rakam.Length <= 4)
                return rakam;
            return new string('*', rakam.Length - 4) + rakam.Substring(rakam.Length - 4);
        }

        private static void Satir(StringBuilder sb, string ad, string deger, bool tl)
        {
            sb.Append(ad).Append(": ").Append(deger);
            if (tl) sb.Append(" TL");
            sb.AppendLine();
        }

        // Excel makrosundaki Format(x, "##,###.#0") karşılığı; 0 ise "0"
        private static string P(decimal d)
        {
            return d == 0m ? "0" : MetinYardimcisi.Para(d);
        }
    }
}
