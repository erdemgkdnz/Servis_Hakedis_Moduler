using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using ClosedXML.Excel;

namespace Servis_Hakedis_Uygulamasi
{
    // Desteklenen ham tablo kaynakları: Excel (.xlsx/.xlsm), CSV/TXT/TSV, XML, JSON, SQL Server ve bunları içeren klasör.
    // Yeni bir tür (örn. Access, PostgreSQL, web servisi) eklemek için ITabloKaynagi'nı uygulayan bir sınıf yazın
    // ve VeriKaynagiFabrikasi'na bir satır ekleyin.

    /// <summary>ClosedXML'in eski (0.9x) ve yeni (0.100+) sürümlerinde aynı çalışan hücre okuma.</summary>
    public static class ExcelYardimcisi
    {
        public static object Deger(IXLCell hucre)
        {
            if (hucre == null)
                return null;

            try
            {
                if (hucre.HasFormula)
                    return OnbellekDegeri(hucre.CachedValue);

                if (hucre.IsEmpty())
                    return null;

                switch (hucre.DataType)
                {
                    case XLDataType.Number: return hucre.GetDouble();
                    case XLDataType.DateTime: return hucre.GetDateTime();
                    case XLDataType.Boolean: return hucre.GetBoolean();
                    case XLDataType.Text: return hucre.GetString();
                    default:
                        string s = hucre.GetString();
                        return s.Length == 0 ? null : s;
                }
            }
            catch
            {
                return null;
            }
        }

        /// <summary>Formül hücresinin dosyada kayıtlı son değeri (formül yeniden hesaplanmaz).</summary>
        private static object OnbellekDegeri(object o)
        {
            if (o == null || o is double || o is DateTime || o is bool || o is decimal || o is int)
                return o;
            string s = o as string ?? o.ToString();
            if (s.Length == 0 || s.StartsWith("#"))
                return null;
            return s;
        }

        public static bool HakedisExceliMi(string yol)
        {
            using (XLWorkbook wb = new XLWorkbook(yol))
                return HakedisExceliMi(wb);
        }

        /// <summary>HAKEDIS_2026.xlsm düzenindeki çalışma kitabı mı (AYARLAR + BAŞLIKLAR sayfaları)?</summary>
        public static bool HakedisExceliMi(XLWorkbook wb)
        {
            return SayfaBul(wb, "AYARLAR") != null && SayfaBul(wb, "BAŞLIKLAR") != null;
        }

        public static IXLWorksheet SayfaBul(XLWorkbook wb, string ad)
        {
            string k = MetinYardimcisi.Anahtar(ad);
            return wb.Worksheets.FirstOrDefault(s => MetinYardimcisi.Anahtar(s.Name) == k);
        }
    }

    /// <summary>Excel dosyasındaki her sayfayı bir tablo olarak okur. Başlık satırı otomatik bulunur.</summary>
    public class ExcelTabloKaynagi : ITabloKaynagi
    {
        private readonly string yol;
        private readonly SutunEslestirmeAyarlari eslestirme;

        public ExcelTabloKaynagi(string yol, SutunEslestirmeAyarlari eslestirme = null)
        {
            this.yol = yol;
            this.eslestirme = eslestirme ?? SutunEslestirmeAyarlari.Varsayilan();
        }

        public string Ad { get { return Path.GetFileName(yol); } }

        public DataSet TablolariOku(CancellationToken iptal)
        {
            DataSet ds = new DataSet();
            HashSet<string> bilinen = eslestirme.TumAlanAdlari();

            using (XLWorkbook wb = new XLWorkbook(yol))
            {
                foreach (IXLWorksheet sayfa in wb.Worksheets)
                {
                    iptal.ThrowIfCancellationRequested();
                    if (sayfa.Visibility != XLWorksheetVisibility.Visible && wb.Worksheets.Count > 1)
                        continue;

                    DataTable t = SayfayiOku(sayfa, bilinen);
                    if (t != null)
                    {
                        t.TableName = BenzersizAd(ds, sayfa.Name);
                        ds.Tables.Add(t);
                    }
                }
            }
            return ds;
        }

        public static DataTable SayfayiOku(IXLWorksheet sayfa, HashSet<string> bilinenAdlar)
        {
            IXLCell sonHucre = sayfa.LastCellUsed();
            if (sonHucre == null)
                return null;

            int sonSatir = sonHucre.Address.RowNumber;
            IXLColumn sonSutunNesnesi = sayfa.LastColumnUsed();
            int sonSutun = Math.Min(sonSutunNesnesi != null ? sonSutunNesnesi.ColumnNumber() : sonHucre.Address.ColumnNumber, 300);
            sonSatir = Math.Min(sonSatir, 200000);

            int baslik = BaslikSatiriniBul(sayfa, sonSatir, sonSutun, bilinenAdlar);
            if (baslik < 1)
                return null;

            DataTable t = new DataTable();
            List<int> sutunlar = new List<int>();
            for (int c = 1; c <= sonSutun; c++)
            {
                string ad = MetinYardimcisi.Metin(ExcelYardimcisi.Deger(sayfa.Cell(baslik, c)));
                if (ad.Length == 0)
                    continue;
                t.Columns.Add(BenzersizSutun(t, ad), typeof(object));
                sutunlar.Add(c);
            }
            if (sutunlar.Count == 0)
                return null;

            for (int r = baslik + 1; r <= sonSatir; r++)
            {
                object[] degerler = new object[sutunlar.Count];
                bool dolu = false;
                for (int i = 0; i < sutunlar.Count; i++)
                {
                    object d = ExcelYardimcisi.Deger(sayfa.Cell(r, sutunlar[i]));
                    degerler[i] = d ?? DBNull.Value;
                    if (d != null && MetinYardimcisi.Metin(d).Length > 0)
                        dolu = true;
                }
                if (dolu)
                    t.Rows.Add(degerler);
            }
            return t;
        }

        /// <summary>İlk 30 satırdan, bilinen sütun adlarını en çok içeren satırı başlık kabul eder.</summary>
        private static int BaslikSatiriniBul(IXLWorksheet sayfa, int sonSatir, int sonSutun, HashSet<string> bilinen)
        {
            int enIyi = -1, enIyiPuan = 0, ilkDolu = -1;
            for (int r = 1; r <= Math.Min(sonSatir, 30); r++)
            {
                int puan = 0, metin = 0;
                for (int c = 1; c <= Math.Min(sonSutun, 80); c++)
                {
                    object d = ExcelYardimcisi.Deger(sayfa.Cell(r, c));
                    string s = d as string;
                    if (s == null)
                        continue;
                    metin++;
                    string k = MetinYardimcisi.Anahtar(s);
                    if (bilinen.Contains(k) || k.EndsWith("km") || k.EndsWith("teksefer"))
                        puan++;
                }
                if (metin > 0 && ilkDolu < 0)
                    ilkDolu = r;
                if (puan > enIyiPuan)
                {
                    enIyiPuan = puan;
                    enIyi = r;
                }
            }
            return enIyiPuan >= 2 ? enIyi : ilkDolu;
        }

        public static string BenzersizAd(DataSet ds, string ad)
        {
            string sonuc = ad;
            int i = 2;
            while (ds.Tables.Contains(sonuc))
                sonuc = ad + " (" + i++ + ")";
            return sonuc;
        }

        public static string BenzersizSutun(DataTable t, string ad)
        {
            string sonuc = ad;
            int i = 2;
            while (t.Columns.Contains(sonuc))
                sonuc = ad + " (" + i++ + ")";
            return sonuc;
        }
    }

    /// <summary>
    /// CSV / TXT / TSV dosyası. Ayırıcı (; , sekme |) ve kodlama (UTF-8 veya Türkçe Windows-1254) otomatik bulunur.
    /// Tablo adı dosya adıdır: "Araclar.csv", "Tarifeler.csv"...
    /// </summary>
    public class CsvTabloKaynagi : ITabloKaynagi
    {
        private readonly string yol;

        public CsvTabloKaynagi(string yol)
        {
            this.yol = yol;
        }

        public string Ad { get { return Path.GetFileName(yol); } }

        public DataSet TablolariOku(CancellationToken iptal)
        {
            string metin = MetniOku(yol);
            List<List<string>> satirlar = Ayristir(metin, AyiriciBul(metin));

            DataTable t = new DataTable(Path.GetFileNameWithoutExtension(yol));
            if (satirlar.Count > 0)
            {
                foreach (string ad in satirlar[0])
                    t.Columns.Add(ExcelTabloKaynagi.BenzersizSutun(t, ad.Trim().Length == 0 ? "Sütun" + (t.Columns.Count + 1) : ad.Trim()), typeof(object));

                for (int i = 1; i < satirlar.Count; i++)
                {
                    if (i % 5000 == 0)
                        iptal.ThrowIfCancellationRequested();
                    List<string> s = satirlar[i];
                    if (s.All(x => x.Trim().Length == 0))
                        continue;
                    object[] degerler = new object[t.Columns.Count];
                    for (int c = 0; c < degerler.Length; c++)
                        degerler[c] = c < s.Count ? (object)s[c].Trim() : DBNull.Value;
                    t.Rows.Add(degerler);
                }
            }

            DataSet ds = new DataSet();
            ds.Tables.Add(t);
            return ds;
        }

        public static string MetniOku(string yol)
        {
            byte[] baytlar = File.ReadAllBytes(yol);
            if (baytlar.Length >= 3 && baytlar[0] == 0xEF && baytlar[1] == 0xBB && baytlar[2] == 0xBF)
                return Encoding.UTF8.GetString(baytlar, 3, baytlar.Length - 3);
            if (baytlar.Length >= 2 && baytlar[0] == 0xFF && baytlar[1] == 0xFE)
                return Encoding.Unicode.GetString(baytlar, 2, baytlar.Length - 2);

            try
            {
                return new UTF8Encoding(false, true).GetString(baytlar);
            }
            catch (DecoderFallbackException)
            {
                // Türkçe Windows'ta Excel'in "CSV olarak kaydet" çıktısı genelde Windows-1254'tür
                try { return Encoding.GetEncoding(1254).GetString(baytlar); }
                catch { return Encoding.Default.GetString(baytlar); }
            }
        }

        public static char AyiriciBul(string metin)
        {
            int son = metin.IndexOf('\n');
            string ilk = son > 0 ? metin.Substring(0, son) : metin;
            char[] adaylar = { ';', '\t', ',', '|' };
            char enIyi = ';';
            int enCok = -1;
            foreach (char a in adaylar)
            {
                int adet = 0;
                bool tirnak = false;
                foreach (char c in ilk)
                {
                    if (c == '"') tirnak = !tirnak;
                    else if (c == a && !tirnak) adet++;
                }
                if (adet > enCok)
                {
                    enCok = adet;
                    enIyi = a;
                }
            }
            return enIyi;
        }

        /// <summary>Tırnaklı alanları ("a;b", "" kaçışı) ve alan içindeki satır sonlarını destekler.</summary>
        public static List<List<string>> Ayristir(string metin, char ayirici)
        {
            List<List<string>> satirlar = new List<List<string>>();
            List<string> satir = new List<string>();
            StringBuilder alan = new StringBuilder();
            bool tirnak = false;

            for (int i = 0; i < metin.Length; i++)
            {
                char c = metin[i];
                if (tirnak)
                {
                    if (c == '"')
                    {
                        if (i + 1 < metin.Length && metin[i + 1] == '"') { alan.Append('"'); i++; }
                        else tirnak = false;
                    }
                    else alan.Append(c);
                }
                else if (c == '"' && alan.Length == 0) tirnak = true;
                else if (c == ayirici) { satir.Add(alan.ToString()); alan.Clear(); }
                else if (c == '\r') { }
                else if (c == '\n')
                {
                    satir.Add(alan.ToString());
                    alan.Clear();
                    satirlar.Add(satir);
                    satir = new List<string>();
                }
                else alan.Append(c);
            }

            if (alan.Length > 0 || satir.Count > 0)
            {
                satir.Add(alan.ToString());
                satirlar.Add(satir);
            }
            return satirlar;
        }
    }

    /// <summary>XML dosyası (DataSet.ReadXml biçimi: kök altında tablo adlı tekrarlayan öğeler).</summary>
    public class XmlTabloKaynagi : ITabloKaynagi
    {
        private readonly string yol;

        public XmlTabloKaynagi(string yol)
        {
            this.yol = yol;
        }

        public string Ad { get { return Path.GetFileName(yol); } }

        public DataSet TablolariOku(CancellationToken iptal)
        {
            DataSet ds = new DataSet();
            ds.ReadXml(yol);
            return ds;
        }
    }

    /// <summary>
    /// JSON dosyası. Desteklenen biçimler:
    ///   { "Araclar": [ {...}, {...} ], "Tarifeler": [ ... ], "Ayarlar": { "Dönem": 12, ... } }
    ///   [ {...}, {...} ]   → tek tablo, adı dosya adı
    /// Ek kütüphane gerektirmez.
    /// </summary>
    public class JsonTabloKaynagi : ITabloKaynagi
    {
        private readonly string yol;

        public JsonTabloKaynagi(string yol)
        {
            this.yol = yol;
        }

        public string Ad { get { return Path.GetFileName(yol); } }

        public DataSet TablolariOku(CancellationToken iptal)
        {
            object kok = new BasitJson(CsvTabloKaynagi.MetniOku(yol)).Oku();
            DataSet ds = new DataSet();

            Dictionary<string, object> nesne = kok as Dictionary<string, object>;
            List<object> dizi = kok as List<object>;

            if (dizi != null)
            {
                TabloEkle(ds, Path.GetFileNameWithoutExtension(yol), dizi);
            }
            else if (nesne != null)
            {
                bool tabloVar = nesne.Values.Any(v => v is List<object> || v is Dictionary<string, object>);
                if (!tabloVar)
                {
                    TabloEkle(ds, Path.GetFileNameWithoutExtension(yol), new List<object> { nesne });
                }
                else
                {
                    foreach (KeyValuePair<string, object> p in nesne)
                    {
                        if (p.Value is List<object>)
                            TabloEkle(ds, p.Key, (List<object>)p.Value);
                        else if (p.Value is Dictionary<string, object>)
                            TabloEkle(ds, p.Key, new List<object> { p.Value });
                    }
                }
            }
            return ds;
        }

        private static void TabloEkle(DataSet ds, string ad, List<object> satirlar)
        {
            DataTable t = new DataTable(ExcelTabloKaynagi.BenzersizAd(ds, ad));
            foreach (object o in satirlar)
            {
                Dictionary<string, object> s = o as Dictionary<string, object>;
                if (s == null)
                    continue;
                foreach (string k in s.Keys)
                    if (!t.Columns.Contains(k))
                        t.Columns.Add(k, typeof(object));
            }
            foreach (object o in satirlar)
            {
                Dictionary<string, object> s = o as Dictionary<string, object>;
                if (s == null)
                    continue;
                DataRow r = t.NewRow();
                foreach (KeyValuePair<string, object> p in s)
                    r[p.Key] = p.Value is List<object> || p.Value is Dictionary<string, object> ? (object)p.Value.ToString() : (p.Value ?? DBNull.Value);
                t.Rows.Add(r);
            }
            ds.Tables.Add(t);
        }

        /// <summary>Küçük, bağımlılıksız JSON okuyucu (nesne, dizi, metin, sayı, true/false/null).</summary>
        private class BasitJson
        {
            private readonly string s;
            private int i;

            public BasitJson(string metin)
            {
                s = metin;
            }

            public object Oku()
            {
                object o = Deger();
                Bosluk();
                if (i < s.Length)
                    throw new FormatException("JSON sonunda beklenmeyen karakter (konum " + i + ").");
                return o;
            }

            private void Bosluk()
            {
                while (i < s.Length && char.IsWhiteSpace(s[i])) i++;
            }

            private object Deger()
            {
                Bosluk();
                if (i >= s.Length) throw new FormatException("JSON beklenmedik şekilde bitti.");
                char c = s[i];
                if (c == '{') return Nesne();
                if (c == '[') return Dizi();
                if (c == '"') return Metin();
                if (s.Length - i >= 4 && string.CompareOrdinal(s, i, "true", 0, 4) == 0) { i += 4; return true; }
                if (s.Length - i >= 5 && string.CompareOrdinal(s, i, "false", 0, 5) == 0) { i += 5; return false; }
                if (s.Length - i >= 4 && string.CompareOrdinal(s, i, "null", 0, 4) == 0) { i += 4; return null; }
                return Sayi();
            }

            private Dictionary<string, object> Nesne()
            {
                Dictionary<string, object> d = new Dictionary<string, object>();
                i++;
                Bosluk();
                if (s[i] == '}') { i++; return d; }
                while (true)
                {
                    Bosluk();
                    string anahtar = Metin();
                    Bosluk();
                    if (s[i] != ':') throw new FormatException("JSON'da ':' bekleniyordu (konum " + i + ").");
                    i++;
                    d[anahtar] = Deger();
                    Bosluk();
                    if (s[i] == ',') { i++; continue; }
                    if (s[i] == '}') { i++; return d; }
                    throw new FormatException("JSON'da ',' veya '}' bekleniyordu (konum " + i + ").");
                }
            }

            private List<object> Dizi()
            {
                List<object> l = new List<object>();
                i++;
                Bosluk();
                if (s[i] == ']') { i++; return l; }
                while (true)
                {
                    l.Add(Deger());
                    Bosluk();
                    if (s[i] == ',') { i++; continue; }
                    if (s[i] == ']') { i++; return l; }
                    throw new FormatException("JSON'da ',' veya ']' bekleniyordu (konum " + i + ").");
                }
            }

            private string Metin()
            {
                if (s[i] != '"') throw new FormatException("JSON'da metin bekleniyordu (konum " + i + ").");
                i++;
                StringBuilder sb = new StringBuilder();
                while (i < s.Length && s[i] != '"')
                {
                    char c = s[i++];
                    if (c != '\\') { sb.Append(c); continue; }
                    char e = s[i++];
                    switch (e)
                    {
                        case 'n': sb.Append('\n'); break;
                        case 't': sb.Append('\t'); break;
                        case 'r': sb.Append('\r'); break;
                        case 'b': sb.Append('\b'); break;
                        case 'f': sb.Append('\f'); break;
                        case 'u': sb.Append((char)Convert.ToInt32(s.Substring(i, 4), 16)); i += 4; break;
                        default: sb.Append(e); break;
                    }
                }
                i++;
                return sb.ToString();
            }

            private object Sayi()
            {
                int bas = i;
                while (i < s.Length && "+-0123456789.eE".IndexOf(s[i]) >= 0) i++;
                string metin = s.Substring(bas, i - bas);
                decimal d;
                if (decimal.TryParse(metin, NumberStyles.Float, CultureInfo.InvariantCulture, out d))
                    return d;
                throw new FormatException("JSON'da geçersiz değer: \"" + metin + "\" (konum " + bas + ").");
            }
        }
    }

    /// <summary>
    /// SQL Server sorguları. Her sorgunun sonucu bir tablodur; sorgunun adı tablonun türünü belirler
    /// (Araclar, Tarifeler, FazlaMesai...). Sorgularda @Donem, @Yil, @Baslangic, @Bitis parametreleri kullanılabilir.
    /// </summary>
    public class SqlTabloKaynagi : ITabloKaynagi
    {
        private readonly string baglanti;
        private readonly IList<SqlSorgusu> sorgular;
        private readonly HakedisAyarlari donem;

        public SqlTabloKaynagi(string baglantiCumlesi, IList<SqlSorgusu> sorgular, HakedisAyarlari donem)
        {
            baglanti = baglantiCumlesi;
            this.sorgular = sorgular;
            this.donem = donem ?? new HakedisAyarlari();
        }

        public string Ad
        {
            get
            {
                try { return "SQL: " + BaglantiYoneticisi.SunucuBilgisi(baglanti); }
                catch { return "SQL"; }
            }
        }

        public DataSet TablolariOku(CancellationToken iptal)
        {
            DataSet ds = new DataSet();
            DateTime baslangic = new DateTime(donem.Yil, Math.Max(1, Math.Min(12, donem.Donem)), 1);
            DateTime bitis = baslangic.AddMonths(1).AddDays(-1);

            using (SqlConnection conn = new SqlConnection(baglanti))
            {
                conn.Open();
                foreach (SqlSorgusu sorgu in sorgular)
                {
                    iptal.ThrowIfCancellationRequested();
                    using (SqlCommand cmd = new SqlCommand(sorgu.Metin, conn))
                    {
                        cmd.CommandTimeout = 300;
                        ParametreEkle(cmd, "@Donem", donem.Donem);
                        ParametreEkle(cmd, "@Ay", donem.Donem);
                        ParametreEkle(cmd, "@Yil", donem.Yil);
                        ParametreEkle(cmd, "@Baslangic", baslangic);
                        ParametreEkle(cmd, "@Bitis", bitis);

                        DataTable t = new DataTable(ExcelTabloKaynagi.BenzersizAd(ds, sorgu.Ad));
                        using (iptal.Register(() => { try { cmd.Cancel(); } catch { } }))
                        using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                        {
                            try
                            {
                                da.Fill(t);
                            }
                            catch (SqlException ex)
                            {
                                if (iptal.IsCancellationRequested)
                                    throw new OperationCanceledException(iptal);
                                throw new InvalidOperationException("\"" + sorgu.Ad + "\" sorgusu çalışmadı: " + ex.Message, ex);
                            }
                        }
                        ds.Tables.Add(t);
                    }
                }
            }
            return ds;
        }

        private static void ParametreEkle(SqlCommand cmd, string ad, object deger)
        {
            if (cmd.CommandText.IndexOf(ad, StringComparison.OrdinalIgnoreCase) >= 0)
                cmd.Parameters.AddWithValue(ad, deger);
        }
    }

    public class SqlSorgusu
    {
        public string Ad { get; set; }
        public string Metin { get; set; }
    }

    /// <summary>
    /// Sorgu dosyası biçimi (SQL\HakedisSorgulari.sql):
    ///   -- [Araclar]
    ///   SELECT PLAKA AS Plaka, KOLTUK AS [Araç Sınıfı] ... FROM ...
    ///   -- [FazlaMesai]
    ///   SELECT ...
    /// Yalnızca yorumdan oluşan bölümler atlanır.
    /// </summary>
    public static class SqlSorguDosyasi
    {
        public const string VarsayilanYol = @"SQL\HakedisSorgulari.sql";

        public static List<SqlSorgusu> Oku(string yol)
        {
            return Ayristir(File.ReadAllText(yol, Encoding.UTF8));
        }

        public static List<SqlSorgusu> Ayristir(string metin)
        {
            List<SqlSorgusu> sonuc = new List<SqlSorgusu>();
            string ad = null;
            StringBuilder sb = new StringBuilder();

            Action bitir = () =>
            {
                if (ad == null)
                    return;
                string sql = sb.ToString().Trim();
                bool gercek = sql.Split('\n').Any(l => l.Trim().Length > 0 && !l.Trim().StartsWith("--"));
                if (gercek)
                    sonuc.Add(new SqlSorgusu { Ad = ad, Metin = sql });
            };

            foreach (string hamSatir in metin.Replace("\r\n", "\n").Split('\n'))
            {
                string satir = hamSatir.Trim();
                if (satir.StartsWith("--") && satir.Contains("[") && satir.EndsWith("]"))
                {
                    string aday = satir.Substring(satir.IndexOf('[') + 1);
                    aday = aday.Substring(0, aday.Length - 1).Trim();
                    if (aday.Length > 0 && aday.All(char.IsLetterOrDigit))
                    {
                        bitir();
                        ad = aday;
                        sb.Clear();
                        continue;
                    }
                }
                if (ad != null)
                    sb.AppendLine(hamSatir);
            }
            bitir();
            return sonuc;
        }
    }

    /// <summary>Klasördeki desteklenen tüm dosyaları tek kaynak olarak okur (örn. her tablo ayrı CSV).</summary>
    public class KlasorTabloKaynagi : ITabloKaynagi
    {
        private readonly string klasor;
        private readonly SutunEslestirmeAyarlari eslestirme;

        public KlasorTabloKaynagi(string klasor, SutunEslestirmeAyarlari eslestirme = null)
        {
            this.klasor = klasor;
            this.eslestirme = eslestirme;
        }

        public string Ad { get { return Path.GetFileName(klasor.TrimEnd('\\', '/')) + " klasörü"; } }

        public DataSet TablolariOku(CancellationToken iptal)
        {
            DataSet ds = new DataSet();
            foreach (string dosya in Directory.GetFiles(klasor).OrderBy(f => f))
            {
                iptal.ThrowIfCancellationRequested();
                if (Path.GetFileName(dosya).StartsWith("~$"))
                    continue;
                ITabloKaynagi k = VeriKaynagiFabrikasi.TabloKaynagi(dosya, eslestirme);
                if (k == null)
                    continue;
                foreach (DataTable t in k.TablolariOku(iptal).Tables)
                {
                    DataTable kopya = t.Copy();
                    kopya.TableName = ExcelTabloKaynagi.BenzersizAd(ds, t.TableName);
                    ds.Tables.Add(kopya);
                }
            }
            return ds;
        }
    }

    public static class VeriKaynagiFabrikasi
    {
        public const string DosyaFiltresi =
            "Tüm desteklenen dosyalar|*.xlsx;*.xlsm;*.csv;*.txt;*.tsv;*.xml;*.json|Excel|*.xlsx;*.xlsm|CSV / metin|*.csv;*.txt;*.tsv|XML|*.xml|JSON|*.json";

        /// <summary>Dosya uzantısına göre ham tablo kaynağı. Desteklenmeyen uzantıda null.</summary>
        public static ITabloKaynagi TabloKaynagi(string yol, SutunEslestirmeAyarlari eslestirme)
        {
            switch (Path.GetExtension(yol).ToLowerInvariant())
            {
                case ".xlsx":
                case ".xlsm":
                    return new ExcelTabloKaynagi(yol, eslestirme);
                case ".csv":
                case ".txt":
                case ".tsv":
                    return new CsvTabloKaynagi(yol);
                case ".xml":
                    return new XmlTabloKaynagi(yol);
                case ".json":
                    return new JsonTabloKaynagi(yol);
                default:
                    return null;
            }
        }

        /// <summary>
        /// Dosya veya klasörden hakediş kaynağı oluşturur. HAKEDIS Excel düzenindeki dosyalar (AYARLAR + BAŞLIKLAR)
        /// özel okuyucuyla, diğerleri tablo eşleştirmesiyle okunur.
        /// </summary>
        public static IHakedisVeriKaynagi Olustur(string yol, SutunEslestirmeAyarlari eslestirme)
        {
            if (Directory.Exists(yol))
                return new TabloluHakedisKaynagi(new KlasorTabloKaynagi(yol, eslestirme), eslestirme);

            if (!File.Exists(yol))
                throw new FileNotFoundException("Dosya bulunamadı: " + yol);

            string uzanti = Path.GetExtension(yol).ToLowerInvariant();
            if ((uzanti == ".xlsx" || uzanti == ".xlsm") && ExcelYardimcisi.HakedisExceliMi(yol))
                return new HakedisExcelKaynagi(yol);

            ITabloKaynagi tablo = TabloKaynagi(yol, eslestirme);
            if (tablo == null)
                throw new NotSupportedException("Bu dosya türü desteklenmiyor: " + uzanti + ". Desteklenenler: xlsx, xlsm, csv, txt, tsv, xml, json.");
            return new TabloluHakedisKaynagi(tablo, eslestirme);
        }
    }
}
