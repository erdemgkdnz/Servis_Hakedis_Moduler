using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data.SqlClient;
using System.IO;
using System.Xml.Linq;

namespace Servis_Hakedis_Uygulamasi
{
    /// <summary>
    /// SQL Server bağlantı ayarının tek merkezi.
    ///
    /// Okuma sırası:
    ///   1. Kullanıcının "Bağlantı Ayarları" ekranından kaydettiği ayar (%AppData%\ServisHakedis\baglanti.xml)
    ///   2. App.config içindeki "ServisDb" bağlantısı
    ///
    /// Güvenlik: Şifre hiçbir dosyaya yazılmaz. SQL kullanıcı adı/şifre ile bağlanılıyorsa şifre yalnızca
    /// uygulama açık kaldığı sürece bellekte tutulur. Mümkünse Windows kimlik doğrulaması (Integrated Security) kullanın.
    /// </summary>
    public static class BaglantiYoneticisi
    {
        public const string BaglantiAdi = "ServisDb";

        private static string oturumSifresi;

        public static string AyarKlasoru
        {
            get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "ServisHakedis"); }
        }

        public static string AyarDosyasi
        {
            get { return Path.Combine(AyarKlasoru, "baglanti.xml"); }
        }

        /// <summary>Kullanılacak bağlantı cümlesi (şifre gerekiyorsa oturum şifresi eklenmiş). Yoksa boş metin.</summary>
        public static string BaglantiCumlesi()
        {
            string cumle = KayitliBaglanti();
            if (string.IsNullOrWhiteSpace(cumle))
                cumle = AppConfigBaglantisi();
            if (string.IsNullOrWhiteSpace(cumle))
                return "";

            try
            {
                SqlConnectionStringBuilder b = new SqlConnectionStringBuilder(cumle);
                if (!b.IntegratedSecurity && string.IsNullOrEmpty(b.Password) && !string.IsNullOrEmpty(oturumSifresi))
                    b.Password = oturumSifresi;
                return b.ConnectionString;
            }
            catch (Exception)
            {
                return cumle;
            }
        }

        public static string AppConfigBaglantisi()
        {
            try
            {
                ConnectionStringSettings ayar = ConfigurationManager.ConnectionStrings[BaglantiAdi];
                return ayar == null || ayar.ConnectionString == null ? "" : ayar.ConnectionString.Trim();
            }
            catch (Exception)
            {
                return "";
            }
        }

        public static string KayitliBaglanti()
        {
            string deger = AyarOku("BaglantiCumlesi");
            return deger ?? "";
        }

        /// <summary>SQL sorgu dosyasının yolu (Bağlantı Ayarları'nda seçilir). Kayıt yoksa uygulama klasöründeki varsayılan.</summary>
        public static string SorguDosyasi(string uygulamaKlasoru)
        {
            string kayitli = AyarOku("SorguDosyasi");
            if (!string.IsNullOrWhiteSpace(kayitli))
                return kayitli;
            return Path.Combine(uygulamaKlasoru ?? "", SqlSorguDosyasi.VarsayilanYol);
        }

        /// <summary>Bağlantıyı kaydeder. Şifre dosyaya yazılmaz, yalnızca bu oturum için bellekte tutulur.</summary>
        public static void Kaydet(string baglantiCumlesi, string sorguDosyasi)
        {
            SqlConnectionStringBuilder b = new SqlConnectionStringBuilder(baglantiCumlesi);
            if (!b.IntegratedSecurity && !string.IsNullOrEmpty(b.Password))
            {
                oturumSifresi = b.Password;
                b.Remove("Password");
            }

            Directory.CreateDirectory(AyarKlasoru);
            XDocument doc = new XDocument(
                new XComment(" Servis Hakediş bağlantı ayarı. Şifre bu dosyaya yazılmaz. "),
                new XElement("Baglanti",
                    new XElement("BaglantiCumlesi", b.ConnectionString),
                    new XElement("SorguDosyasi", sorguDosyasi ?? "")));
            doc.Save(AyarDosyasi);
        }

        public static void KayitliAyariSil()
        {
            if (File.Exists(AyarDosyasi))
                File.Delete(AyarDosyasi);
            oturumSifresi = null;
        }

        public static void OturumSifresiAyarla(string sifre)
        {
            oturumSifresi = sifre;
        }

        private static string AyarOku(string ad)
        {
            try
            {
                if (!File.Exists(AyarDosyasi))
                    return null;
                XElement e = XDocument.Load(AyarDosyasi).Root.Element(ad);
                return e == null ? null : e.Value.Trim();
            }
            catch (Exception)
            {
                return null;
            }
        }

        // ------------------------------------------------------------------ kontrol ve test

        public enum Durum
        {
            Tamam,
            Ayarlanmamis,
            SifreGerekli,
            Hatali
        }

        /// <summary>Bağlanmayı denemeden önce ayarın dolu ve geçerli olup olmadığını söyler.</summary>
        public static Durum OnKontrol(string cumle)
        {
            if (string.IsNullOrWhiteSpace(cumle) || cumle.Contains("SUNUCU_ADI") || cumle.Contains("VERITABANI_ADI"))
                return Durum.Ayarlanmamis;
            try
            {
                SqlConnectionStringBuilder b = new SqlConnectionStringBuilder(cumle);
                if (string.IsNullOrWhiteSpace(b.DataSource))
                    return Durum.Ayarlanmamis;
                if (!b.IntegratedSecurity && !string.IsNullOrEmpty(b.UserID) && string.IsNullOrEmpty(b.Password))
                    return Durum.SifreGerekli;
                return Durum.Tamam;
            }
            catch (Exception)
            {
                return Durum.Hatali;
            }
        }

        /// <summary>Bağlantı başarılıysa null, değilse okunabilir hata mesajı döner.</summary>
        public static string Test(string cumle, int enFazlaSaniye = 10)
        {
            try
            {
                SqlConnectionStringBuilder b = new SqlConnectionStringBuilder(cumle);
                if (string.IsNullOrWhiteSpace(b.DataSource))
                    return "Sunucu adı boş.";
                b.ConnectTimeout = Math.Max(1, Math.Min(b.ConnectTimeout, enFazlaSaniye));
                using (SqlConnection conn = new SqlConnection(b.ConnectionString))
                    conn.Open();
                return null;
            }
            catch (Exception ex)
            {
                return AnlasilirHata(ex);
            }
        }

        /// <summary>Sunucudaki veritabanlarının adları (bağlantı ekranındaki açılır liste için).</summary>
        public static List<string> Veritabanlari(string cumle)
        {
            List<string> sonuc = new List<string>();
            SqlConnectionStringBuilder b = new SqlConnectionStringBuilder(cumle);
            b.InitialCatalog = "master";
            b.ConnectTimeout = Math.Min(b.ConnectTimeout, 10);
            using (SqlConnection conn = new SqlConnection(b.ConnectionString))
            using (SqlCommand cmd = new SqlCommand("SELECT name FROM sys.databases WHERE HAS_DBACCESS(name) = 1 ORDER BY name", conn))
            {
                conn.Open();
                using (SqlDataReader r = cmd.ExecuteReader())
                    while (r.Read())
                        sonuc.Add(r.GetString(0));
            }
            return sonuc;
        }

        public static string AnlasilirHata(Exception ex)
        {
            SqlException sql = ex as SqlException;
            if (sql != null)
            {
                switch (sql.Number)
                {
                    case 18456: return "Kullanıcı adı veya şifre hatalı (ya da bu kullanıcının veritabanına erişim izni yok).";
                    case 4060: return "Veritabanı bulunamadı veya erişim izniniz yok: " + sql.Message;
                    case 53:
                    case -1:
                    case 2: return "Sunucuya ulaşılamadı. Sunucu adını, ağ / VPN bağlantısını ve SQL Server'ın uzaktan bağlantıya açık olduğunu kontrol edin.";
                    case -2: return "Bağlantı zaman aşımına uğradı. Sunucu adını ve ağ bağlantısını kontrol edin.";
                }
                return sql.Message;
            }
            return ex.Message;
        }

        public static string SunucuBilgisi(string cumle)
        {
            try
            {
                SqlConnectionStringBuilder b = new SqlConnectionStringBuilder(cumle);
                return b.DataSource + " / " + b.InitialCatalog;
            }
            catch (Exception)
            {
                return "(bağlantı ayarı okunamadı)";
            }
        }
    }
}
