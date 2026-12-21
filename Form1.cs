using System;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Windows.Forms;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using ClosedXML.Excel;
using System.IO;

namespace Servis_Hakedis_Uygulamasi
{
    public partial class Form1 : Form
    {
        // Bağlantı bilgisi koda yazılmaz; BaglantiYoneticisi "Bağlantı Ayarları" ekranından veya App.config'ten okur
        string connectionString = "";
        Dictionary<string, ServisFiyatModel> servisFiyatlari = new Dictionary<string, ServisFiyatModel>(StringComparer.OrdinalIgnoreCase);
        private bool isRunning = false;
        private CancellationTokenSource iptalKaynagi;

        // Varsayılan Boş Sefer anahtarı (aktif profildeki GpsAyarlari üzerinden değiştirilebilir)
        private const string VarsayilanBosSeferAnahtari = "Boş Sefer, -";
        private const string LogoDosyaAdi = "TUSAS_logo.png";
        private const string FiyatListesiDosyaAdi = "FiyatListesi.xlsx";

        // Tablonun altında ve Excel'in toplam satırında toplanan sütunlar
        private static readonly string[] toplamSutunlari = { "Toplam Tutar", "Boş Sefer Tutarı", "Toplam 1 Tek", "Toplam Boş Sefer", "Toplam 1 Tek (GPS Hatalı)" };
        // TL olarak biçimlendirilen sütunlar
        private static readonly string[] paraSutunlari = { "Birim Fiyat", "Boş Sefer Tutarı", "Toplam Tutar" };

        private static readonly Color FiyatYokRengi = Color.FromArgb(255, 199, 206);

        // Son hesaplanan raporun bilgileri (Excel başlığında kullanılır)
        private DateTime raporBaslangic;
        private DateTime raporBitis;
        private string raporPlaka = "";
        private bool raporOzet;

        public Form1()
        {
            InitializeComponent();

            panel1.Visible = true;
            panel2.Visible = false;
            panel1.Dock = DockStyle.Fill;
            panel2.Dock = DockStyle.Fill;

            dataGridView1.DataBindingComplete += dataGridView1_DataBindingComplete;

            LoadLogo();
            if (VeritabaniBaglantisiniHazirla())
                LoadPlakas();
            LoadFiyatlarExcel();
            this.WindowState = FormWindowState.Maximized;
        }

        public class ServisFiyatModel
        {
            public decimal MinibusFiyat { get; set; }
            public decimal MidibusFiyat { get; set; }
            public decimal OtobusFiyat { get; set; }
        }

        // Fiyatı bulunamayan satırların sayısı ve nedenleri
        private class FiyatlandirmaRaporu
        {
            public int SatirSayisi { get; private set; }
            public Dictionary<string, int> Nedenler { get; } = new Dictionary<string, int>();

            public void Ekle(string neden)
            {
                SatirSayisi++;
                int adet;
                Nedenler.TryGetValue(neden, out adet);
                Nedenler[neden] = adet + 1;
            }
        }

        // Logo dosyası exe'nin yanında olmalı (Visual Studio'da: Copy to Output Directory = Copy if newer)
        private static string LogoYolu()
        {
            string logoPath = Path.Combine(Application.StartupPath, LogoDosyaAdi);
            return File.Exists(logoPath) ? logoPath : null;
        }

        private void LoadLogo()
        {
            try
            {
                string logoPath = LogoYolu();
                if (logoPath == null)
                {
                    pictureBoxLogo.Visible = false;
                    return;
                }

                // Image.FromFile dosyayı kilitlediği için önce belleğe okunuyor
                pictureBoxLogo.Image = Image.FromStream(new MemoryStream(File.ReadAllBytes(logoPath)));
            }
            catch (Exception)
            {
                pictureBoxLogo.Visible = false;
            }
        }

        // Açılışta bağlantı ayarını okur ve veritabanına bağlanmayı dener.
        // Ayar yoksa veya bağlanamazsa "Bağlantı Ayarları" ekranı açılabilir; vazgeçilirse hesaplama kapatılır.
        // Ayarın okunduğu yerler: Bağlantı Ayarları ekranında kaydedilen ayar, yoksa App.config "ServisDb".
        private bool VeritabaniBaglantisiniHazirla()
        {
            while (true)
            {
                connectionString = BaglantiYoneticisi.BaglantiCumlesi();
                BaglantiYoneticisi.Durum durum = BaglantiYoneticisi.OnKontrol(connectionString);

                string sorun = null;
                if (durum == BaglantiYoneticisi.Durum.Ayarlanmamis)
                    sorun = "Veritabanı bağlantı ayarı yapılmamış.";
                else if (durum == BaglantiYoneticisi.Durum.Hatali)
                    sorun = "Bağlantı ayarı okunamadı (biçim hatalı).";
                else if (durum == BaglantiYoneticisi.Durum.SifreGerekli)
                    sorun = "SQL kullanıcısının şifresi girilmemiş (güvenlik için şifre dosyaya kaydedilmez).";
                else
                {
                    string hata = BaglantiYoneticisi.Test(connectionString);
                    if (hata == null)
                        return true;
                    sorun = "Veritabanına bağlanılamadı.\n\nSunucu / Veritabanı: " + BaglantiYoneticisi.SunucuBilgisi(connectionString) + "\nHata: " + hata;
                }

                DialogResult secim = MessageBox.Show(sorun + "\n\n"
                    + "Evet: Bağlantı ayarlarını aç\nHayır: Tekrar dene\nİptal: Veritabanı olmadan devam et",
                    "Veritabanı Bağlantısı", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Warning);

                if (secim == DialogResult.Yes)
                {
                    using (BaglantiAyarlariForm f = new BaglantiAyarlariForm())
                        f.ShowDialog(this);
                }
                else if (secim == DialogResult.Cancel)
                {
                    BaglantiYok();
                    return false;
                }
            }
        }

        private void BaglantiYok()
        {
            button1.Enabled = false;
            if (!this.Text.Contains("Veritabanı bağlantısı yok"))
                this.Text += "  —  Veritabanı bağlantısı yok";
        }

        // "Bağlantı Ayarları" düğmesi: ayar değişince plakalar yeniden yüklenir
        private void btnBaglantiAyarlari_Click(object sender, EventArgs e)
        {
            using (BaglantiAyarlariForm f = new BaglantiAyarlariForm())
            {
                if (f.ShowDialog(this) != DialogResult.OK)
                    return;
            }

            connectionString = BaglantiYoneticisi.BaglantiCumlesi();
            if (BaglantiYoneticisi.OnKontrol(connectionString) == BaglantiYoneticisi.Durum.Tamam && BaglantiYoneticisi.Test(connectionString) == null)
            {
                button1.Enabled = true;
                this.Text = this.Text.Replace("  —  Veritabanı bağlantısı yok", "");
                LoadPlakas();
            }
        }

        // "Hakediş (Excel Mantığı)" düğmesi: HAKEDIS Excel'inin hesap mantığıyla çalışan ekran
        private void btnHakedisEkrani_Click(object sender, EventArgs e)
        {
            HakedisForm f = new HakedisForm();
            f.Show(this);
        }

        // "Parametre, Tarife ve Fiyat Yönetimi" düğmesi: tüm statik verileri uygulama içinden değiştirir
        private void btnParametreYonetimi_Click(object sender, EventArgs e)
        {
            using (ParametreYonetimForm f = new ParametreYonetimForm(4))
            {
                if (f.ShowDialog(this) != DialogResult.OK)
                    return;
            }

            LoadFiyatlarExcel();
            if (button1.Enabled && !string.IsNullOrWhiteSpace(connectionString))
                LoadPlakas();
        }

        private GpsEkraniAyarlari GpsAyarlari()
        {
            return ParametreDeposu.AktifProfil.GpsAyarlari ?? GpsEkraniAyarlari.Varsayilan();
        }

        private void LoadPlakas()
        {
            try
            {
                string sorgu = GpsAyarlari().PlakaSorgusu;
                if (string.IsNullOrWhiteSpace(sorgu))
                    sorgu = "SELECT DISTINCT PLATE FROM MOBILEUNIT WHERE PLATE IS NOT NULL ORDER BY PLATE";

                using (SqlConnection conn = new SqlConnection(connectionString))
                using (SqlCommand cmd = new SqlCommand(sorgu, conn))
                {
                    conn.Open();

                    using (SqlDataReader dr = cmd.ExecuteReader())
                    {
                        comboBox1.Items.Clear();
                        comboBox1.Items.Add("TÜM PLAKALAR");

                        while (dr.Read())
                        {
                            if (dr.FieldCount > 0 && dr[0] != DBNull.Value)
                                comboBox1.Items.Add(dr[0].ToString());
                        }
                    }
                    comboBox1.SelectedIndex = 0;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Plaka listesi yüklenirken hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private string FiyatListesiYolunuBul()
        {
            GpsEkraniAyarlari ayar = GpsAyarlari();
            List<string> adaylar = new List<string>();
            if (!string.IsNullOrWhiteSpace(ayar.FiyatListesiYolu))
                adaylar.Add(ayar.FiyatListesiYolu);
            adaylar.Add(Path.Combine(Application.StartupPath, FiyatListesiDosyaAdi));

            foreach (string aday in adaylar)
            {
                if (File.Exists(aday))
                    return aday;
            }

            // Bulunamazsa kullanıcıya sorulur (ya da Parametre Yönetimi ekranından elle girilebilir)
            DialogResult secim = MessageBox.Show("Fiyat listesi (" + FiyatListesiDosyaAdi + ") uygulama klasöründe bulunamadı.\n"
                + "Şimdi bir Excel fiyat listesi seçmek ister misiniz? (Hayır derseniz \"Parametre, Tarife ve Fiyat Yönetimi\" ekranından da fiyat girebilirsiniz.)",
                "Fiyat Listesi", MessageBoxButtons.YesNo, MessageBoxIcon.Information);
            if (secim != DialogResult.Yes)
                return null;

            using (OpenFileDialog ofd = new OpenFileDialog())
            {
                ofd.Title = "Fiyat Listesini Seçin";
                ofd.Filter = "Excel Dosyası (*.xlsx)|*.xlsx";
                ofd.FileName = FiyatListesiDosyaAdi;

                if (ofd.ShowDialog() != DialogResult.OK)
                    return null;

                ayar.FiyatListesiYolu = ofd.FileName;
                return ofd.FileName;
            }
        }

        private void LoadFiyatlarExcel()
        {
            try
            {
                GpsEkraniAyarlari ayar = GpsAyarlari();
                List<GpsFiyatSatiri> satirlar = ayar.FiyatSatirlari;

                // Profilde kayıtlı fiyat satırı yoksa Excel dosyasından oku
                if (satirlar == null || satirlar.Count == 0)
                {
                    string filePath = FiyatListesiYolunuBul();
                    if (filePath == null)
                        return;

                    satirlar = ParametreDeposu.FiyatListesiExcelOku(filePath);
                    ayar.FiyatSatirlari = satirlar;
                }

                servisFiyatlari.Clear();
                foreach (GpsFiyatSatiri s in satirlar)
                {
                    if (string.IsNullOrWhiteSpace(s.ServisTipi))
                        continue;
                    servisFiyatlari[s.Anahtar()] = new ServisFiyatModel
                    {
                        MinibusFiyat = s.MinibusFiyat,
                        MidibusFiyat = s.MidibusFiyat,
                        OtobusFiyat = s.OtobusFiyat
                    };
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Fiyat listesi yüklenirken hata oluştu: " + ex.Message);
            }
        }

        private async void button1_Click(object sender, EventArgs e)
        {
            if (isRunning)
                return;

            if (string.IsNullOrWhiteSpace(comboBox1.Text))
            {
                MessageBox.Show("Lütfen bir plaka seçiniz.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            DateTime baslangicTarihi = dateTimePicker1.Value.Date;
            DateTime bitisTarihi = dateTimePicker2.Value.Date;

            if (baslangicTarihi > bitisTarihi)
            {
                MessageBox.Show("Başlangıç tarihi bitiş tarihinden büyük olamaz!", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            bool isSummary = checkBox1.Checked;
            string plaka = comboBox1.Text;

            iptalKaynagi = new CancellationTokenSource();
            CancellationToken token = iptalKaynagi.Token;
            IslemBasladi();

            try
            {
                FiyatlandirmaRaporu fiyatRaporu = null;

                // Uzun süren sorgu ve hesaplama arka planda çalışır, böylece ekran donmaz ve İptal butonuna basılabilir
                DataTable dt = await Task.Run(() =>
                {
                    DataTable sonuc = GetServisData(baslangicTarihi, bitisTarihi, plaka, isSummary, token);

                    if (sonuc != null && sonuc.Rows.Count > 0)
                    {
                        if (isSummary)
                            CalculateOzetBosSefer(sonuc, token);
                        else
                            fiyatRaporu = CalculateHakedis(sonuc, token);
                    }

                    return sonuc;
                }, token);

                // İşlem bittiği anda İptal'e basıldıysa sonuç gösterilmez
                token.ThrowIfCancellationRequested();

                if (dt == null || dt.Rows.Count == 0)
                {
                    MessageBox.Show("Seçilen kriterlere uygun veri bulunamadı.", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                raporBaslangic = baslangicTarihi;
                raporBitis = bitisTarihi;
                raporPlaka = plaka;
                raporOzet = isSummary;

                dataGridView1.DataSource = null;
                dataGridView1.DataSource = dt;
                ToplamlariGoster(dt);

                panel1.Visible = false;
                panel2.Visible = true;

                if (fiyatRaporu != null && fiyatRaporu.SatirSayisi > 0)
                    FiyatUyarisiGoster(fiyatRaporu);
            }
            catch (Exception) when (token.IsCancellationRequested)
            {
                // İptal edilen SQL sorgusu SqlException, iptal edilen görev OperationCanceledException fırlatır
                MessageBox.Show("İşlem iptal edildi.", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                IslemBitti();
                iptalKaynagi.Dispose();
                iptalKaynagi = null;
            }
        }

        private void IslemBasladi()
        {
            isRunning = true;
            button1.Enabled = false;
            btnIptal.Enabled = true;
            UseWaitCursor = true;
        }

        private void IslemBitti()
        {
            isRunning = false;
            button1.Enabled = true;
            btnIptal.Enabled = false;
            UseWaitCursor = false;
        }

        private void btnIptal_Click(object sender, EventArgs e)
        {
            if (iptalKaynagi != null && !iptalKaynagi.IsCancellationRequested)
            {
                btnIptal.Enabled = false;
                iptalKaynagi.Cancel();
            }
        }

        private FiyatlandirmaRaporu CalculateHakedis(DataTable dt, CancellationToken token)
        {
            FiyatlandirmaRaporu rapor = new FiyatlandirmaRaporu();

            if (!dt.Columns.Contains("Birim Fiyat"))
                dt.Columns.Add("Birim Fiyat", typeof(decimal));

            if (!dt.Columns.Contains("Boş Sefer Tutarı"))
                dt.Columns.Add("Boş Sefer Tutarı", typeof(decimal));

            if (!dt.Columns.Contains("Toplam Tutar"))
                dt.Columns.Add("Toplam Tutar", typeof(decimal));

            GpsEkraniAyarlari gpsAyar = GpsAyarlari();
            string bosAnahtar = string.IsNullOrWhiteSpace(gpsAyar.BosSeferAnahtari) ? VarsayilanBosSeferAnahtari : gpsAyar.BosSeferAnahtari;
            string tekMetin = string.IsNullOrWhiteSpace(gpsAyar.TekSeferDurumMetni) ? "1 Tek" : gpsAyar.TekSeferDurumMetni;
            string bosMetin = string.IsNullOrWhiteSpace(gpsAyar.BosSeferDurumMetni) ? "Boş Sefer" : gpsAyar.BosSeferDurumMetni;

            ServisFiyatModel bosSeferModel;
            servisFiyatlari.TryGetValue(bosAnahtar, out bosSeferModel);

            foreach (DataRow row in dt.Rows)
            {
                token.ThrowIfCancellationRequested();

                decimal birimFiyat = 0;

                string vardiyaKodu = dt.Columns.Contains("VardiyaGrubu") ? (row["VardiyaGrubu"]?.ToString()?.Trim() ?? "") : "";
                string kapasite = dt.Columns.Contains("Servis Kapasitesi") ? (row["Servis Kapasitesi"]?.ToString() ?? "") : "";

                string excelAnahtari = ConvertVardiyaKoduToExcelKey(vardiyaKodu);

                // Fiyat bulunamazsa nedeni kaydedilir; kullanıcıya hesap sonunda gösterilir
                if (servisFiyatlari.Count == 0)
                {
                    rapor.Ekle("Fiyat listesi yüklenemedi");
                }
                else if (string.IsNullOrEmpty(excelAnahtari))
                {
                    rapor.Ekle("Vardiya kodu boş");
                }
                else if (!servisFiyatlari.ContainsKey(excelAnahtari))
                {
                    rapor.Ekle($"Vardiya kodu fiyat listesinde yok: \"{vardiyaKodu}\" ({excelAnahtari})");
                }
                else
                {
                    birimFiyat = FiyatSec(servisFiyatlari[excelAnahtari], kapasite);

                    if (birimFiyat == 0m)
                    {
                        rapor.Ekle(string.IsNullOrWhiteSpace(kapasite)
                            ? "Servis kapasitesi boş"
                            : $"Servis kapasitesi tanınmadı: \"{kapasite.Trim()}\"");
                    }
                }

                row["Birim Fiyat"] = birimFiyat;

                decimal hakedisTutari = 0m;
                decimal bosSeferTutari = 0m;

                if (dt.Columns.Contains("Giriş Hakediş Durumu") && dt.Columns.Contains("Çıkış Hakediş Durumu"))
                {
                    string giris = row["Giriş Hakediş Durumu"]?.ToString() ?? "";
                    string cikis = row["Çıkış Hakediş Durumu"]?.ToString() ?? "";

                    decimal valGiris = giris.IndexOf(tekMetin, StringComparison.OrdinalIgnoreCase) >= 0 ? 1m : 0m;
                    decimal valCikis = cikis.IndexOf(tekMetin, StringComparison.OrdinalIgnoreCase) >= 0 ? 1m : 0m;

                    decimal adet = (valGiris + valCikis) / 2m;
                    hakedisTutari = adet * birimFiyat;

                    // Özet sorgusundaki kuralla aynı: giriş veya çıkış "Boş Sefer" ise 1 boş sefer sayılır
                    if ((IsBosSefer(giris, bosMetin) || IsBosSefer(cikis, bosMetin)) && bosSeferModel != null)
                    {
                        bosSeferTutari = FiyatSec(bosSeferModel, kapasite);
                    }
                }

                row["Boş Sefer Tutarı"] = bosSeferTutari;
                row["Toplam Tutar"] = hakedisTutari + bosSeferTutari;
            }

            return rapor;
        }

        private void CalculateOzetBosSefer(DataTable dt, CancellationToken token)
        {
            if (!dt.Columns.Contains("Toplam Boş Sefer"))
                return;

            string bosAnahtar = string.IsNullOrWhiteSpace(GpsAyarlari().BosSeferAnahtari) ? VarsayilanBosSeferAnahtari : GpsAyarlari().BosSeferAnahtari;
            ServisFiyatModel bosSeferModel;
            if (!servisFiyatlari.TryGetValue(bosAnahtar, out bosSeferModel))
                return;

            // Özet sorgusunda servis kapasitesi olmadığı için araç tipi bilinmiyor.
            // Boş sefer fiyatı üç araç tipinde aynıysa tutar hesaplanır, farklıysa sütun eklenmez.
            if (bosSeferModel.MinibusFiyat != bosSeferModel.MidibusFiyat || bosSeferModel.MidibusFiyat != bosSeferModel.OtobusFiyat)
                return;

            if (!dt.Columns.Contains("Boş Sefer Tutarı"))
                dt.Columns.Add("Boş Sefer Tutarı", typeof(decimal));

            foreach (DataRow row in dt.Rows)
            {
                token.ThrowIfCancellationRequested();

                decimal adet = row["Toplam Boş Sefer"] == DBNull.Value ? 0m : Convert.ToDecimal(row["Toplam Boş Sefer"]);
                row["Boş Sefer Tutarı"] = adet * bosSeferModel.MinibusFiyat;
            }
        }

        private static decimal FiyatSec(ServisFiyatModel fiyatModel, string kapasite)
        {
            int? sinif = MetinYardimcisi.Sinif(kapasite);
            if (sinif.HasValue)
            {
                if (sinif.Value >= AracSiniflari.Otobus)
                    return fiyatModel.OtobusFiyat;
                if (sinif.Value >= AracSiniflari.Midibus)
                    return fiyatModel.MidibusFiyat;
                if (sinif.Value > 0)
                    return fiyatModel.MinibusFiyat;
            }
            return 0m;
        }

        private static bool IsBosSefer(string durum, string beklenen = "Boş Sefer")
        {
            return string.Equals(durum?.Trim(), beklenen, StringComparison.OrdinalIgnoreCase);
        }

        private static bool FiyatYok(object birimFiyat)
        {
            return birimFiyat == null || birimFiyat == DBNull.Value || Convert.ToDecimal(birimFiyat) == 0m;
        }

        private static decimal SutunToplami(DataTable dt, string sutun)
        {
            decimal toplam = 0m;
            foreach (DataRow row in dt.Rows)
            {
                if (row[sutun] != DBNull.Value)
                    toplam += Convert.ToDecimal(row[sutun]);
            }
            return toplam;
        }

        private void FiyatUyarisiGoster(FiyatlandirmaRaporu rapor)
        {
            const int enFazlaNeden = 10;

            var nedenSatirlari = rapor.Nedenler
                .OrderByDescending(n => n.Value)
                .Take(enFazlaNeden)
                .Select(n => $"• {n.Key}  ({n.Value} satır)");

            string mesaj = $"{rapor.SatirSayisi} satır için fiyat bulunamadı. Bu satırların tutarı 0 ₺ hesaplandı ve tabloda kırmızı ile işaretlendi."
                + "\n\nNedenler:\n" + string.Join("\n", nedenSatirlari);

            if (rapor.Nedenler.Count > enFazlaNeden)
                mesaj += $"\n… ve {rapor.Nedenler.Count - enFazlaNeden} farklı neden daha";

            MessageBox.Show(mesaj, "Fiyatlandırılamayan Satırlar", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        // Fiyatı bulunamayan satırları kırmızı gösterir (sıralama sonrası da tekrar çalışır)
        private void dataGridView1_DataBindingComplete(object sender, DataGridViewBindingCompleteEventArgs e)
        {
            if (!dataGridView1.Columns.Contains("Birim Fiyat"))
                return;

            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                if (row.IsNewRow)
                    continue;

                row.DefaultCellStyle.BackColor = FiyatYok(row.Cells["Birim Fiyat"].Value) ? FiyatYokRengi : Color.Empty;
            }
        }

        private void ToplamlariGoster(DataTable dt)
        {
            List<string> parcalar = new List<string> { $"Satır: {dt.Rows.Count:N0}" };

            foreach (string sutun in toplamSutunlari)
            {
                if (!dt.Columns.Contains(sutun))
                    continue;

                decimal toplam = SutunToplami(dt, sutun);
                string deger = paraSutunlari.Contains(sutun) ? toplam.ToString("N2") + " ₺" : toplam.ToString("N0");
                parcalar.Add($"{sutun}: {deger}");
            }

            lblToplam.Text = "GENEL TOPLAM  —  " + string.Join("     |     ", parcalar);
        }

        private string ConvertVardiyaKoduToExcelKey(string kod)
        {
            return GpsAyarlari().VardiyaAnahtariBul(kod);
        }

        private void btnGeri_Click(object sender, EventArgs e)
        {
            panel2.Visible = false;
            panel1.Visible = true;
        }

        private string GpsBaseSorgusunuAl()
        {
            string profilSorgu = GpsAyarlari().BaseQuery;
            if (!string.IsNullOrWhiteSpace(profilSorgu))
                return profilSorgu;

            string sqlDosya = ParametreDeposu.GpsSqlDosyasiYolu(Application.StartupPath);
            if (File.Exists(sqlDosya))
            {
                string metin = File.ReadAllText(sqlDosya, System.Text.Encoding.UTF8);
                if (!string.IsNullOrWhiteSpace(metin))
                    return metin;
            }

            return @"

                )";
        }

        private DataTable GetServisData(DateTime basTarih, DateTime bitTarih, string plaka, bool isSummary, CancellationToken token)
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                string baseQuery = GpsBaseSorgusunuAl();

                string finalQuery;
                if (isSummary)
                {
                    finalQuery = baseQuery + @"
                    select
                        Plaka,
                        HatNo,
                        VardiyaGrubu,
                        sum(case when [Giriş Hakediş Durumu] = '1 Tek' or [Çıkış Hakediş Durumu] = '1 Tek' then 1 else 0 end) as [Toplam 1 Tek],
                        sum(case when [Giriş Hakediş Durumu] = 'Boş Sefer' or [Çıkış Hakediş Durumu] = 'Boş Sefer' then 1 else 0 end) as [Toplam Boş Sefer],
                        sum(case when [Giriş Hakediş Durumu] = '1 Tek (GPS Hatalı)' or [Çıkış Hakediş Durumu] = '1 Tek (GPS Hatalı)' then 1 else 0 end) as [Toplam 1 Tek (GPS Hatalı)]

                    from BaseData
                    group by Plaka, HatNo, VardiyaGrubu
                    order by Plaka, HatNo, VardiyaGrubu";
                }
                else
                {
                    finalQuery = baseQuery + @" select * from BaseData order by [Tarih], [Plaka]";
                }

                SqlCommand cmd = new SqlCommand(finalQuery, conn);
                cmd.Parameters.AddWithValue("@BasTarih", basTarih);
                cmd.Parameters.AddWithValue("@BitTarih", bitTarih);
                cmd.Parameters.AddWithValue("@Plaka", plaka);

                token.ThrowIfCancellationRequested();

                // İptal butonuna basılınca SQL Server'daki çalışan sorgu da durdurulur
                using (token.Register(() => { try { cmd.Cancel(); } catch { } }))
                {
                    SqlDataAdapter da = new SqlDataAdapter(cmd);
                    DataTable dtResult = new DataTable();
                    da.Fill(dtResult);
                    token.ThrowIfCancellationRequested();
                    return dtResult;
                }
            }
        }

        private void btnExcelKaydet_Click(object sender, EventArgs e)
        {
            DataTable dt = dataGridView1.DataSource as DataTable;
            if (dt == null || dt.Rows.Count == 0)
            {
                MessageBox.Show("Kaydedilecek veri yok.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            using (SaveFileDialog sfd = new SaveFileDialog())
            {
                sfd.Filter = "Excel Dosyası (*.xlsx)|*.xlsx";
                sfd.Title = "Hakedişi Excel Olarak Kaydet";
                sfd.FileName = $"Hakedis_{raporBaslangic:yyyyMMdd}_{raporBitis:yyyyMMdd}.xlsx";

                if (sfd.ShowDialog() != DialogResult.OK)
                    return;

                try
                {
                    HakedisExcelOlustur(dt, sfd.FileName);
                    MessageBox.Show("Hakediş Excel olarak kaydedildi:\n" + sfd.FileName, "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (IOException)
                {
                    MessageBox.Show("Dosya kaydedilemedi. Dosya Excel'de açıksa kapatıp tekrar deneyin.", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Excel kaydedilirken hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void HakedisExcelOlustur(DataTable dt, string dosyaYolu)
        {
            const int tabloBaslikSatiri = 6;
            int sutunSayisi = dt.Columns.Count;
            int toplamSatiri = tabloBaslikSatiri + dt.Rows.Count + 1;

            using (var workbook = new XLWorkbook())
            {
                var ws = workbook.Worksheets.Add("Hakediş");

                // Rapor başlığı
                ws.Cell(1, 1).Value = "SERVİS HAKEDİŞ RAPORU";
                ws.Cell(1, 1).Style.Font.Bold = true;
                ws.Cell(1, 1).Style.Font.FontSize = 16;
                ws.Cell(2, 1).Value = $"Dönem: {raporBaslangic:dd.MM.yyyy} - {raporBitis:dd.MM.yyyy}";
                ws.Cell(3, 1).Value = $"Plaka: {raporPlaka}     Rapor Türü: {(raporOzet ? "Plaka Bazlı Özet" : "Detay")}";
                ws.Cell(4, 1).Value = $"Oluşturulma: {DateTime.Now:dd.MM.yyyy HH:mm}";
                ws.Range(2, 1, 4, 1).Style.Font.FontColor = XLColor.DimGray;

                // Veri tablosu: filtre butonlu başlık, renkli satırlar ve en altta toplam satırı
                var tablo = ws.Cell(tabloBaslikSatiri, 1).InsertTable(dt, "HakedisTablosu", true);
                tablo.Theme = XLTableTheme.TableStyleMedium2;
                tablo.ShowTotalsRow = true;

                foreach (string sutun in toplamSutunlari)
                {
                    if (dt.Columns.Contains(sutun))
                        tablo.Field(sutun).TotalsRowFunction = XLTotalsRowFunction.Sum;
                }

                if (!toplamSutunlari.Contains(dt.Columns[0].ColumnName))
                    tablo.Field(0).TotalsRowLabel = "GENEL TOPLAM";

                // Sütun biçimleri
                for (int i = 0; i < sutunSayisi; i++)
                {
                    DataColumn kolon = dt.Columns[i];
                    var hucreler = ws.Range(tabloBaslikSatiri + 1, i + 1, toplamSatiri, i + 1);

                    if (paraSutunlari.Contains(kolon.ColumnName))
                        hucreler.Style.NumberFormat.Format = "#,##0.00 \"₺\"";
                    else if (toplamSutunlari.Contains(kolon.ColumnName))
                        hucreler.Style.NumberFormat.Format = "#,##0";
                    else if (kolon.DataType == typeof(DateTime))
                        hucreler.Style.NumberFormat.Format = SaatIceriyorMu(dt, kolon) ? "dd.MM.yyyy HH:mm" : "dd.MM.yyyy";
                }

                // Fiyatı bulunamayan satırlar uygulamadaki gibi kırmızı
                if (dt.Columns.Contains("Birim Fiyat"))
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        if (FiyatYok(dt.Rows[i]["Birim Fiyat"]))
                        {
                            int satir = tabloBaslikSatiri + 1 + i;
                            ws.Range(satir, 1, satir, sutunSayisi).Style.Fill.BackgroundColor = XLColor.FromArgb(FiyatYokRengi.R, FiyatYokRengi.G, FiyatYokRengi.B);
                        }
                    }
                }

                ws.Row(toplamSatiri).Style.Font.Bold = true;

                // İmza alanları
                int imzaSatiri = toplamSatiri + 3;
                int[] imzaSutunlari = { 1, Math.Max(2, (sutunSayisi + 1) / 2), Math.Max(3, sutunSayisi) };
                string[] imzaBasliklari = { "Hazırlayan", "Kontrol Eden", "Onaylayan" };

                for (int i = 0; i < imzaBasliklari.Length; i++)
                {
                    ws.Cell(imzaSatiri, imzaSutunlari[i]).Value = imzaBasliklari[i];
                    ws.Cell(imzaSatiri, imzaSutunlari[i]).Style.Font.Bold = true;
                    ws.Cell(imzaSatiri + 1, imzaSutunlari[i]).Value = "Ad Soyad:";
                    ws.Cell(imzaSatiri + 3, imzaSutunlari[i]).Value = "İmza:";
                }

                // Sütun genişlikleri sadece tabloya göre (uzun başlık yazısı ilk sütunu genişletmesin)
                ws.Columns(1, sutunSayisi).AdjustToContents(tabloBaslikSatiri, toplamSatiri);
                foreach (var kolon in ws.Columns(1, sutunSayisi))
                    kolon.Width = Math.Min(kolon.Width + 3, 50); // +3: filtre oku başlığı kapatmasın

                // Logo (sağ üst)
                string logoPath = LogoYolu();
                if (logoPath != null)
                {
                    try
                    {
                        var resim = ws.AddPicture(logoPath);
                        resim.MoveTo(ws.Cell(1, Math.Max(sutunSayisi, 3)));
                        resim.Scale(70.0 / resim.Height);
                    }
                    catch (Exception)
                    {
                        // Logo eklenemezse rapor logosuz kaydedilir
                    }
                }

                // Yazdırma ayarları: yatay, tek sayfa genişliğinde, başlık satırı her sayfada tekrar
                ws.SheetView.FreezeRows(tabloBaslikSatiri);
                ws.PageSetup.PageOrientation = XLPageOrientation.Landscape;
                ws.PageSetup.FitToPages(1, 0);
                ws.PageSetup.SetRowsToRepeatAtTop(tabloBaslikSatiri, tabloBaslikSatiri);

                workbook.SaveAs(dosyaYolu);
            }
        }

        private static bool SaatIceriyorMu(DataTable dt, DataColumn kolon)
        {
            foreach (DataRow row in dt.Rows)
            {
                if (row[kolon] != DBNull.Value && ((DateTime)row[kolon]).TimeOfDay != TimeSpan.Zero)
                    return true;
            }
            return false;
        }

        private void button2_Click(object sender, EventArgs e)
        {
            panel2.Visible = false;
            panel1.Visible = true;
        }
    }
}

