using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Drawing;
using System.IO;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace Servis_Hakedis_Uygulamasi
{
    /// <summary>
    /// SQL Server bağlantısını App.config'i elle düzenlemeden ayarlama ekranı.
    /// Sunucu / veritabanı / kimlik doğrulama seçilir, "Test Et" ile denenir, kaydedilir.
    /// Şifre dosyaya kaydedilmez (yalnızca uygulama açıkken bellekte tutulur).
    /// Tasarımcı (Designer) dosyası yoktur; tüm kontroller kodda oluşturulur.
    /// </summary>
    public class BaglantiAyarlariForm : Form
    {
        private readonly TextBox txtSunucu = new TextBox();
        private readonly ComboBox cmbVeritabani = new ComboBox();
        private readonly Button btnListele = new Button();
        private readonly RadioButton rbWindows = new RadioButton();
        private readonly RadioButton rbSql = new RadioButton();
        private readonly TextBox txtKullanici = new TextBox();
        private readonly TextBox txtSifre = new TextBox();
        private readonly NumericUpDown nudZamanAsimi = new NumericUpDown();
        private readonly CheckBox chkSifreli = new CheckBox();
        private readonly CheckBox chkSertifika = new CheckBox();
        private readonly TextBox txtSorguDosyasi = new TextBox();
        private readonly Button btnGozat = new Button();
        private readonly Button btnOrnekSorgu = new Button();
        private readonly TextBox txtOnizleme = new TextBox();
        private readonly Label lblDurum = new Label();
        private readonly Button btnTest = new Button();
        private readonly Button btnKaydet = new Button();
        private readonly Button btnVazgec = new Button();
        private readonly Button btnSifirla = new Button();

        public BaglantiAyarlariForm()
        {
            Text = "Veritabanı Bağlantı Ayarları";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(620, 520);
            Font = new Font("Segoe UI", 9F);

            KontrolleriOlustur();
            MevcutAyariYukle();
            Onizle();
        }

        private void KontrolleriOlustur()
        {
            int x1 = 16, x2 = 170, gen = 430, y = 16;

            Etiket("Sunucu:", x1, y);
            txtSunucu.SetBounds(x2, y - 3, gen, 23);
            Controls.Add(txtSunucu);
            y += 24;
            Ipucu(@"örn. SUNUCUADI, SUNUCUADI\SQLEXPRESS veya 10.0.0.5,1433", x2, y);
            y += 26;

            Etiket("Kimlik doğrulama:", x1, y);
            rbWindows.Text = "Windows (önerilen, şifre gerekmez)";
            rbWindows.SetBounds(x2, y - 4, 260, 24);
            rbSql.Text = "SQL kullanıcısı";
            rbSql.SetBounds(x2 + 265, y - 4, 160, 24);
            rbWindows.Checked = true;
            rbWindows.CheckedChanged += (s, e) => { KimlikAlanlari(); Onizle(); };
            Controls.Add(rbWindows);
            Controls.Add(rbSql);
            y += 32;

            Etiket("Kullanıcı adı:", x1, y);
            txtKullanici.SetBounds(x2, y - 3, 200, 23);
            Controls.Add(txtKullanici);
            y += 30;

            Etiket("Şifre:", x1, y);
            txtSifre.SetBounds(x2, y - 3, 200, 23);
            txtSifre.UseSystemPasswordChar = true;
            Controls.Add(txtSifre);
            Ipucu("Şifre dosyaya kaydedilmez.", x2 + 210, y);
            y += 34;

            Etiket("Veritabanı:", x1, y);
            cmbVeritabani.SetBounds(x2, y - 3, 300, 23);
            cmbVeritabani.DropDownStyle = ComboBoxStyle.DropDown;
            Controls.Add(cmbVeritabani);
            btnListele.Text = "Listele";
            btnListele.SetBounds(x2 + 310, y - 4, 120, 26);
            btnListele.Click += async (s, e) => await VeritabanlariniListele();
            Controls.Add(btnListele);
            y += 34;

            Etiket("Zaman aşımı (sn):", x1, y);
            nudZamanAsimi.SetBounds(x2, y - 3, 70, 23);
            nudZamanAsimi.Minimum = 3;
            nudZamanAsimi.Maximum = 120;
            nudZamanAsimi.Value = 15;
            Controls.Add(nudZamanAsimi);
            chkSifreli.Text = "Şifreli bağlantı (Encrypt)";
            chkSifreli.SetBounds(x2 + 90, y - 4, 180, 24);
            Controls.Add(chkSifreli);
            chkSertifika.Text = "Sunucu sertifikasına güven";
            chkSertifika.SetBounds(x2 + 270, y - 4, 180, 24);
            Controls.Add(chkSertifika);
            y += 38;

            Etiket("SQL sorgu dosyası:", x1, y);
            txtSorguDosyasi.SetBounds(x2, y - 3, 300, 23);
            Controls.Add(txtSorguDosyasi);
            btnGozat.Text = "Gözat...";
            btnGozat.SetBounds(x2 + 310, y - 4, 120, 26);
            btnGozat.Click += (s, e) => SorguDosyasiSec();
            Controls.Add(btnGozat);
            y += 28;
            btnOrnekSorgu.Text = "Örnek sorgu dosyası oluştur / aç";
            btnOrnekSorgu.SetBounds(x2, y - 2, 300, 26);
            btnOrnekSorgu.Click += (s, e) => OrnekSorguDosyasi();
            Controls.Add(btnOrnekSorgu);
            y += 34;

            Etiket("Bağlantı cümlesi:", x1, y);
            txtOnizleme.SetBounds(x2, y - 3, gen, 46);
            txtOnizleme.Multiline = true;
            txtOnizleme.ReadOnly = true;
            txtOnizleme.BackColor = SystemColors.Control;
            Controls.Add(txtOnizleme);
            y += 56;

            lblDurum.SetBounds(x1, y, 590, 60);
            lblDurum.ForeColor = Color.DimGray;
            Controls.Add(lblDurum);

            int by = ClientSize.Height - 46;
            btnSifirla.Text = "Kayıtlı ayarı sil";
            btnSifirla.SetBounds(x1, by, 130, 32);
            btnSifirla.Click += (s, e) => Sifirla();
            Controls.Add(btnSifirla);

            btnTest.Text = "Bağlantıyı Test Et";
            btnTest.SetBounds(250, by, 140, 32);
            btnTest.Click += async (s, e) => await TestEt();
            Controls.Add(btnTest);

            btnKaydet.Text = "Kaydet";
            btnKaydet.SetBounds(400, by, 100, 32);
            btnKaydet.Click += async (s, e) => await Kaydet();
            Controls.Add(btnKaydet);

            btnVazgec.Text = "Vazgeç";
            btnVazgec.SetBounds(508, by, 96, 32);
            btnVazgec.DialogResult = DialogResult.Cancel;
            Controls.Add(btnVazgec);
            CancelButton = btnVazgec;

            foreach (Control c in new Control[] { txtSunucu, txtKullanici, txtSifre, cmbVeritabani })
                c.TextChanged += (s, e) => Onizle();
            nudZamanAsimi.ValueChanged += (s, e) => Onizle();
            chkSifreli.CheckedChanged += (s, e) => Onizle();
            chkSertifika.CheckedChanged += (s, e) => Onizle();
        }

        private void Etiket(string metin, int x, int y)
        {
            Label l = new Label { Text = metin, AutoSize = true };
            l.Location = new Point(x, y);
            Controls.Add(l);
        }

        private void Ipucu(string metin, int x, int y)
        {
            Label l = new Label { Text = metin, AutoSize = true, ForeColor = Color.Gray };
            l.Location = new Point(x, y);
            Controls.Add(l);
        }

        private void KimlikAlanlari()
        {
            txtKullanici.Enabled = rbSql.Checked;
            txtSifre.Enabled = rbSql.Checked;
        }

        private void MevcutAyariYukle()
        {
            string mevcut = BaglantiYoneticisi.BaglantiCumlesi();
            txtSorguDosyasi.Text = BaglantiYoneticisi.SorguDosyasi(Application.StartupPath);

            if (BaglantiYoneticisi.OnKontrol(mevcut) == BaglantiYoneticisi.Durum.Ayarlanmamis
                || BaglantiYoneticisi.OnKontrol(mevcut) == BaglantiYoneticisi.Durum.Hatali)
            {
                KimlikAlanlari();
                lblDurum.Text = "Bağlantı henüz ayarlanmamış. Sunucu ve veritabanı adını yazıp \"Bağlantıyı Test Et\"e basın.";
                return;
            }

            try
            {
                SqlConnectionStringBuilder b = new SqlConnectionStringBuilder(mevcut);
                txtSunucu.Text = b.DataSource;
                cmbVeritabani.Text = b.InitialCatalog;
                rbWindows.Checked = b.IntegratedSecurity;
                rbSql.Checked = !b.IntegratedSecurity;
                txtKullanici.Text = b.UserID;
                txtSifre.Text = b.Password;
                nudZamanAsimi.Value = Math.Max(nudZamanAsimi.Minimum, Math.Min(nudZamanAsimi.Maximum, b.ConnectTimeout));
                chkSifreli.Checked = b.Encrypt;
                chkSertifika.Checked = b.TrustServerCertificate;
            }
            catch (Exception)
            {
                // bozuk ayar: alanlar boş kalır
            }

            KimlikAlanlari();
            lblDurum.Text = "Ayarın kaynağı: " + (BaglantiYoneticisi.KayitliBaglanti().Length > 0
                ? "bu ekrandan kaydedilen ayar (" + BaglantiYoneticisi.AyarDosyasi + ")"
                : "App.config (\"" + BaglantiYoneticisi.BaglantiAdi + "\")");
        }

        private string Olustur(bool sifreyiGizle)
        {
            SqlConnectionStringBuilder b = new SqlConnectionStringBuilder();
            b.DataSource = txtSunucu.Text.Trim();
            if (cmbVeritabani.Text.Trim().Length > 0)
                b.InitialCatalog = cmbVeritabani.Text.Trim();
            b.IntegratedSecurity = rbWindows.Checked;
            if (rbSql.Checked)
            {
                b.UserID = txtKullanici.Text.Trim();
                if (txtSifre.Text.Length > 0)
                    b.Password = sifreyiGizle ? "********" : txtSifre.Text;
            }
            b.ConnectTimeout = (int)nudZamanAsimi.Value;
            b.Encrypt = chkSifreli.Checked;
            b.TrustServerCertificate = chkSertifika.Checked;
            b.ApplicationName = "Servis Hakedis";
            return b.ConnectionString;
        }

        private void Onizle()
        {
            try
            {
                txtOnizleme.Text = Olustur(true);
            }
            catch (Exception ex)
            {
                txtOnizleme.Text = "(geçersiz: " + ex.Message + ")";
            }
        }

        private string Dogrula()
        {
            if (txtSunucu.Text.Trim().Length == 0)
                return "Sunucu adını yazın.";
            if (rbSql.Checked && txtKullanici.Text.Trim().Length == 0)
                return "SQL kullanıcı adını yazın.";
            if (rbSql.Checked && txtSifre.Text.Length == 0)
                return "SQL kullanıcısının şifresini yazın.";
            return null;
        }

        private void Mesgul(bool mesgul, string mesaj)
        {
            UseWaitCursor = mesgul;
            foreach (Button b in new[] { btnTest, btnKaydet, btnListele, btnSifirla })
                b.Enabled = !mesgul;
            lblDurum.ForeColor = Color.DimGray;
            lblDurum.Text = mesaj;
        }

        private async Task<string> TestCalistir()
        {
            string cumle = Olustur(false);
            int sure = (int)nudZamanAsimi.Value;
            return await Task.Run(() => BaglantiYoneticisi.Test(cumle, sure));
        }

        private async Task TestEt()
        {
            string eksik = Dogrula();
            if (eksik != null)
            {
                Sonuc(false, eksik);
                return;
            }

            Mesgul(true, "Bağlanılıyor: " + txtSunucu.Text.Trim() + " ...");
            string hata = await TestCalistir();
            Mesgul(false, "");
            Sonuc(hata == null, hata == null ? "Bağlantı başarılı." : "Bağlanılamadı: " + hata);
        }

        private void Sonuc(bool basarili, string mesaj)
        {
            lblDurum.ForeColor = basarili ? Color.ForestGreen : Color.Firebrick;
            lblDurum.Text = mesaj;
        }

        private async Task VeritabanlariniListele()
        {
            if (txtSunucu.Text.Trim().Length == 0)
            {
                Sonuc(false, "Önce sunucu adını yazın.");
                return;
            }

            Mesgul(true, "Veritabanları alınıyor...");
            string cumle = Olustur(false);
            List<string> liste = null;
            string hata = null;
            await Task.Run(() =>
            {
                try { liste = BaglantiYoneticisi.Veritabanlari(cumle); }
                catch (Exception ex) { hata = BaglantiYoneticisi.AnlasilirHata(ex); }
            });
            Mesgul(false, "");

            if (hata != null)
            {
                Sonuc(false, "Liste alınamadı: " + hata);
                return;
            }

            string secili = cmbVeritabani.Text;
            cmbVeritabani.Items.Clear();
            foreach (string ad in liste)
                cmbVeritabani.Items.Add(ad);
            cmbVeritabani.Text = secili;
            if (liste.Count > 0)
                cmbVeritabani.DroppedDown = true;
            Sonuc(true, liste.Count + " veritabanı bulundu.");
        }

        private async Task Kaydet()
        {
            string eksik = Dogrula();
            if (eksik != null)
            {
                Sonuc(false, eksik);
                return;
            }

            Mesgul(true, "Kaydetmeden önce bağlantı deneniyor...");
            string hata = await TestCalistir();
            Mesgul(false, "");

            if (hata != null)
            {
                DialogResult secim = MessageBox.Show(this, "Bağlantı denenemedi:\n" + hata + "\n\nYine de kaydedilsin mi?",
                    "Bağlantı Ayarları", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                if (secim != DialogResult.Yes)
                {
                    Sonuc(false, "Bağlanılamadı: " + hata);
                    return;
                }
            }

            try
            {
                BaglantiYoneticisi.Kaydet(Olustur(false), txtSorguDosyasi.Text.Trim());
                DialogResult = DialogResult.OK;
                Close();
            }
            catch (Exception ex)
            {
                Sonuc(false, "Kaydedilemedi: " + ex.Message);
            }
        }

        private void Sifirla()
        {
            if (MessageBox.Show(this, "Bu ekrandan kaydedilen bağlantı ayarı silinsin mi?\nSonrasında App.config'teki \""
                    + BaglantiYoneticisi.BaglantiAdi + "\" ayarı kullanılır.", "Bağlantı Ayarları",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                return;
            BaglantiYoneticisi.KayitliAyariSil();
            MevcutAyariYukle();
            Onizle();
        }

        private void SorguDosyasiSec()
        {
            using (OpenFileDialog d = new OpenFileDialog())
            {
                d.Filter = "SQL dosyası|*.sql|Tüm dosyalar|*.*";
                d.Title = "SQL sorgu dosyasını seçin";
                if (File.Exists(txtSorguDosyasi.Text))
                    d.InitialDirectory = Path.GetDirectoryName(txtSorguDosyasi.Text);
                if (d.ShowDialog(this) == DialogResult.OK)
                    txtSorguDosyasi.Text = d.FileName;
            }
        }

        private void OrnekSorguDosyasi()
        {
            string yol = txtSorguDosyasi.Text.Trim();
            if (yol.Length == 0)
                yol = Path.Combine(Application.StartupPath, SqlSorguDosyasi.VarsayilanYol);

            try
            {
                if (!File.Exists(yol))
                {
                    SablonOlusturucu.SqlOrnegiKaydet(yol);
                    txtSorguDosyasi.Text = yol;
                }
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(yol) { UseShellExecute = true });
            }
            catch (Exception ex)
            {
                Sonuc(false, "Dosya oluşturulamadı / açılamadı: " + ex.Message);
            }
        }
    }
}
