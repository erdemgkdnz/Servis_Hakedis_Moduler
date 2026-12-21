using System;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace Servis_Hakedis_Uygulamasi
{
    /// <summary>
    /// HAKEDIS Excel'inin hesap mantığıyla çalışan ekran.
    /// Veri kaynakları (Hakediş Excel'i, şablon, CSV/JSON/XML, klasör, SQL) listeye eklenir, "Hesapla" ile
    /// hepsi okunup birleştirilir ve hesaplanır. Tasarımcı (Designer) dosyası yoktur; kontroller kodda oluşturulur.
    /// </summary>
    public class HakedisForm : Form
    {
        private const string LogoDosyaAdi = "TUSAS_logo.png";
        private static readonly Color UyariRengi = Color.FromArgb(255, 199, 206);
        private static readonly Color HataRengi = Color.FromArgb(255, 160, 160);

        private readonly ComboBox cmbAy = new ComboBox();
        private readonly NumericUpDown nudYil = new NumericUpDown();
        private readonly NumericUpDown nudKdv = new NumericUpDown();
        private readonly ComboBox cmbTevkifat = new ComboBox();
        private readonly CheckBox chkKaynaktanAl = new CheckBox();
        private readonly ComboBox cmbProfil = new ComboBox();

        private readonly Button btnDosyaEkle = new Button();
        private readonly Button btnKlasorEkle = new Button();
        private readonly Button btnSqlEkle = new Button();
        private readonly Button btnKaldir = new Button();
        private readonly Button btnVeriDuzenle = new Button();
        private readonly Button btnParametreler = new Button();
        private readonly Button btnHesapla = new Button();
        private readonly Button btnIptal = new Button();
        private readonly Button btnExcel = new Button();
        private readonly Button btnSablon = new Button();
        private readonly Button btnOrnek = new Button();
        private readonly Button btnBaglanti = new Button();

        private readonly ListBox lstKaynaklar = new ListBox();
        private readonly TabControl sekmeler = new TabControl();
        private readonly TabPage tabOzet = new TabPage("Araç Hakedişleri");
        private readonly TabPage tabDetay = new TabPage("Hesap Detayı");
        private readonly TabPage tabUyari = new TabPage("Uyarılar");
        private readonly TabPage tabRapor = new TabPage("Servis Raporu");
        private readonly TabPage tabSms = new TabPage("SMS Metinleri");

        private readonly DataGridView gridOzet = Izgara();
        private readonly DataGridView gridDetay = Izgara();
        private readonly DataGridView gridUyari = Izgara();
        private readonly DataGridView gridRapor = Izgara();
        private readonly DataGridView gridAracSayilari = Izgara();
        private readonly TextBox txtDetayFiltre = new TextBox();
        private readonly TextBox txtRaporOzeti = new TextBox();
        private readonly TextBox txtSms = new TextBox();
        private readonly Label lblDurum = new Label();
        private readonly Label lblYonetici = new Label();

        private CancellationTokenSource iptal;
        private HakedisVerisi sonOkunanVeri;
        private HakedisSonucu sonuc;
        private DataView detayGorunumu;
        private bool profilYukleniyor;

        private class KaynakOgesi
        {
            public string Tur;   // "Dosya", "Klasör", "SQL", "Bellek", "Kayıtlı"
            public string Yol;
            public DataSet BellekVerisi;

            public override string ToString()
            {
                if (Tur == "Bellek")
                    return "[Canlı Veri] Uygulama İçinde Düzenlenen Tablolar";
                if (Tur == "Kayıtlı")
                {
                    DateTime? zaman = KaliciVeriDeposu.SonKayitZamani;
                    return "[Yönetici] " + KaliciVeriDeposu.KaynakAdi + (zaman.HasValue ? "  — son kayıt " + zaman.Value.ToString("dd.MM.yyyy HH:mm") : "");
                }
                if (Tur == "SQL")
                    return "SQL: " + BaglantiYoneticisi.SunucuBilgisi(BaglantiYoneticisi.BaglantiCumlesi()) + "  (" + Path.GetFileName(Yol) + ")";
                return (Tur == "Klasör" ? "[Klasör] " : "") + Path.GetFileName(Yol.TrimEnd('\\', '/')) + "   — " + Path.GetDirectoryName(Yol.TrimEnd('\\', '/'));
            }
        }

        public HakedisForm()
        {
            Text = "Servis Hakediş — Modüler Excel Mantığıyla Hesap";
            Font = new Font("Segoe UI", 9F);
            ClientSize = new Size(1280, 760);
            MinimumSize = new Size(1000, 600);
            StartPosition = FormStartPosition.CenterScreen;
            WindowState = FormWindowState.Maximized;
            AllowDrop = true;

            Olustur();
            ProfilleriYenile();
            ProfilOranlariniEkranaYansit(ParametreDeposu.AktifProfil);
            SonKaynaklariYukle();
            // Yönetici panelinde kaydedilmiş veri varsa ve başka kaynak yoksa hesap ondan yapılır
            if (lstKaynaklar.Items.Count == 0 && KaliciVeriDeposu.Var)
                lstKaynaklar.Items.Add(new KaynakOgesi { Tur = "Kayıtlı", Yol = KaliciVeriDeposu.DosyaYolu });
            YoneticiDurumunuGoster();
            YoneticiHesabi.OturumDegisti += YoneticiOturumuDegisti;
            FormClosed += (s, e) => YoneticiHesabi.OturumDegisti -= YoneticiOturumuDegisti;
            Durum("Veri kaynağı ekleyin veya \"Verileri Düzenle\" ile doğrudan giriş yapın. Tarifeleri ve kuralları değiştirmek için \"Parametre & Tarifeler\"e basın.");
        }

        // ------------------------------------------------------------------ arayüz

        private static DataGridView Izgara()
        {
            DataGridView g = new DataGridView();
            g.Dock = DockStyle.Fill;
            g.ReadOnly = true;
            g.AllowUserToAddRows = false;
            g.AllowUserToDeleteRows = false;
            g.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            g.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
            g.RowHeadersWidth = 28;
            g.BackgroundColor = SystemColors.Window;
            g.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(245, 248, 252);
            // Biçim ve renkler olaylarla uygulanır: sekme görünür olmadan bağlanan ızgarada satırlar henüz oluşmamış olabilir
            g.DataBindingComplete += (s, e) => SutunlariBicimle((DataGridView)s);
            g.CellFormatting += SatirRengi;
            return g;
        }

        private static void SutunlariBicimle(DataGridView g)
        {
            foreach (DataGridViewColumn c in g.Columns)
            {
                c.SortMode = DataGridViewColumnSortMode.Automatic;
                if (SonucTablolari.ParaSutunlari.Contains(c.Name))
                {
                    c.DefaultCellStyle.Format = "N2";
                    c.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
                }
                else if (c.ValueType == typeof(decimal) || c.ValueType == typeof(int))
                {
                    c.DefaultCellStyle.Format = "#,##0.##";
                    c.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
                }
            }

            if (g.Columns.Count > 0 && g.Rows.Count > 0)
            {
                g.AutoResizeColumns(DataGridViewAutoSizeColumnsMode.DisplayedCells);
                foreach (DataGridViewColumn c in g.Columns)
                    c.Width = Math.Min(c.Width + 8, 420);
            }
        }

        /// <summary>Durumu dolu satırlar (fiyat eksik, araç listesinde yok) ve hata / uyarı satırları renkli.</summary>
        private static void SatirRengi(object sender, DataGridViewCellFormattingEventArgs e)
        {
            DataGridView g = (DataGridView)sender;
            if (e.RowIndex < 0 || e.RowIndex >= g.Rows.Count)
                return;

            DataGridViewRow r = g.Rows[e.RowIndex];
            if (g.Columns.Contains(SonucTablolari.DurumSutunu))
            {
                if (MetinYardimcisi.Metin(r.Cells[SonucTablolari.DurumSutunu].Value).Length > 0)
                    e.CellStyle.BackColor = UyariRengi;
            }
            else if (g.Columns.Contains("Seviye"))
            {
                string seviye = MetinYardimcisi.Metin(r.Cells["Seviye"].Value);
                if (seviye == "Hata") e.CellStyle.BackColor = HataRengi;
                else if (seviye == "Uyarı") e.CellStyle.BackColor = UyariRengi;
            }
        }

        private void Olustur()
        {
            Panel ust = new Panel { Dock = DockStyle.Top, Height = 92 };

            int x = 12, y = 12;
            x = Etiket(ust, "Dönem:", x, y);
            cmbAy.DropDownStyle = ComboBoxStyle.DropDownList;
            cmbAy.Items.AddRange(SonucTablolari.AyAdlari);
            cmbAy.SelectedIndex = DateTime.Today.Month - 1;
            cmbAy.SetBounds(x, y - 3, 100, 23);
            ust.Controls.Add(cmbAy);
            x += 110;

            x = Etiket(ust, "Yıl:", x, y);
            nudYil.Minimum = 2000;
            nudYil.Maximum = 2100;
            nudYil.Value = DateTime.Today.Year;
            nudYil.SetBounds(x, y - 3, 70, 23);
            ust.Controls.Add(nudYil);
            x += 82;

            x = Etiket(ust, "KDV %:", x, y);
            nudKdv.Minimum = 0;
            nudKdv.Maximum = 100;
            nudKdv.Value = 20;
            nudKdv.SetBounds(x, y - 3, 55, 23);
            ust.Controls.Add(nudKdv);
            x += 67;

            x = Etiket(ust, "Tevkifat:", x, y);
            cmbTevkifat.DropDownStyle = ComboBoxStyle.DropDownList;
            cmbTevkifat.Items.AddRange(new object[] { "Yok", "2/10", "3/10", "4/10", "5/10", "7/10", "9/10", "10/10" });
            cmbTevkifat.SelectedItem = "5/10";
            cmbTevkifat.SetBounds(x, y - 3, 70, 23);
            ust.Controls.Add(cmbTevkifat);
            x += 82;

            chkKaynaktanAl.Text = "Dönem ve oranları kaynaktan al";
            chkKaynaktanAl.Checked = true;
            chkKaynaktanAl.AutoSize = true;
            chkKaynaktanAl.Location = new Point(x, y - 2);
            ust.Controls.Add(chkKaynaktanAl);
            x += 215;

            x = Etiket(ust, "Profil:", x, y);
            cmbProfil.DropDownStyle = ComboBoxStyle.DropDownList;
            cmbProfil.SetBounds(x, y - 3, 175, 23);
            cmbProfil.SelectedIndexChanged += (s, e) => AktifProfilDegisti();
            ust.Controls.Add(cmbProfil);
            x += 183;

            x = Dugme(ust, btnParametreler, "Parametre & Tarifeler...", x, y - 6, 175, ParametreleriAc);
            btnParametreler.BackColor = Color.FromArgb(55, 115, 195);
            btnParametreler.ForeColor = Color.White;
            btnParametreler.Font = new Font(Font, FontStyle.Bold);

            y = 48;
            x = 12;
            x = Dugme(ust, btnDosyaEkle, "Dosya Ekle...", x, y, 100, DosyaEkle);
            x = Dugme(ust, btnKlasorEkle, "Klasör Ekle...", x, y, 100, KlasorEkle);
            x = Dugme(ust, btnSqlEkle, "SQL Ekle", x, y, 82, SqlEkle);
            x = Dugme(ust, btnKaldir, "Kaldır", x, y, 72, Kaldir);
            x = Dugme(ust, btnVeriDuzenle, "Verileri Düzenle...", x, y, 132, async () => await VerileriDuzenle());
            btnVeriDuzenle.BackColor = Color.FromArgb(255, 242, 204);
            x += 10;
            x = Dugme(ust, btnHesapla, "Hesapla", x, y, 110, async () => await Hesapla());
            btnHesapla.BackColor = Color.FromArgb(50, 200, 50);
            btnHesapla.Font = new Font(Font, FontStyle.Bold);
            x = Dugme(ust, btnIptal, "İptal", x, y, 72, () => { if (iptal != null) iptal.Cancel(); });
            btnIptal.BackColor = Color.FromArgb(255, 90, 90);
            btnIptal.Enabled = false;
            x = Dugme(ust, btnExcel, "Excel'e Aktar...", x, y, 115, ExceleAktar);
            btnExcel.Enabled = false;
            x += 10;
            x = Dugme(ust, btnSablon, "Boş Veri Şablonu...", x, y, 135, BosSablon);
            x = Dugme(ust, btnOrnek, "Örnek Veriyle Dene", x, y, 135, async () => await OrnekVeri());
            x = Dugme(ust, btnBaglanti, "Bağlantı Ayarları", x, y, 125, BaglantiAyarlari);

            // Sol: kaynak listesi
            Panel sol = new Panel { Dock = DockStyle.Left, Width = 320, Padding = new Padding(8, 0, 4, 8) };
            Label lblKaynak = new Label { Text = "Veri kaynakları (okunma sırasıyla):", Dock = DockStyle.Top, Height = 20 };
            Label lblKaynakIpucu = new Label
            {
                Dock = DockStyle.Bottom,
                Height = 74,
                ForeColor = Color.DimGray,
                Text = "Aynı plaka birden fazla kaynakta varsa bilgiler birleştirilir; tarifeler, fazla mesailer vb. eklenir. "
                       + "Örn. araçlar SQL'den, tarifeler Excel'den gelebilir. Dosyaları buraya sürükleyebilirsiniz."
            };
            lstKaynaklar.Dock = DockStyle.Fill;
            lstKaynaklar.HorizontalScrollbar = true;
            lstKaynaklar.AllowDrop = true;
            lstKaynaklar.KeyDown += (s, e) => { if (e.KeyCode == Keys.Delete) Kaldir(); };
            Panel yoneticiKutusu = new Panel { Dock = DockStyle.Bottom, Height = 66, Padding = new Padding(0, 6, 0, 0) };
            lblYonetici.Dock = DockStyle.Top;
            lblYonetici.Height = 20;
            lblYonetici.ForeColor = Color.DimGray;
            Button btnYoneticiPaneli = new Button
            {
                Text = "Yönetici Paneli (verileri değiştir, hakediş hesapla)",
                Dock = DockStyle.Bottom,
                Height = 34,
                BackColor = Color.FromArgb(30, 60, 110),
                ForeColor = Color.White
            };
            btnYoneticiPaneli.Click += (s, e) => YoneticiPaneliForm.Ac(this);
            yoneticiKutusu.Controls.Add(lblYonetici);
            yoneticiKutusu.Controls.Add(btnYoneticiPaneli);

            sol.Controls.Add(lstKaynaklar);
            sol.Controls.Add(lblKaynakIpucu);
            sol.Controls.Add(yoneticiKutusu);
            sol.Controls.Add(lblKaynak);

            // Sekmeler
            tabOzet.Controls.Add(gridOzet);
            gridOzet.CellDoubleClick += (s, e) => PlakaDetayinaGit(e.RowIndex);

            Panel filtre = new Panel { Dock = DockStyle.Top, Height = 32 };
            Label lblFiltre = new Label { Text = "Plaka / kalem ara:", AutoSize = true, Location = new Point(4, 8) };
            txtDetayFiltre.SetBounds(120, 4, 220, 23);
            txtDetayFiltre.TextChanged += (s, e) => DetayFiltrele();
            Label lblFiltreIpucu = new Label { Text = "Özet sekmesinde bir satıra çift tıklayınca o aracın detayı açılır.", AutoSize = true, ForeColor = Color.Gray, Location = new Point(350, 8) };
            filtre.Controls.Add(lblFiltre);
            filtre.Controls.Add(txtDetayFiltre);
            filtre.Controls.Add(lblFiltreIpucu);
            tabDetay.Controls.Add(gridDetay);
            tabDetay.Controls.Add(filtre);

            tabUyari.Controls.Add(gridUyari);

            txtRaporOzeti.Dock = DockStyle.Top;
            txtRaporOzeti.Height = 90;
            txtRaporOzeti.Multiline = true;
            txtRaporOzeti.ReadOnly = true;
            txtRaporOzeti.Font = new Font("Consolas", 9.5F);
            SplitContainer raporBolme = new SplitContainer { Dock = DockStyle.Fill, Orientation = Orientation.Horizontal };
            raporBolme.Panel1.Controls.Add(gridRapor);
            raporBolme.Panel2.Controls.Add(gridAracSayilari);
            tabRapor.Controls.Add(raporBolme);
            tabRapor.Controls.Add(txtRaporOzeti);
            tabRapor.Resize += (s, e) => { if (raporBolme.Height > 200) raporBolme.SplitterDistance = (int)(raporBolme.Height * 0.65); };

            Panel smsUst = new Panel { Dock = DockStyle.Top, Height = 34 };
            Button btnKopyala = new Button { Text = "Panoya Kopyala", Location = new Point(4, 4), Size = new Size(130, 26) };
            btnKopyala.Click += (s, e) => { if (txtSms.TextLength > 0) Clipboard.SetText(txtSms.Text); };
            Label lblSms = new Label
            {
                Text = "Uygulama SMS göndermez. Metinler Excel'deki SMS makrosunun ürettiği biçimdedir; kurumun onaylı aracıyla gönderin.",
                AutoSize = true,
                ForeColor = Color.Gray,
                Location = new Point(144, 9)
            };
            smsUst.Controls.Add(btnKopyala);
            smsUst.Controls.Add(lblSms);
            txtSms.Dock = DockStyle.Fill;
            txtSms.Multiline = true;
            txtSms.ReadOnly = true;
            txtSms.ScrollBars = ScrollBars.Both;
            txtSms.WordWrap = false;
            txtSms.Font = new Font("Consolas", 9.5F);
            tabSms.Controls.Add(txtSms);
            tabSms.Controls.Add(smsUst);

            sekmeler.Dock = DockStyle.Fill;
            sekmeler.TabPages.AddRange(new[] { tabOzet, tabDetay, tabUyari, tabRapor, tabSms });

            lblDurum.Dock = DockStyle.Bottom;
            lblDurum.Height = 28;
            lblDurum.TextAlign = ContentAlignment.MiddleLeft;
            lblDurum.Padding = new Padding(8, 0, 0, 0);
            lblDurum.Font = new Font(Font, FontStyle.Bold);
            lblDurum.BackColor = Color.FromArgb(235, 240, 248);

            Controls.Add(sekmeler);
            Controls.Add(sol);
            Controls.Add(lblDurum);
            Controls.Add(ust);

            DragEnter += SurukleGir;
            DragDrop += SurukleBirak;
            lstKaynaklar.DragEnter += SurukleGir;
            lstKaynaklar.DragDrop += SurukleBirak;
            FormClosing += (s, e) => { if (iptal != null) iptal.Cancel(); SonKaynaklariKaydet(); };
        }

        private static int Etiket(Control ust, string metin, int x, int y)
        {
            Label l = new Label { Text = metin, AutoSize = true, Location = new Point(x, y) };
            ust.Controls.Add(l);
            return x + TextRenderer.MeasureText(metin, l.Font).Width + 2;
        }

        private static int Dugme(Control ust, Button b, string metin, int x, int y, int genislik, Action tik)
        {
            b.Text = metin;
            b.SetBounds(x, y, genislik, 32);
            b.Click += (s, e) => tik();
            ust.Controls.Add(b);
            return x + genislik + 6;
        }

        private void Durum(string metin)
        {
            lblDurum.Text = metin;
        }

        // ------------------------------------------------------------------ kaynaklar

        private void KaynakEkle(string tur, string yol)
        {
            foreach (KaynakOgesi k in lstKaynaklar.Items)
            {
                if (k.Tur == tur && string.Equals(k.Yol, yol, StringComparison.OrdinalIgnoreCase))
                    return;
            }
            lstKaynaklar.Items.Add(new KaynakOgesi { Tur = tur, Yol = yol });
            lstKaynaklar.SelectedIndex = lstKaynaklar.Items.Count - 1;
        }

        private void DosyaEkle()
        {
            using (OpenFileDialog d = new OpenFileDialog())
            {
                d.Title = "Veri dosyası seçin";
                d.Filter = VeriKaynagiFabrikasi.DosyaFiltresi + "|Tüm dosyalar|*.*";
                d.Multiselect = true;
                if (d.ShowDialog(this) != DialogResult.OK)
                    return;
                foreach (string f in d.FileNames)
                    KaynakEkle("Dosya", f);
            }
        }

        private void KlasorEkle()
        {
            using (FolderBrowserDialog d = new FolderBrowserDialog())
            {
                d.Description = "İçindeki tüm Excel / CSV / JSON / XML dosyaları okunacak klasörü seçin";
                if (d.ShowDialog(this) == DialogResult.OK)
                    KaynakEkle("Klasör", d.SelectedPath);
            }
        }

        private void SqlEkle()
        {
            string cumle = BaglantiYoneticisi.BaglantiCumlesi();
            if (BaglantiYoneticisi.OnKontrol(cumle) != BaglantiYoneticisi.Durum.Tamam)
            {
                using (BaglantiAyarlariForm f = new BaglantiAyarlariForm())
                {
                    if (f.ShowDialog(this) != DialogResult.OK)
                        return;
                }
            }

            string sorguDosyasi = BaglantiYoneticisi.SorguDosyasi(Application.StartupPath);
            if (!File.Exists(sorguDosyasi))
            {
                DialogResult secim = MessageBox.Show(this,
                    "SQL sorgu dosyası bulunamadı:\n" + sorguDosyasi + "\n\nÖrnek sorgu dosyası oluşturulup açılsın mı? "
                    + "Sorguları kendi tablolarınıza göre düzenleyip kaydettikten sonra tekrar \"SQL Ekle\"ye basın.",
                    "SQL Sorguları", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (secim == DialogResult.Yes)
                {
                    try
                    {
                        SablonOlusturucu.SqlOrnegiKaydet(sorguDosyasi);
                        System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(sorguDosyasi) { UseShellExecute = true });
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show(this, "Dosya oluşturulamadı: " + ex.Message, "SQL Sorguları", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
                return;
            }

            List<SqlSorgusu> sorgular = SqlSorguDosyasi.Oku(sorguDosyasi);
            if (sorgular.Count == 0)
            {
                MessageBox.Show(this, "Sorgu dosyasındaki tüm bölümler yorum satırı; çalıştırılacak sorgu yok.\n\n" + sorguDosyasi
                    + "\n\nDosyayı açıp kullanacağınız bölümlerin başındaki \"--\" işaretlerini kaldırın.", "SQL Sorguları",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            KaynakEkle("SQL", sorguDosyasi);
        }

        private void Kaldir()
        {
            int i = lstKaynaklar.SelectedIndex;
            if (i < 0)
                return;
            lstKaynaklar.Items.RemoveAt(i);
            if (lstKaynaklar.Items.Count > 0)
                lstKaynaklar.SelectedIndex = Math.Min(i, lstKaynaklar.Items.Count - 1);
        }

        private void SurukleGir(object sender, DragEventArgs e)
        {
            e.Effect = e.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None;
        }

        private void SurukleBirak(object sender, DragEventArgs e)
        {
            string[] yollar = e.Data.GetData(DataFormats.FileDrop) as string[];
            if (yollar == null)
                return;
            foreach (string y in yollar)
                KaynakEkle(Directory.Exists(y) ? "Klasör" : "Dosya", y);
        }

        private static string SonKaynakDosyasi
        {
            get { return Path.Combine(BaglantiYoneticisi.AyarKlasoru, "son_kaynaklar.txt"); }
        }

        private void SonKaynaklariYukle()
        {
            try
            {
                if (!File.Exists(SonKaynakDosyasi))
                    return;
                foreach (string satir in File.ReadAllLines(SonKaynakDosyasi))
                {
                    int ayirac = satir.IndexOf('|');
                    if (ayirac <= 0) continue;
                    string tur = satir.Substring(0, ayirac);
                    string yol = satir.Substring(ayirac + 1);
                    if ((tur == "Dosya" && File.Exists(yol)) || (tur == "Klasör" && Directory.Exists(yol)) || (tur == "SQL" && File.Exists(yol)))
                        KaynakEkle(tur, yol);
                }
            }
            catch (Exception)
            {
                // son kaynak listesi okunamazsa boş başlanır
            }
        }

        private void SonKaynaklariKaydet()
        {
            try
            {
                Directory.CreateDirectory(BaglantiYoneticisi.AyarKlasoru);
                File.WriteAllLines(SonKaynakDosyasi, lstKaynaklar.Items.Cast<KaynakOgesi>()
                    .Where(k => k.Tur != "Bellek" && k.Tur != "Kayıtlı")
                    .Select(k => k.Tur + "|" + k.Yol).ToArray());
            }
            catch (Exception)
            {
                // önemli değil
            }
        }

        // ------------------------------------------------------------------ ayarlar ve profiller

        private void ProfilleriYenile()
        {
            profilYukleniyor = true;
            cmbProfil.Items.Clear();
            foreach (string ad in ParametreDeposu.ProfilAdlari())
                cmbProfil.Items.Add(ad);
            string aktif = ParametreDeposu.AktifProfil.Ad;
            if (!cmbProfil.Items.Contains(aktif))
                cmbProfil.Items.Add(aktif);
            cmbProfil.SelectedItem = aktif;
            profilYukleniyor = false;
        }

        private void ProfilOranlariniEkranaYansit(HakedisProfili p)
        {
            if (p == null)
                return;
            decimal kdv = Math.Round(p.VarsayilanKdvOrani * 100m, 2);
            if (kdv >= nudKdv.Minimum && kdv <= nudKdv.Maximum) nudKdv.Value = kdv;
            string tev = p.VarsayilanTevkifatOrani == 0m ? "Yok" : SonucTablolari.Kesir(p.VarsayilanTevkifatOrani);
            if (cmbTevkifat.Items.Contains(tev)) cmbTevkifat.SelectedItem = tev;
        }

        private void AktifProfilDegisti()
        {
            if (profilYukleniyor || cmbProfil.SelectedItem == null)
                return;
            HakedisProfili p = ParametreDeposu.ProfilYukle(cmbProfil.SelectedItem.ToString());
            ParametreDeposu.AktifProfiliAyarla(p, true);
            ProfilOranlariniEkranaYansit(p);
            Durum("Aktif profil değiştirildi: \"" + p.Ad + "\". Yeni kurallarla hesaplamak için \"Hesapla\"ya basın.");
        }

        private async void ParametreleriAc()
        {
            if (!YoneticiGirisForm.YetkiIste(this))
                return;
            using (ParametreYonetimForm f = new ParametreYonetimForm())
            {
                if (f.ShowDialog(this) != DialogResult.OK)
                    return;
            }
            ProfilleriYenile();
            ProfilOranlariniEkranaYansit(ParametreDeposu.AktifProfil);
            if (lstKaynaklar.Items.Count > 0)
            {
                if (MessageBox.Show(this, "Parametre ve tarife değişiklikleri kaydedildi. Mevcut kaynaklar yeni kurallarla yeniden hesaplansın mı?",
                        "Parametre Yönetimi", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                {
                    await Hesapla();
                }
            }
        }

        private async Task VerileriDuzenle()
        {
            if (!YoneticiGirisForm.YetkiIste(this))
                return;
            HakedisVerisi baslangic = null;
            string kaynakBilgisi = "Yeni Giriş";

            if (lstKaynaklar.Items.Count > 0)
            {
                try
                {
                    Cursor = Cursors.WaitCursor;
                    SutunEslestirmeAyarlari eslestirme = SutunEslestirmeAyarlari.Yukle(Application.StartupPath);
                    HakedisAyarlari ekran = EkrandakiAyarlar();
                    List<IHakedisVeriKaynagi> kaynaklar = KaynaklariOlustur(ekran, eslestirme);
                    baslangic = await Task.Run(() => new BirlesikVeriKaynagi(kaynaklar).Oku(CancellationToken.None));
                    ParametreDeposu.AktifProfil.VeriyeUygula(baslangic);
                    baslangic.Ayarlar.Donem = ekran.Donem;
                    baslangic.Ayarlar.Yil = ekran.Yil;
                    baslangic.Ayarlar.KdvOrani = ekran.KdvOrani;
                    baslangic.Ayarlar.TevkifatOrani = ekran.TevkifatOrani;
                    kaynakBilgisi = lstKaynaklar.Items.Count + " kaynak";
                }
                catch (Exception ex)
                {
                    Cursor = Cursors.Default;
                    MessageBox.Show(this, "Mevcut kaynaklar okunurken hata oluştu:\n" + ex.Message + "\n\nDüzenleyici boş şablonla açılacak.",
                        "Verileri Düzenle", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                finally
                {
                    Cursor = Cursors.Default;
                }
            }
            else if (sonOkunanVeri != null)
            {
                baslangic = sonOkunanVeri;
                kaynakBilgisi = "Son Hesaplanan Veri";
            }

            using (VeriDuzenleyiciForm f = new VeriDuzenleyiciForm(baslangic, kaynakBilgisi))
            {
                if (f.ShowDialog(this) != DialogResult.OK)
                    return;

                bool kalici = MessageBox.Show(this,
                        "Değişiklikler yönetici panelindeki kayıtlı veriye de kaydedilsin mi?\n\n"
                        + "Evet: Kalıcı olarak saklanır, uygulama yeniden açıldığında da kullanılır (önceki kayıt geri alınabilir).\n"
                        + "Hayır: Yalnızca bu hesap için kullanılır.",
                        "Verileri Düzenle", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes;
                if (kalici)
                {
                    try
                    {
                        KaliciVeriDeposu.Kaydet(f.DuzenlenenVeriSeti);
                    }
                    catch (Exception ex)
                    {
                        kalici = false;
                        MessageBox.Show(this, "Kayıtlı veriye yazılamadı, bu hesap için bellekteki veri kullanılacak:\n" + ex.Message,
                            "Verileri Düzenle", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }
                }

                lstKaynaklar.Items.Clear();
                if (kalici)
                    lstKaynaklar.Items.Add(new KaynakOgesi { Tur = "Kayıtlı", Yol = KaliciVeriDeposu.DosyaYolu });
                else
                    lstKaynaklar.Items.Add(new KaynakOgesi
                    {
                        Tur = "Bellek",
                        Yol = "CanliVeri",
                        BellekVerisi = f.DuzenlenenVeriSeti
                    });
                lstKaynaklar.SelectedIndex = 0;
            }

            await Hesapla();
        }

        private HakedisAyarlari EkrandakiAyarlar()
        {
            HakedisAyarlari a = new HakedisAyarlari();
            a.Donem = cmbAy.SelectedIndex + 1;
            a.Yil = (int)nudYil.Value;
            a.KdvOrani = nudKdv.Value / 100m;
            string tev = (string)cmbTevkifat.SelectedItem;
            a.TevkifatOrani = tev == "Yok" ? 0m : HakedisTabloEslestirici.Oran(tev) ?? 0.5m;
            a.Kurallar = ParametreDeposu.AktifProfil.Kurallar.Kopya();
            return a;
        }

        private void AyarlariEkranaYaz(HakedisAyarlari a)
        {
            if (a.Donem >= 1 && a.Donem <= 12) cmbAy.SelectedIndex = a.Donem - 1;
            if (a.Yil >= nudYil.Minimum && a.Yil <= nudYil.Maximum) nudYil.Value = a.Yil;
            decimal kdv = Math.Round(a.KdvOrani * 100m, 2);
            if (kdv >= nudKdv.Minimum && kdv <= nudKdv.Maximum) nudKdv.Value = kdv;
            string tev = a.TevkifatOrani == 0m ? "Yok" : SonucTablolari.Kesir(a.TevkifatOrani);
            if (cmbTevkifat.Items.Contains(tev)) cmbTevkifat.SelectedItem = tev;
        }

        // ------------------------------------------------------------------ hesap

        private List<IHakedisVeriKaynagi> KaynaklariOlustur(HakedisAyarlari ekran, SutunEslestirmeAyarlari eslestirme)
        {
            List<IHakedisVeriKaynagi> liste = new List<IHakedisVeriKaynagi>();
            foreach (KaynakOgesi k in lstKaynaklar.Items)
            {
                if (k.Tur == "Bellek" && k.BellekVerisi != null)
                {
                    liste.Add(new BellekVeriKaynagi("Canlı Düzenlenen Veri", k.BellekVerisi, eslestirme));
                }
                else if (k.Tur == "Kayıtlı")
                {
                    liste.Add(new BellekVeriKaynagi(KaliciVeriDeposu.KaynakAdi, KaliciVeriDeposu.Yukle() ?? new DataSet(), eslestirme));
                }
                else if (k.Tur == "SQL")
                {
                    ITabloKaynagi sql = new SqlTabloKaynagi(BaglantiYoneticisi.BaglantiCumlesi(), SqlSorguDosyasi.Oku(k.Yol), ekran);
                    liste.Add(new TabloluHakedisKaynagi(sql, eslestirme));
                }
                else
                {
                    liste.Add(new GecikmeliKaynak(k.Yol, eslestirme));
                }
            }
            return liste;
        }

        /// <summary>Dosya türü tespiti (Excel'i açmak) de arka planda yapılsın diye kaynağı okuma anında oluşturur.</summary>
        private class GecikmeliKaynak : IHakedisVeriKaynagi
        {
            private readonly string yol;
            private readonly SutunEslestirmeAyarlari eslestirme;

            public GecikmeliKaynak(string yol, SutunEslestirmeAyarlari eslestirme)
            {
                this.yol = yol;
                this.eslestirme = eslestirme;
            }

            public string Ad { get { return Path.GetFileName(yol.TrimEnd('\\', '/')); } }

            public HakedisVerisi Oku(CancellationToken iptal)
            {
                return VeriKaynagiFabrikasi.Olustur(yol, eslestirme).Oku(iptal);
            }
        }

        private void Mesgul(bool mesgul)
        {
            UseWaitCursor = mesgul;
            foreach (Button b in new[] { btnDosyaEkle, btnKlasorEkle, btnSqlEkle, btnKaldir, btnVeriDuzenle, btnParametreler, btnHesapla, btnSablon, btnOrnek, btnBaglanti })
                b.Enabled = !mesgul;
            btnExcel.Enabled = !mesgul && sonuc != null;
            btnIptal.Enabled = mesgul;
            cmbAy.Enabled = nudYil.Enabled = nudKdv.Enabled = cmbTevkifat.Enabled = chkKaynaktanAl.Enabled = cmbProfil.Enabled = !mesgul;
        }

        private async Task Hesapla()
        {
            if (lstKaynaklar.Items.Count == 0)
            {
                MessageBox.Show(this, "Önce en az bir veri kaynağı ekleyin veya \"Verileri Düzenle...\" düğmesiyle uygulama içinden veri girin:\n\n"
                    + "• HAKEDIS Excel'i (AYARLAR, BAŞLIKLAR, TUTAR... sayfalı .xlsm)\n"
                    + "• Uygulamanın veri şablonu (\"Boş Veri Şablonu\" ile oluşturulur)\n"
                    + "• CSV / JSON / XML dosyaları veya bunları içeren bir klasör\n"
                    + "• SQL Server (\"SQL Ekle\")\n"
                    + "• Uygulama içi canlı tablo girişi (\"Verileri Düzenle...\")", "Hesapla", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            SutunEslestirmeAyarlari eslestirme;
            try
            {
                eslestirme = SutunEslestirmeAyarlari.Yukle(Application.StartupPath);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, SutunEslestirmeAyarlari.DosyaAdi + " okunamadı: " + ex.Message, "Hesapla", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                eslestirme = SutunEslestirmeAyarlari.Varsayilan();
            }

            HakedisProfili aktifProfil = ParametreDeposu.AktifProfil;
            HakedisAyarlari ekran = EkrandakiAyarlar();
            List<IHakedisVeriKaynagi> kaynaklar = KaynaklariOlustur(ekran, eslestirme);

            iptal = new CancellationTokenSource();
            CancellationToken token = iptal.Token;
            Mesgul(true);
            Durum("Veriler okunuyor...");

            try
            {
                HakedisVerisi veri = await Task.Run(() => new BirlesikVeriKaynagi(kaynaklar).Oku(token), token);
                token.ThrowIfCancellationRequested();

                // Aktif profilin kurallarını ve eksik/zorunlu tarife-takvim-hat tablolarını uygula
                aktifProfil.VeriyeUygula(veri);

                // Dönem / oranlar: kaynakta varsa ve kutu işaretliyse kaynaktan, değilse ekrandan
                if (chkKaynaktanAl.Checked && !string.IsNullOrEmpty(veri.Ayarlar.Kaynak))
                    AyarlariEkranaYaz(veri.Ayarlar);
                HakedisAyarlari secilen = EkrandakiAyarlar();
                veri.Ayarlar.Donem = secilen.Donem;
                veri.Ayarlar.Yil = secilen.Yil;
                veri.Ayarlar.KdvOrani = secilen.KdvOrani;
                veri.Ayarlar.TevkifatOrani = secilen.TevkifatOrani;

                Durum("Hesaplanıyor (Profil: " + aktifProfil.Ad + ")...");
                HakedisSonucu s = await Task.Run(() => new HakedisHesaplayici(aktifProfil.Kurallar).Hesapla(veri, token), token);
                token.ThrowIfCancellationRequested();

                sonOkunanVeri = veri;
                sonuc = s;
                SonucuGoster();
            }
            catch (OperationCanceledException)
            {
                Durum("İşlem iptal edildi.");
            }
            catch (Exception ex)
            {
                Durum("Hesap yapılamadı.");
                MessageBox.Show(this, "Hesap yapılamadı:\n\n" + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                iptal.Dispose();
                iptal = null;
                Mesgul(false);
            }
        }

        private void SonucuGoster()
        {
            Baglan(gridOzet, SonucTablolari.AracOzeti(sonuc));
            detayGorunumu = new DataView(SonucTablolari.Detay(sonuc));
            Baglan(gridDetay, detayGorunumu);
            DetayFiltrele();
            Baglan(gridUyari, SonucTablolari.Uyarilar(sonuc));
            Baglan(gridRapor, SonucTablolari.KmDagilimi(sonuc));
            Baglan(gridAracSayilari, SonucTablolari.AracSayilari(sonuc));
            txtRaporOzeti.Text = SonucTablolari.RaporOzeti(sonuc).Replace("\n", Environment.NewLine).Replace("\r\r", "\r");
            txtSms.Text = SmsMetni.Tumu(sonuc).Replace("\r\n", "\n").Replace("\n", Environment.NewLine);

            int hata = sonuc.Uyarilar.Count(u => u.Seviye == UyariSeviyesi.Hata);
            int uyari = sonuc.Uyarilar.Count(u => u.Seviye == UyariSeviyesi.Uyari);
            tabUyari.Text = "Uyarılar (" + (hata + uyari) + ")";

            Durum("Araç: " + sonuc.Araclar.Count
                  + "   |   Matrah: " + MetinYardimcisi.Para(sonuc.ToplamMatrah) + " ₺"
                  + "   |   KDV: " + MetinYardimcisi.Para(sonuc.ToplamKdv) + " ₺"
                  + "   |   Tevkifat: " + MetinYardimcisi.Para(sonuc.ToplamTevkifat) + " ₺"
                  + "   |   GENEL TOPLAM: " + MetinYardimcisi.Para(sonuc.ToplamGenel) + " ₺"
                  + (hata + uyari > 0 ? "   |   " + hata + " hata, " + uyari + " uyarı" : ""));

            if (hata > 0)
            {
                sekmeler.SelectedTab = tabUyari;
                MessageBox.Show(this, hata + " hata bulundu (ör. eksik tarife veya okunamayan sayfa). Tutarlar eksik olabilir; \"Uyarılar\" sekmesine bakın.",
                    "Hesap Tamamlandı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            else
            {
                sekmeler.SelectedTab = tabOzet;
            }
        }

        private static void Baglan(DataGridView g, object kaynak)
        {
            g.DataSource = null;
            g.DataSource = kaynak;
        }

        private void DetayFiltrele()
        {
            if (detayGorunumu == null)
                return;
            string f = txtDetayFiltre.Text.Trim().Replace("'", "''").Replace("[", "[[]").Replace("*", "[*]").Replace("%", "[%]");
            detayGorunumu.RowFilter = f.Length == 0 ? "" : "Plaka LIKE '%" + f + "%' OR Kalem LIKE '%" + f + "%' OR [Ad Soyad] LIKE '%" + f + "%'";
        }

        private void PlakaDetayinaGit(int satir)
        {
            if (satir < 0 || satir >= gridOzet.Rows.Count)
                return;
            txtDetayFiltre.Text = MetinYardimcisi.Metin(gridOzet.Rows[satir].Cells["Plaka"].Value);
            sekmeler.SelectedTab = tabDetay;
        }

        // ------------------------------------------------------------------ yönetici

        /// <summary>Yönetici panelinden çağrılır: kaynak listesini kayıtlı veriyle değiştirir ve seçilen dönem için hesaplar.</summary>
        public async Task KayitliVeriyleHesapla(HakedisAyarlari secilen)
        {
            lstKaynaklar.Items.Clear();
            lstKaynaklar.Items.Add(new KaynakOgesi { Tur = "Kayıtlı", Yol = KaliciVeriDeposu.DosyaYolu });
            lstKaynaklar.SelectedIndex = 0;
            if (secilen != null)
            {
                chkKaynaktanAl.Checked = false;
                AyarlariEkranaYaz(secilen);
            }
            await Hesapla();
        }

        private void YoneticiOturumuDegisti(object sender, EventArgs e)
        {
            if (!IsDisposed)
                YoneticiDurumunuGoster();
        }

        private void YoneticiDurumunuGoster()
        {
            lblYonetici.Text = YoneticiHesabi.GirisYapildi
                ? "Yönetici girişi açık: " + YoneticiHesabi.OturumKullanicisi
                : "Veri ve tarife değişikliği için yönetici girişi gerekir.";
            lstKaynaklar.Refresh();
        }

        // ------------------------------------------------------------------ dışa aktarma ve şablonlar

        private void ExceleAktar()
        {
            if (sonuc == null)
                return;

            DialogResult sms = MessageBox.Show(this, "Excel'e \"SMS Metinleri\" sayfası (ad soyad ve telefon içerir) da eklensin mi?",
                "Excel'e Aktar", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2);
            if (sms == DialogResult.Cancel)
                return;

            using (SaveFileDialog d = new SaveFileDialog())
            {
                d.Filter = "Excel Dosyası|*.xlsx";
                d.FileName = "Hakedis_" + SonucTablolari.AyAdi(sonuc.Ayarlar.Donem) + "_" + sonuc.Ayarlar.Yil + ".xlsx";
                if (d.ShowDialog(this) != DialogResult.OK)
                    return;

                try
                {
                    Cursor = Cursors.WaitCursor;
                    HakedisExcelRaporu.Kaydet(sonuc, d.FileName, Path.Combine(Application.StartupPath, LogoDosyaAdi), sms == DialogResult.Yes);
                    Cursor = Cursors.Default;
                    if (MessageBox.Show(this, "Excel dosyası kaydedildi:\n" + d.FileName + "\n\nŞimdi açılsın mı?", "Excel'e Aktar",
                            MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes)
                        System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(d.FileName) { UseShellExecute = true });
                }
                catch (IOException)
                {
                    Cursor = Cursors.Default;
                    MessageBox.Show(this, "Dosya kaydedilemedi. Aynı isimde bir dosya Excel'de açık olabilir; kapatıp tekrar deneyin.",
                        "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                catch (Exception ex)
                {
                    Cursor = Cursors.Default;
                    MessageBox.Show(this, "Excel oluşturulurken hata: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void BosSablon()
        {
            using (SaveFileDialog d = new SaveFileDialog())
            {
                d.Filter = "Excel Dosyası|*.xlsx";
                d.FileName = "Hakedis_Veri_Sablonu.xlsx";
                if (d.ShowDialog(this) != DialogResult.OK)
                    return;
                try
                {
                    HakedisAyarlari a = EkrandakiAyarlar();
                    HakedisProfili p = ParametreDeposu.AktifProfil;
                    SablonOlusturucu.BosSablonKaydet(d.FileName, a.Donem, a.Yil, p);
                    if (MessageBox.Show(this, "Şablon \"" + p.Ad + "\" profilindeki tarife, takvim, hizmet türleri ve hat listesiyle kaydedildi.\n"
                            + "Doldurduktan sonra \"Dosya Ekle\" ile seçebilirsiniz.\n\nŞablon şimdi açılsın mı?",
                            "Veri Şablonu", MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes)
                        System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(d.FileName) { UseShellExecute = true });
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, "Şablon kaydedilemedi: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private async Task OrnekVeri()
        {
            string yol = Path.Combine(Path.GetTempPath(), "Hakedis_Ornek_Veri.xlsx");
            try
            {
                HakedisAyarlari a = EkrandakiAyarlar();
                SablonOlusturucu.OrnekVeriKaydet(yol, a.Donem, a.Yil);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "Örnek veri oluşturulamadı: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            if (lstKaynaklar.Items.Count > 0 && MessageBox.Show(this,
                    "Kaynak listesi örnek veriyle değiştirilsin mi? (Listedeki kaynaklar listeden çıkarılır, dosyalara dokunulmaz.)",
                    "Örnek Veri", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                return;

            lstKaynaklar.Items.Clear();
            KaynakEkle("Dosya", yol);
            await Hesapla();
        }

        private void BaglantiAyarlari()
        {
            using (BaglantiAyarlariForm f = new BaglantiAyarlariForm())
                f.ShowDialog(this);
            lstKaynaklar.Refresh();
        }
    }
}
