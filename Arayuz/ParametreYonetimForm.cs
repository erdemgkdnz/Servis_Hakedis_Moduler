using System;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace Servis_Hakedis_Uygulamasi
{
    /// <summary>
    /// Uygulamadaki tüm statik/sabit verileri (barem tarifeleri, hizmet türleri, araç sınıfları,
    /// takvim iş günleri, hatlar, ring ücretleri, vardiya kodları, FiyatListesi, sütun eşleştirme ve SQL sorguları)
    /// yeniden derlemeye gerek kalmadan istenildiği an değiştirme ve profil olarak kaydetme ekranı.
    /// </summary>
    public class ParametreYonetimForm : Form
    {
        private HakedisProfili profil;
        private bool yukleniyor;

        private readonly ComboBox cmbProfil = new ComboBox();
        private readonly CheckBox chkEksikTamamla = new CheckBox();
        private readonly CheckBox chkTarifeZorla = new CheckBox();

        // Sekme 1: Barem & Tarifeler
        private readonly DataGridView gridBarem = IzgaraOlustur();
        private readonly ComboBox cmbZamTarife = new ComboBox();
        private readonly NumericUpDown nudZamYuzde = new NumericUpDown();
        private DataTable dtBarem;

        // Sekme 2: Hizmet Türleri & Sınıflar
        private readonly DataGridView gridHizmetler = IzgaraOlustur();
        private readonly DataGridView gridSiniflar = IzgaraOlustur();
        private readonly DataGridView gridTarifeTanimlari = IzgaraOlustur();
        private readonly TextBox txtHaftaSonuKmHizmeti = new TextBox();
        private readonly TextBox txtHaftaSonuTarifesi = new TextBox();
        private readonly NumericUpDown nudHaftaSonuCarpan = new NumericUpDown();
        private readonly NumericUpDown nudHaftaSonuBolen = new NumericUpDown();
        private readonly TextBox txtFazlaMesaiTarifesi = new TextBox();
        private readonly NumericUpDown nudFazlaMesaiCarpan = new NumericUpDown();
        private readonly TextBox txtEkstraTarifesi = new TextBox();
        private readonly CheckBox chkBaremAralik = new CheckBox();
        private DataTable dtHizmetler;
        private DataTable dtSiniflar;
        private DataTable dtTarifeTanimlari;

        // Sekme 3: Takvim & Genel Ayarlar
        private readonly NumericUpDown nudKdv = new NumericUpDown();
        private readonly ComboBox cmbTevkifat = new ComboBox();
        private readonly NumericUpDown nudVarsayilanGun = new NumericUpDown();
        private readonly NumericUpDown nudRingIlaveKm = new NumericUpDown();
        private readonly NumericUpDown nudTopluTakvimGun = new NumericUpDown();
        private readonly DataGridView gridRingUcretleri = IzgaraOlustur();
        private readonly DataGridView gridTakvim = IzgaraOlustur();
        private DataTable dtRingUcretleri;
        private DataTable dtTakvim;

        // Sekme 4: Hatlar
        private readonly DataGridView gridHatlar = IzgaraOlustur();
        private DataTable dtHatlar;

        // Sekme 5: GPS Ekranı (Form1 - 1 Tek & FiyatListesi)
        private readonly DataGridView gridVardiyaKodlari = IzgaraOlustur();
        private readonly DataGridView gridGpsFiyatlar = IzgaraOlustur();
        private readonly TextBox txtBosSeferAnahtar = new TextBox();
        private readonly TextBox txtFiyatListesiYolu = new TextBox();
        private readonly NumericUpDown nudGpsZam = new NumericUpDown();
        private DataTable dtVardiyaKodlari;
        private DataTable dtGpsFiyatlar;

        // Sekme 6: Sütun Eşleştirme & SQL
        private readonly TextBox txtSutunEslestirme = KodKutusu();
        private readonly TextBox txtHakedisSql = KodKutusu();
        private readonly TextBox txtGpsPlakaSql = new TextBox();
        private readonly TextBox txtGpsBaseSql = KodKutusu();

        private readonly Label lblDurum = new Label();

        public ParametreYonetimForm(int baslangicSekmesi = 0)
        {
            Text = "Parametre, Tarife ve Kural Yönetimi (Modüler Veri Ayarları)";
            Font = new Font("Segoe UI", 9F);
            ClientSize = new Size(1220, 740);
            MinimumSize = new Size(980, 620);
            StartPosition = FormStartPosition.CenterParent;

            profil = ParametreDeposu.AktifProfil.Kopya();
            ArayuzuOlustur(baslangicSekmesi);
            ProfilListesiniYenile();
            ProfiliEkranaYukle();
            DosyaMetinleriniYukle();
        }

        private static DataGridView IzgaraOlustur()
        {
            DataGridView g = new DataGridView();
            g.Dock = DockStyle.Fill;
            g.AllowUserToAddRows = true;
            g.AllowUserToDeleteRows = true;
            g.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.DisplayedCells;
            g.RowHeadersWidth = 28;
            g.BackgroundColor = SystemColors.Window;
            g.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(245, 248, 252);
            g.DataError += (s, e) => { e.ThrowException = false; };
            return g;
        }

        private static TextBox KodKutusu()
        {
            return new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ScrollBars = ScrollBars.Both,
                WordWrap = false,
                AcceptsTab = true,
                Font = new Font("Consolas", 9.5F)
            };
        }

        private void ArayuzuOlustur(int baslangicSekmesi)
        {
            // Üst profil yönetimi çubuğu
            Panel ust = new Panel { Dock = DockStyle.Top, Height = 74, BackColor = Color.FromArgb(240, 244, 250) };
            int x = 12, y = 12;
            x = EtiketEkle(ust, "Aktif Profil / Dönem:", x, y + 3);
            cmbProfil.DropDownStyle = ComboBoxStyle.DropDownList;
            cmbProfil.SetBounds(x, y, 200, 24);
            cmbProfil.SelectedIndexChanged += (s, e) => ProfilSecildi();
            ust.Controls.Add(cmbProfil);
            x += 208;

            x = DugmeEkle(ust, "Farklı Kaydet / Yeni...", x, y - 1, 150, YeniProfilKaydet);
            x = DugmeEkle(ust, "Profili Sil", x, y - 1, 90, SeciliProfiliSil);
            x = DugmeEkle(ust, "Varsayılana Sıfırla", x, y - 1, 135, VarsayilanaSifirla);
            x += 10;
            x = DugmeEkle(ust, "Dosyadan İçe Aktar...", x, y - 1, 150, DosyadanProfilAl);
            x = DugmeEkle(ust, "Dışa Aktar (XML/Excel)...", x, y - 1, 170, DosyayaProfilVer);

            chkEksikTamamla.Text = "Kaynakta eksik olan tarife, takvim ve hatları bu profilden tamamla";
            chkEksikTamamla.AutoSize = true;
            chkEksikTamamla.Location = new Point(12, 44);
            ust.Controls.Add(chkEksikTamamla);

            chkTarifeZorla.Text = "Kaynaktaki tarife/takvim yerine her zaman bu profildeki tarife ve takvimi zorla kullan";
            chkTarifeZorla.AutoSize = true;
            chkTarifeZorla.Location = new Point(460, 44);
            ust.Controls.Add(chkTarifeZorla);

            // Alt kaydet / vazgeç çubuğu
            Panel alt = new Panel { Dock = DockStyle.Bottom, Height = 46, BackColor = Color.FromArgb(240, 244, 250) };
            lblDurum.SetBounds(12, 13, 860, 22);
            lblDurum.ForeColor = Color.FromArgb(40, 70, 110);
            alt.Controls.Add(lblDurum);

            Button btnKaydet = new Button
            {
                Text = "Kaydet ve Tüm Uygulamaya Uygula",
                BackColor = Color.FromArgb(50, 185, 60),
                ForeColor = Color.White,
                Font = new Font(Font, FontStyle.Bold),
                Anchor = AnchorStyles.Top | AnchorStyles.Right
            };
            btnKaydet.SetBounds(ClientSize.Width - 360, 7, 235, 32);
            btnKaydet.Click += (s, e) => KaydetVeKapat();
            alt.Controls.Add(btnKaydet);

            Button btnVazgec = new Button
            {
                Text = "Vazgeç",
                DialogResult = DialogResult.Cancel,
                Anchor = AnchorStyles.Top | AnchorStyles.Right
            };
            btnVazgec.SetBounds(ClientSize.Width - 115, 7, 100, 32);
            alt.Controls.Add(btnVazgec);
            CancelButton = btnVazgec;

            // Orta sekmeler
            TabControl sekmeler = new TabControl { Dock = DockStyle.Fill };
            sekmeler.TabPages.Add(BaremSekmesi());
            sekmeler.TabPages.Add(HizmetVeSinifSekmesi());
            sekmeler.TabPages.Add(TakvimVeGenelSekmesi());
            sekmeler.TabPages.Add(HatlarSekmesi());
            sekmeler.TabPages.Add(GpsEkraniSekmesi());
            sekmeler.TabPages.Add(SutunVeSqlSekmesi());

            if (baslangicSekmesi >= 0 && baslangicSekmesi < sekmeler.TabPages.Count)
                sekmeler.SelectedIndex = baslangicSekmesi;

            Controls.Add(sekmeler);
            Controls.Add(alt);
            Controls.Add(ust);
        }

        // ------------------------------------------------------------------ Sekme 1: Barem

        private TabPage BaremSekmesi()
        {
            TabPage tab = new TabPage("1. Barem & Tarifeler");
            Panel cubuk = new Panel { Dock = DockStyle.Top, Height = 42 };

            int x = 8, y = 10;
            x = EtiketEkle(cubuk, "Tarife:", x, y + 2);
            cmbZamTarife.DropDownStyle = ComboBoxStyle.DropDownList;
            cmbZamTarife.SetBounds(x, y - 1, 140, 23);
            cubuk.Controls.Add(cmbZamTarife);
            x += 148;

            x = EtiketEkle(cubuk, "Toplu Zam / İndirim %:", x, y + 2);
            nudZamYuzde.Minimum = -90;
            nudZamYuzde.Maximum = 500;
            nudZamYuzde.DecimalPlaces = 2;
            nudZamYuzde.Value = 10;
            nudZamYuzde.SetBounds(x, y - 1, 75, 23);
            cubuk.Controls.Add(nudZamYuzde);
            x += 82;

            x = DugmeEkle(cubuk, "Yüzde Uygula", x, y - 3, 110, BaremZamUygula);
            x = DugmeEkle(cubuk, "Seçili Satırı Sil", x, y - 3, 120, () => SeciliSatiriSil(gridBarem));
            x += 10;
            x = DugmeEkle(cubuk, "Excel / JSON'dan Tarife Al...", x, y - 3, 185, DosyadanBaremAl);
            x = DugmeEkle(cubuk, "Excel'e Aktar...", x, y - 3, 120, BaremiExceleVer);

            Label ipucu = new Label
            {
                Dock = DockStyle.Bottom,
                Height = 24,
                ForeColor = Color.DimGray,
                Text = "  İpucu: Dönem sütunu boş bırakılırsa o satır tüm aylarda (1-12) geçerli olur. Yeni araç sınıfı eklediğinizde sınıf sütunu otomatik açılır."
            };

            tab.Controls.Add(gridBarem);
            tab.Controls.Add(ipucu);
            tab.Controls.Add(cubuk);
            return tab;
        }

        // ------------------------------------------------------------------ Sekme 2: Hizmet Türleri & Sınıflar

        private TabPage HizmetVeSinifSekmesi()
        {
            TabPage tab = new TabPage("2. Hizmet Türleri & Sınıflar");
            SplitContainer anaBolme = new SplitContainer
            {
                Dock = DockStyle.Fill,
                Orientation = Orientation.Horizontal,
                SplitterDistance = 280
            };

            // Üst: Hizmet türleri
            Panel ustBaslik = new Panel { Dock = DockStyle.Top, Height = 32 };
            Label lblHizmet = new Label
            {
                Text = "Hizmet Türleri (Yeni hizmet türü ekleyebilir, tarife/takvim eşleşmesini ve Çarpan / Bölen katsayılarını değiştirebilirsiniz):",
                AutoSize = true,
                Font = new Font(Font, FontStyle.Bold),
                Location = new Point(6, 7)
            };
            Button btnHizmetSil = new Button { Text = "Seçili Hizmeti Sil", Size = new Size(130, 26), Location = new Point(880, 3) };
            btnHizmetSil.Click += (s, e) => SeciliSatiriSil(gridHizmetler);
            ustBaslik.Controls.Add(lblHizmet);
            ustBaslik.Controls.Add(btnHizmetSil);
            anaBolme.Panel1.Controls.Add(gridHizmetler);
            anaBolme.Panel1.Controls.Add(ustBaslik);

            // Alt: Araç sınıfları + Tarife eş anlamlıları + Özel kurallar
            SplitContainer altBolme = new SplitContainer
            {
                Dock = DockStyle.Fill,
                Orientation = Orientation.Vertical,
                SplitterDistance = 420
            };

            // Sol alt: Araç sınıfları
            Panel sinifUst = new Panel { Dock = DockStyle.Top, Height = 34 };
            Label lblSinif = new Label { Text = "Araç Sınıfları (Kapasite / Ad):", Font = new Font(Font, FontStyle.Bold), AutoSize = true, Location = new Point(6, 8) };
            Button btnSinifYansit = new Button { Text = "Barem & Ring Sütunlarını Güncelle", Size = new Size(210, 26), Location = new Point(195, 4) };
            btnSinifYansit.Click += (s, e) => SinifSutunlariniYenile();
            sinifUst.Controls.Add(lblSinif);
            sinifUst.Controls.Add(btnSinifYansit);
            altBolme.Panel1.Controls.Add(gridSiniflar);
            altBolme.Panel1.Controls.Add(sinifUst);

            // Sağ alt: Tarife tanımları + Hafta sonu / FM kuralları
            SplitContainer sagAlt = new SplitContainer
            {
                Dock = DockStyle.Fill,
                Orientation = Orientation.Vertical,
                SplitterDistance = 360
            };

            Panel tarifeUst = new Panel { Dock = DockStyle.Top, Height = 34 };
            tarifeUst.Controls.Add(new Label
            {
                Text = "Tarife Adları ve Eş Anlamlıları:",
                Font = new Font(Font, FontStyle.Bold),
                AutoSize = true,
                Location = new Point(6, 8)
            });
            sagAlt.Panel1.Controls.Add(gridTarifeTanimlari);
            sagAlt.Panel1.Controls.Add(tarifeUst);

            Panel ozelPanel = new Panel { Dock = DockStyle.Fill, AutoScroll = true };
            int ry = 10;
            ozelPanel.Controls.Add(new Label { Text = "Ek Hesap Kuralları:", Font = new Font(Font, FontStyle.Bold), AutoSize = true, Location = new Point(8, ry) });
            ry += 26;

            SatirKutuEkle(ozelPanel, "Hafta Sonu Km Hizmeti:", txtHaftaSonuKmHizmeti, ref ry);
            SatirKutuEkle(ozelPanel, "Hafta Sonu Tarifesi:", txtHaftaSonuTarifesi, ref ry);
            SatirSayiEkle(ozelPanel, "Hafta Sonu Çarpan:", nudHaftaSonuCarpan, 0.01m, 100m, 2, ref ry);
            SatirSayiEkle(ozelPanel, "Hafta Sonu Bölen:", nudHaftaSonuBolen, 0.01m, 100m, 2, ref ry);
            SatirKutuEkle(ozelPanel, "Fazla Mesai Tarifesi:", txtFazlaMesaiTarifesi, ref ry);
            SatirSayiEkle(ozelPanel, "Fazla Mesai Çarpan:", nudFazlaMesaiCarpan, 0.01m, 100m, 2, ref ry);
            SatirKutuEkle(ozelPanel, "Varsayılan Ekstra Tarife:", txtEkstraTarifesi, ref ry);

            chkBaremAralik.Text = "Ara km değerlerini bir üst barem kademesine yuvarla";
            chkBaremAralik.AutoSize = true;
            chkBaremAralik.Location = new Point(8, ry + 4);
            ozelPanel.Controls.Add(chkBaremAralik);

            sagAlt.Panel2.Controls.Add(ozelPanel);
            altBolme.Panel2.Controls.Add(sagAlt);
            anaBolme.Panel2.Controls.Add(altBolme);

            tab.Controls.Add(anaBolme);
            return tab;
        }

        // ------------------------------------------------------------------ Sekme 3: Takvim & Genel Ayarlar

        private TabPage TakvimVeGenelSekmesi()
        {
            TabPage tab = new TabPage("3. Takvim & Genel Oranlar");

            Panel ust = new Panel { Dock = DockStyle.Top, Height = 175 };
            int x = 12, y = 14;
            x = EtiketEkle(ust, "Varsayılan KDV %:", x, y + 3);
            nudKdv.Minimum = 0;
            nudKdv.Maximum = 100;
            nudKdv.DecimalPlaces = 2;
            nudKdv.SetBounds(x, y, 68, 23);
            ust.Controls.Add(nudKdv);
            x += 82;

            x = EtiketEkle(ust, "Tevkifat:", x, y + 3);
            cmbTevkifat.DropDownStyle = ComboBoxStyle.DropDownList;
            cmbTevkifat.Items.AddRange(new object[] { "Yok", "2/10", "3/10", "4/10", "5/10", "7/10", "9/10", "10/10" });
            cmbTevkifat.SetBounds(x, y, 75, 23);
            ust.Controls.Add(cmbTevkifat);
            x += 90;

            x = EtiketEkle(ust, "Varsayılan İş Günü:", x, y + 3);
            nudVarsayilanGun.Minimum = 0;
            nudVarsayilanGun.Maximum = 31;
            nudVarsayilanGun.DecimalPlaces = 1;
            nudVarsayilanGun.SetBounds(x, y, 68, 23);
            ust.Controls.Add(nudVarsayilanGun);
            x += 82;

            x = EtiketEkle(ust, "Ring İlave Sefer Km:", x, y + 3);
            nudRingIlaveKm.Minimum = 0;
            nudRingIlaveKm.Maximum = 500;
            nudRingIlaveKm.DecimalPlaces = 2;
            nudRingIlaveKm.SetBounds(x, y, 72, 23);
            ust.Controls.Add(nudRingIlaveKm);

            Label lblRing = new Label
            {
                Text = "Sınıf Bazında Ring Km Ücretleri (₺ / km):",
                Font = new Font(Font, FontStyle.Bold),
                AutoSize = true,
                Location = new Point(12, 48)
            };
            ust.Controls.Add(lblRing);

            Panel ringPanel = new Panel { Location = new Point(12, 70), Size = new Size(460, 96) };
            gridRingUcretleri.AllowUserToAddRows = true;
            ringPanel.Controls.Add(gridRingUcretleri);
            ust.Controls.Add(ringPanel);

            int tx = 500;
            ust.Controls.Add(new Label
            {
                Text = "Aylık İş Günü Takvimi Hızlı Doldurma:",
                Font = new Font(Font, FontStyle.Bold),
                AutoSize = true,
                Location = new Point(tx, 70)
            });
            EtiketEkle(ust, "Gün sayısı:", tx, 102);
            nudTopluTakvimGun.Minimum = 0;
            nudTopluTakvimGun.Maximum = 31;
            nudTopluTakvimGun.DecimalPlaces = 1;
            nudTopluTakvimGun.Value = 22;
            nudTopluTakvimGun.SetBounds(tx + 75, 99, 70, 23);
            ust.Controls.Add(nudTopluTakvimGun);
            DugmeEkle(ust, "Tüm Tabloya Uygula", tx + 155, 96, 150, TopluTakvimDoldur);

            Panel takvimBaslik = new Panel { Dock = DockStyle.Top, Height = 26 };
            takvimBaslik.Controls.Add(new Label
            {
                Text = "Aylık İş Günleri Tablosu (1 = Ocak ... 12 = Aralık; hizmet türlerinin 'Takvim Türü' alanı buradaki Tür sütunuyla eşleşir):",
                Font = new Font(Font, FontStyle.Bold),
                AutoSize = true,
                Location = new Point(12, 4)
            });

            tab.Controls.Add(gridTakvim);
            tab.Controls.Add(takvimBaslik);
            tab.Controls.Add(ust);
            return tab;
        }

        // ------------------------------------------------------------------ Sekme 4: Hatlar

        private TabPage HatlarSekmesi()
        {
            TabPage tab = new TabPage("4. Hat Listesi (Fazla Mesai Km)");
            Panel ust = new Panel { Dock = DockStyle.Top, Height = 38 };
            int x = 10;
            x = EtiketEkle(ust, "Fazla mesai kayıtlarında yalnızca Hat No girildiğinde km değeri bu tablodan bulunur.", x, 10);
            x += 16;
            x = DugmeEkle(ust, "Dosyadan Hat Listesi Al...", x, 5, 180, DosyadanHatAl);
            DugmeEkle(ust, "Seçili Satırı Sil", x, 5, 125, () => SeciliSatiriSil(gridHatlar));

            tab.Controls.Add(gridHatlar);
            tab.Controls.Add(ust);
            return tab;
        }

        // ------------------------------------------------------------------ Sekme 5: GPS Ekranı (Form1)

        private TabPage GpsEkraniSekmesi()
        {
            TabPage tab = new TabPage("5. GPS Ekranı (1 Tek & Fiyat Listesi)");
            SplitContainer bolme = new SplitContainer
            {
                Dock = DockStyle.Fill,
                Orientation = Orientation.Horizontal,
                SplitterDistance = 220
            };

            // Üst: Vardiya Kodu -> Fiyat listesi eşleştirmeleri + dosya yolu
            SplitContainer ustBolme = new SplitContainer
            {
                Dock = DockStyle.Fill,
                Orientation = Orientation.Vertical,
                SplitterDistance = 540
            };

            Panel vkBaslik = new Panel { Dock = DockStyle.Top, Height = 28 };
            vkBaslik.Controls.Add(new Label
            {
                Text = "Vardiya Grubu Kodu → Servis Tipi ve Km Eşleştirmesi (N, V1, V2, V3, 19F...):",
                Font = new Font(Font, FontStyle.Bold),
                AutoSize = true,
                Location = new Point(6, 6)
            });
            ustBolme.Panel1.Controls.Add(gridVardiyaKodlari);
            ustBolme.Panel1.Controls.Add(vkBaslik);

            Panel ayarPanel = new Panel { Dock = DockStyle.Fill };
            int y = 10;
            EtiketEkle(ayarPanel, "Boş Sefer Satır Anahtarı:", 10, y + 3);
            txtBosSeferAnahtar.SetBounds(175, y, 220, 23);
            ayarPanel.Controls.Add(txtBosSeferAnahtar);
            y += 34;

            EtiketEkle(ayarPanel, "FiyatListesi.xlsx Yolu:", 10, y + 3);
            txtFiyatListesiYolu.SetBounds(175, y, 310, 23);
            ayarPanel.Controls.Add(txtFiyatListesiYolu);
            DugmeEkle(ayarPanel, "Gözat...", 492, y - 2, 80, FiyatListesiGozat);
            y += 36;

            int bx = 10;
            bx = DugmeEkle(ayarPanel, "FiyatListesi.xlsx'ten Oku", bx, y, 175, FiyatListesiDosyadanOku);
            bx = DugmeEkle(ayarPanel, "FiyatListesi.xlsx'e Kaydet", bx, y, 180, FiyatListesiDosyayaYaz);
            y += 42;

            EtiketEkle(ayarPanel, "Fiyatlara Toplu Zam %:", 10, y + 3);
            nudGpsZam.Minimum = -90;
            nudGpsZam.Maximum = 500;
            nudGpsZam.DecimalPlaces = 2;
            nudGpsZam.Value = 10;
            nudGpsZam.SetBounds(175, y, 75, 23);
            ayarPanel.Controls.Add(nudGpsZam);
            DugmeEkle(ayarPanel, "Uygula", 258, y - 2, 90, GpsFiyatZamUygula);

            ustBolme.Panel2.Controls.Add(ayarPanel);
            bolme.Panel1.Controls.Add(ustBolme);

            // Alt: FiyatListesi satırları
            Panel flBaslik = new Panel { Dock = DockStyle.Top, Height = 28 };
            flBaslik.Controls.Add(new Label
            {
                Text = "GPS Ekranı Fiyat Listesi (Uygulama içinde düzenlenebilir; profille birlikte kaydedilir ve istenirse FiyatListesi.xlsx dosyasına da yazılır):",
                Font = new Font(Font, FontStyle.Bold),
                AutoSize = true,
                Location = new Point(6, 6)
            });
            bolme.Panel2.Controls.Add(gridGpsFiyatlar);
            bolme.Panel2.Controls.Add(flBaslik);

            tab.Controls.Add(bolme);
            return tab;
        }

        // ------------------------------------------------------------------ Sekme 6: Sütun Eşleştirme & SQL

        private TabPage SutunVeSqlSekmesi()
        {
            TabPage tab = new TabPage("6. Sütun Eşleştirme & SQL Sorguları");
            TabControl altSekmeler = new TabControl { Dock = DockStyle.Fill };

            // 6a: SutunEslestirme.txt
            TabPage tabSutun = new TabPage("Sütun ve Tablo Eşleştirme (SutunEslestirme.txt)");
            Label lblSutunBilgi = new Label
            {
                Dock = DockStyle.Top,
                Height = 32,
                Text = "  Farklı sütun veya tablo adlarını kod değiştirmeden burada tanımlayabilirsiniz (Örn: Araclar.Plaka = PLATE, ARAC_PLAKA). Kaydettiğinizde hemen etkinleşir."
            };
            tabSutun.Controls.Add(txtSutunEslestirme);
            tabSutun.Controls.Add(lblSutunBilgi);

            // 6b: HakedisSorgulari.sql
            TabPage tabSql = new TabPage("Hakediş SQL Sorguları (HakedisSorgulari.sql)");
            Label lblSqlBilgi = new Label
            {
                Dock = DockStyle.Top,
                Height = 32,
                Text = "  -- [Araclar], -- [FazlaMesai], -- [Tarifeler] gibi bölümlerin başındaki yorumları kaldırarak kendi SQL tablolarınıza bağlayabilirsiniz."
            };
            tabSql.Controls.Add(txtHakedisSql);
            tabSql.Controls.Add(lblSqlBilgi);

            // 6c: GPS Ekranı SQL sorguları
            TabPage tabGpsSql = new TabPage("GPS Ekranı SQL Sorguları (Form1)");
            Panel gpsSqlUst = new Panel { Dock = DockStyle.Top, Height = 58 };
            EtiketEkle(gpsSqlUst, "Plaka Listesi Sorgusu:", 8, 8);
            txtGpsPlakaSql.SetBounds(150, 5, 860, 23);
            txtGpsPlakaSql.Font = new Font("Consolas", 9F);
            gpsSqlUst.Controls.Add(txtGpsPlakaSql);
            gpsSqlUst.Controls.Add(new Label
            {
                Text = "GPS BaseData CTE Sorgusu (Boş bırakılırsa SQL\\GpsSorgulari.sql veya varsayılan sorgu kullanılır; @BasTarih, @BitTarih, @Plaka parametreleri desteklenir):",
                AutoSize = true,
                Location = new Point(8, 35)
            });
            tabGpsSql.Controls.Add(txtGpsBaseSql);
            tabGpsSql.Controls.Add(gpsSqlUst);

            altSekmeler.TabPages.Add(tabSutun);
            altSekmeler.TabPages.Add(tabSql);
            altSekmeler.TabPages.Add(tabGpsSql);

            tab.Controls.Add(altSekmeler);
            return tab;
        }

        // ------------------------------------------------------------------ Verileri ekrana yükleme / okuma

        private void ProfilListesiniYenile()
        {
            yukleniyor = true;
            cmbProfil.Items.Clear();
            foreach (string ad in ParametreDeposu.ProfilAdlari())
                cmbProfil.Items.Add(ad);
            if (!cmbProfil.Items.Contains(profil.Ad))
                cmbProfil.Items.Add(profil.Ad);
            cmbProfil.SelectedItem = profil.Ad;
            yukleniyor = false;
        }

        private void ProfiliEkranaYukle()
        {
            yukleniyor = true;
            HakedisKurallari k = profil.Kurallar ?? HakedisKurallari.Varsayilan();
            GpsEkraniAyarlari g = profil.GpsAyarlari ?? GpsEkraniAyarlari.Varsayilan();

            chkEksikTamamla.Checked = profil.EksikVerileriProfildenTamamla;
            chkTarifeZorla.Checked = profil.ProfilTarifeleriniZorla;

            // 1. Barem
            dtBarem = VeriTabloDonusturucu.TarifelerTablosu(profil.Baremler, k);
            gridBarem.DataSource = dtBarem;
            TarifeFiltresiniYenile(k);

            // 2. Hizmet türleri
            dtHizmetler = new DataTable("HizmetTurleri");
            dtHizmetler.Columns.Add("Aktif", typeof(bool));
            dtHizmetler.Columns.Add("Kod", typeof(string));
            dtHizmetler.Columns.Add("Tarife", typeof(string));
            dtHizmetler.Columns.Add("Takvim Türü", typeof(string));
            dtHizmetler.Columns.Add("Gün Grubu", typeof(string));
            dtHizmetler.Columns.Add("Özet Sütunu", typeof(string));
            dtHizmetler.Columns.Add("Rapor Grubu", typeof(string));
            dtHizmetler.Columns.Add("Çarpan", typeof(decimal));
            dtHizmetler.Columns.Add("Bölen", typeof(decimal));
            dtHizmetler.Columns.Add("Kısa Kodlar", typeof(string));
            dtHizmetler.Columns.Add("Rapor Tutarına Dahil", typeof(bool));

            foreach (HizmetTuru h in k.HizmetTurleri)
            {
                dtHizmetler.Rows.Add(h.Aktif, h.Kod, h.Tarife, h.TakvimTuru, h.GunGrubu,
                    h.OzetKolonu.ToString(), h.RaporGrubu ?? "", h.Carpan, h.Bolen, h.KisaKodlar ?? "", h.ServisRaporuTutarinaDahil);
            }
            gridHizmetler.DataSource = dtHizmetler;

            // 2b. Araç sınıfları
            dtSiniflar = new DataTable("AracSiniflari");
            dtSiniflar.Columns.Add("Kapasite", typeof(int));
            dtSiniflar.Columns.Add("Ad", typeof(string));
            dtSiniflar.Columns.Add("Anahtar Kelimeler", typeof(string));
            foreach (AracSinifiTanimi s in k.AracSiniflari)
                dtSiniflar.Rows.Add(s.Kapasite, s.Ad, s.AnahtarKelimeler);
            gridSiniflar.DataSource = dtSiniflar;

            // 2c. Tarife tanımları
            dtTarifeTanimlari = new DataTable("Tarifeler");
            dtTarifeTanimlari.Columns.Add("Tarife Kodu", typeof(string));
            dtTarifeTanimlari.Columns.Add("Eş Anlamlılar (virgülle)", typeof(string));
            foreach (TarifeTanimi t in k.Tarifeler)
                dtTarifeTanimlari.Rows.Add(t.Kod, t.EsAnlamlilar);
            gridTarifeTanimlari.DataSource = dtTarifeTanimlari;

            txtHaftaSonuKmHizmeti.Text = k.HaftaSonuKmHizmeti;
            txtHaftaSonuTarifesi.Text = k.HaftaSonuTarifesi;
            nudHaftaSonuCarpan.Value = Sinirla(k.HaftaSonuCarpan, nudHaftaSonuCarpan);
            nudHaftaSonuBolen.Value = Sinirla(k.HaftaSonuBolen, nudHaftaSonuBolen);
            txtFazlaMesaiTarifesi.Text = k.FazlaMesaiTarifesi;
            nudFazlaMesaiCarpan.Value = Sinirla(k.FazlaMesaiCarpan, nudFazlaMesaiCarpan);
            txtEkstraTarifesi.Text = k.VarsayilanEkstraTarifesi;
            chkBaremAralik.Checked = k.BaremAralikEslestir;

            // 3. Takvim & Genel Oranlar
            nudKdv.Value = Sinirla(Math.Round(profil.VarsayilanKdvOrani * 100m, 2), nudKdv);
            string tev = profil.VarsayilanTevkifatOrani == 0m ? "Yok" : SonucTablolari.Kesir(profil.VarsayilanTevkifatOrani);
            if (!cmbTevkifat.Items.Contains(tev))
                cmbTevkifat.Items.Add(tev);
            cmbTevkifat.SelectedItem = tev;
            nudVarsayilanGun.Value = Sinirla(profil.VarsayilanIsGunu, nudVarsayilanGun);
            nudRingIlaveKm.Value = Sinirla(profil.RingIlaveSeferKm, nudRingIlaveKm);

            dtRingUcretleri = new DataTable("RingUcretleri");
            dtRingUcretleri.Columns.Add("Araç Sınıfı", typeof(int));
            dtRingUcretleri.Columns.Add("Sınıf Adı", typeof(string));
            dtRingUcretleri.Columns.Add("Km Ücreti (₺)", typeof(decimal));
            foreach (int sinif in VeriTabloDonusturucu.SinifKapasiteleri(k, profil.Baremler, profil.RingKmUcretleri))
            {
                decimal ucret;
                profil.RingKmUcretleri.TryGetValue(sinif, out ucret);
                dtRingUcretleri.Rows.Add(sinif, AracSiniflari.Ad(sinif, k.AracSiniflari), ucret);
            }
            gridRingUcretleri.DataSource = dtRingUcretleri;

            dtTakvim = VeriTabloDonusturucu.TakvimTablosu(profil.Takvim, k);
            gridTakvim.DataSource = dtTakvim;

            // 4. Hatlar
            dtHatlar = VeriTabloDonusturucu.HatlarTablosu(profil.Hatlar);
            gridHatlar.DataSource = dtHatlar;

            // 5. GPS Ekranı
            dtVardiyaKodlari = new DataTable("VardiyaKodlari");
            dtVardiyaKodlari.Columns.Add("Vardiya Kodu", typeof(string));
            dtVardiyaKodlari.Columns.Add("Servis Tipi", typeof(string));
            dtVardiyaKodlari.Columns.Add("Kilometre", typeof(string));
            foreach (VardiyaKodEslestirme v in g.VardiyaKodlari)
                dtVardiyaKodlari.Rows.Add(v.VardiyaKodu, v.ServisTipi, v.Kilometre);
            gridVardiyaKodlari.DataSource = dtVardiyaKodlari;

            txtBosSeferAnahtar.Text = g.BosSeferAnahtari;
            txtFiyatListesiYolu.Text = g.FiyatListesiYolu;
            txtGpsPlakaSql.Text = g.PlakaSorgusu;
            txtGpsBaseSql.Text = g.BaseQuery ?? "";

            dtGpsFiyatlar = new DataTable("GpsFiyatListesi");
            dtGpsFiyatlar.Columns.Add("Servis Tipi", typeof(string));
            dtGpsFiyatlar.Columns.Add("Kilometre", typeof(string));
            dtGpsFiyatlar.Columns.Add("Minibüs", typeof(decimal));
            dtGpsFiyatlar.Columns.Add("Midibüs", typeof(decimal));
            dtGpsFiyatlar.Columns.Add("Otobüs", typeof(decimal));

            List<GpsFiyatSatiri> gpsSatirlari = g.FiyatSatirlari != null && g.FiyatSatirlari.Count > 0
                ? g.FiyatSatirlari
                : VarsayilanDosyadanGpsFiyatlariniBul(g.FiyatListesiYolu);
            foreach (GpsFiyatSatiri s in gpsSatirlari)
                dtGpsFiyatlar.Rows.Add(s.ServisTipi, s.Kilometre, s.MinibusFiyat, s.MidibusFiyat, s.OtobusFiyat);
            gridGpsFiyatlar.DataSource = dtGpsFiyatlar;

            yukleniyor = false;
            Durum("Aktif profil yüklendi: \"" + profil.Ad + "\" (" + profil.Baremler.Count + " barem satırı, " + k.HizmetTurleri.Count + " hizmet türü).");
        }

        private List<GpsFiyatSatiri> VarsayilanDosyadanGpsFiyatlariniBul(string kayitliYol)
        {
            string[] adaylar =
            {
                kayitliYol,
                Path.Combine(Application.StartupPath, "FiyatListesi.xlsx")
            };
            foreach (string a in adaylar)
            {
                if (!string.IsNullOrWhiteSpace(a) && File.Exists(a))
                    return ParametreDeposu.FiyatListesiExcelOku(a);
            }
            return new List<GpsFiyatSatiri>();
        }

        private void DosyaMetinleriniYukle()
        {
            try
            {
                txtSutunEslestirme.Text = ParametreDeposu.SutunEslestirmeMetniniOku(Application.StartupPath)
                    .Replace("\r\n", "\n").Replace("\n", Environment.NewLine);
            }
            catch
            {
            }

            try
            {
                string sqlYolu = BaglantiYoneticisi.SorguDosyasi(Application.StartupPath);
                if (File.Exists(sqlYolu))
                    txtHakedisSql.Text = File.ReadAllText(sqlYolu, Encoding.UTF8).Replace("\r\n", "\n").Replace("\n", Environment.NewLine);
                else
                    txtHakedisSql.Text = SablonOlusturucu.SqlOrnegi.Replace("\r\n", "\n").Replace("\n", Environment.NewLine);
            }
            catch
            {
            }
        }

        private void EkrandanProfileOku()
        {
            TumIzgaralariOnayla();

            profil.EksikVerileriProfildenTamamla = chkEksikTamamla.Checked;
            profil.ProfilTarifeleriniZorla = chkTarifeZorla.Checked;

            HakedisKurallari k = new HakedisKurallari
            {
                HaftaSonuKmHizmeti = txtHaftaSonuKmHizmeti.Text.Trim(),
                HaftaSonuTarifesi = txtHaftaSonuTarifesi.Text.Trim(),
                HaftaSonuCarpan = nudHaftaSonuCarpan.Value,
                HaftaSonuBolen = nudHaftaSonuBolen.Value <= 0m ? 1m : nudHaftaSonuBolen.Value,
                FazlaMesaiTarifesi = txtFazlaMesaiTarifesi.Text.Trim(),
                FazlaMesaiCarpan = nudFazlaMesaiCarpan.Value,
                VarsayilanEkstraTarifesi = txtEkstraTarifesi.Text.Trim(),
                BaremAralikEslestir = chkBaremAralik.Checked
            };

            foreach (DataRow r in dtSiniflar.Rows)
            {
                if (r.RowState == DataRowState.Deleted) continue;
                int? kap = MetinYardimcisi.TamSayi(r["Kapasite"]);
                if (kap.HasValue && kap.Value > 0)
                    k.AracSiniflari.Add(new AracSinifiTanimi(kap.Value, MetinYardimcisi.Metin(r["Ad"]), MetinYardimcisi.Metin(r["Anahtar Kelimeler"])));
            }
            if (k.AracSiniflari.Count == 0)
                k.AracSiniflari = AracSiniflari.Varsayilanlar();

            foreach (DataRow r in dtTarifeTanimlari.Rows)
            {
                if (r.RowState == DataRowState.Deleted) continue;
                string kod = MetinYardimcisi.Metin(r["Tarife Kodu"]);
                if (kod.Length > 0)
                    k.Tarifeler.Add(new TarifeTanimi(kod.ToUpperInvariant(), MetinYardimcisi.Metin(r["Eş Anlamlılar (virgülle)"])));
            }
            if (k.Tarifeler.Count == 0)
                k.Tarifeler = Tarifeler.Varsayilanlar();

            foreach (DataRow r in dtHizmetler.Rows)
            {
                if (r.RowState == DataRowState.Deleted) continue;
                string kod = MetinYardimcisi.Metin(r["Kod"]);
                if (kod.Length == 0) continue;

                OzetKolonu ozet;
                if (!Enum.TryParse(MetinYardimcisi.Metin(r["Özet Sütunu"]), true, out ozet))
                    ozet = OzetKolonu.Normal;

                string rg = MetinYardimcisi.Metin(r["Rapor Grubu"]);
                decimal carpan = MetinYardimcisi.Sayi(r["Çarpan"]) ?? 1m;
                decimal bolen = MetinYardimcisi.Sayi(r["Bölen"]) ?? 2m;
                bool aktif = r["Aktif"] != DBNull.Value && Convert.ToBoolean(r["Aktif"]);
                bool raporaDahil = r["Rapor Tutarına Dahil"] == DBNull.Value || Convert.ToBoolean(r["Rapor Tutarına Dahil"]);

                k.HizmetTurleri.Add(new HizmetTuru
                {
                    Aktif = aktif,
                    Kod = kod.ToUpperInvariant(),
                    Tarife = Tarifeler.Standart(MetinYardimcisi.Metin(r["Tarife"]), k.Tarifeler),
                    TakvimTuru = MetinYardimcisi.Metin(r["Takvim Türü"]).ToUpperInvariant(),
                    GunGrubu = MetinYardimcisi.Metin(r["Gün Grubu"]).ToUpperInvariant(),
                    OzetKolonu = ozet,
                    RaporGrubu = rg.Length == 0 ? null : rg,
                    Carpan = carpan,
                    Bolen = bolen <= 0m ? 1m : bolen,
                    KisaKodlar = MetinYardimcisi.Metin(r["Kısa Kodlar"]),
                    ServisRaporuTutarinaDahil = raporaDahil
                });
            }
            if (k.HizmetTurleri.Count == 0)
                k.HizmetTurleri = HizmetTurleri.Varsayilanlar();

            profil.Kurallar = k;
            profil.Baremler = VeriTabloDonusturucu.TablodanTarifeleriOku(dtBarem, k);
            profil.Takvim = VeriTabloDonusturucu.TablodanTakvimOku(dtTakvim);
            profil.Hatlar = VeriTabloDonusturucu.TablodanHatlariOku(dtHatlar);

            profil.VarsayilanKdvOrani = nudKdv.Value / 100m;
            string tev = Convert.ToString(cmbTevkifat.SelectedItem, CultureInfo.InvariantCulture);
            profil.VarsayilanTevkifatOrani = tev == "Yok" ? 0m : (HakedisTabloEslestirici.Oran(tev) ?? 0.50m);
            profil.VarsayilanIsGunu = nudVarsayilanGun.Value;
            profil.RingIlaveSeferKm = nudRingIlaveKm.Value;

            profil.RingKmUcretleri.Clear();
            foreach (DataRow r in dtRingUcretleri.Rows)
            {
                if (r.RowState == DataRowState.Deleted) continue;
                int? sinif = MetinYardimcisi.TamSayi(r["Araç Sınıfı"]);
                decimal? ucret = MetinYardimcisi.Sayi(r["Km Ücreti (₺)"]);
                if (sinif.HasValue && sinif.Value > 0 && ucret.HasValue)
                    profil.RingKmUcretleri[sinif.Value] = ucret.Value;
            }

            GpsEkraniAyarlari g = new GpsEkraniAyarlari
            {
                BosSeferAnahtari = txtBosSeferAnahtar.Text.Trim(),
                FiyatListesiYolu = txtFiyatListesiYolu.Text.Trim(),
                PlakaSorgusu = txtGpsPlakaSql.Text.Trim(),
                BaseQuery = txtGpsBaseSql.Text
            };
            foreach (DataRow r in dtVardiyaKodlari.Rows)
            {
                if (r.RowState == DataRowState.Deleted) continue;
                string vKod = MetinYardimcisi.Metin(r["Vardiya Kodu"]);
                if (vKod.Length == 0) continue;
                g.VardiyaKodlari.Add(new VardiyaKodEslestirme
                {
                    VardiyaKodu = vKod,
                    ServisTipi = MetinYardimcisi.Metin(r["Servis Tipi"]),
                    Kilometre = MetinYardimcisi.Metin(r["Kilometre"])
                });
            }
            foreach (DataRow r in dtGpsFiyatlar.Rows)
            {
                if (r.RowState == DataRowState.Deleted) continue;
                string sTip = MetinYardimcisi.Metin(r["Servis Tipi"]);
                if (sTip.Length == 0) continue;
                g.FiyatSatirlari.Add(new GpsFiyatSatiri
                {
                    ServisTipi = sTip,
                    Kilometre = MetinYardimcisi.Metin(r["Kilometre"]),
                    MinibusFiyat = MetinYardimcisi.SayiVeyaSifir(r["Minibüs"]),
                    MidibusFiyat = MetinYardimcisi.SayiVeyaSifir(r["Midibüs"]),
                    OtobusFiyat = MetinYardimcisi.SayiVeyaSifir(r["Otobüs"])
                });
            }
            profil.GpsAyarlari = g;
        }

        private void TumIzgaralariOnayla()
        {
            foreach (DataGridView g in new[] { gridBarem, gridHizmetler, gridSiniflar, gridTarifeTanimlari, gridRingUcretleri, gridTakvim, gridHatlar, gridVardiyaKodlari, gridGpsFiyatlar })
            {
                g.EndEdit();
                BindingContext[g.DataSource]?.EndCurrentEdit();
            }
        }

        // ------------------------------------------------------------------ Eylemler

        private void ProfilSecildi()
        {
            if (yukleniyor || cmbProfil.SelectedItem == null)
                return;
            string secilen = cmbProfil.SelectedItem.ToString();
            if (string.Equals(secilen, profil.Ad, StringComparison.OrdinalIgnoreCase))
                return;
            profil = ParametreDeposu.ProfilYukle(secilen);
            ProfiliEkranaYukle();
        }

        private void YeniProfilKaydet()
        {
            string ad = MetinSor(this, "Yeni Profil / Dönem Adı", "Profil adını girin (örn. 2027 Ocak Tarifesi):", profil.Ad + " Kopya");
            if (string.IsNullOrWhiteSpace(ad))
                return;
            EkrandanProfileOku();
            profil.Ad = ad.Trim();
            ParametreDeposu.ProfilKaydet(profil);
            ProfilListesiniYenile();
            Durum("Profil kaydedildi: \"" + profil.Ad + "\"");
        }

        private void SeciliProfiliSil()
        {
            if (string.Equals(profil.Ad, ParametreDeposu.VarsayilanProfilAdi, StringComparison.OrdinalIgnoreCase))
            {
                MessageBox.Show(this, "Varsayılan profil silinemez; isterseniz \"Varsayılana Sıfırla\" düğmesini kullanabilirsiniz.", "Profil", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (MessageBox.Show(this, "\"" + profil.Ad + "\" profili silinsin mi?", "Profil Sil", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                return;

            ParametreDeposu.ProfilSil(profil.Ad);
            profil = ParametreDeposu.ProfilYukle(ParametreDeposu.VarsayilanProfilAdi);
            ProfilListesiniYenile();
            ProfiliEkranaYukle();
        }

        private void VarsayilanaSifirla()
        {
            if (MessageBox.Show(this, "Bu profildeki tüm tarife, hizmet türü, sınıf ve takvim ayarları fabrika varsayılanlarına döndürülsün mü?",
                    "Varsayılana Sıfırla", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes)
                return;
            string mevcutAd = profil.Ad;
            profil = HakedisProfili.Varsayilan();
            profil.Ad = mevcutAd;
            ProfiliEkranaYukle();
            Durum("Ayarlar varsayılan değerlere sıfırlandı (kalıcı olması için \"Kaydet ve Uygula\"ya basın).");
        }

        private void DosyadanProfilAl()
        {
            using (OpenFileDialog d = new OpenFileDialog())
            {
                d.Title = "Profil veya Tarife/Ayar Dosyası Seçin";
                d.Filter = "Profil ve Veri Dosyaları|*.xml;*.xlsx;*.xlsm;*.json|Profil XML|*.xml|Excel|*.xlsx;*.xlsm|JSON|*.json";
                if (d.ShowDialog(this) != DialogResult.OK)
                    return;
                try
                {
                    HakedisProfili yuklenen = ParametreDeposu.DosyadanYukle(d.FileName);
                    yuklenen.Ad = profil.Ad;
                    profil = yuklenen;
                    ProfiliEkranaYukle();
                    Durum("Dosyadan içe aktarıldı: " + Path.GetFileName(d.FileName));
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, "Dosya okunamadı: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void DosyayaProfilVer()
        {
            using (SaveFileDialog d = new SaveFileDialog())
            {
                d.Title = "Profili Dışa Aktar";
                d.Filter = "Profil XML Dosyası|*.xml|Excel Şablonu (Tarife/Takvim/Hat/Ayar)|*.xlsx";
                d.FileName = "Hakedis_Profil_" + profil.Ad + ".xml";
                if (d.ShowDialog(this) != DialogResult.OK)
                    return;
                try
                {
                    EkrandanProfileOku();
                    ParametreDeposu.DosyayaKaydet(profil, d.FileName);
                    Durum("Profil dışa aktarıldı: " + d.FileName);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, "Dışa aktarılamadı: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void TarifeFiltresiniYenile(HakedisKurallari k)
        {
            cmbZamTarife.Items.Clear();
            cmbZamTarife.Items.Add("TÜM TARİFELER");
            foreach (TarifeTanimi t in k.Tarifeler)
            {
                if (!string.IsNullOrWhiteSpace(t.Kod) && !cmbZamTarife.Items.Contains(t.Kod))
                    cmbZamTarife.Items.Add(t.Kod);
            }
            cmbZamTarife.SelectedIndex = 0;
        }

        private void BaremZamUygula()
        {
            EkrandanProfileOku();
            string secili = cmbZamTarife.SelectedIndex <= 0 ? null : cmbZamTarife.SelectedItem.ToString();
            profil.BaremYuzdeUygula(nudZamYuzde.Value, secili);
            dtBarem = VeriTabloDonusturucu.TarifelerTablosu(profil.Baremler, profil.Kurallar);
            gridBarem.DataSource = dtBarem;
            Durum((secili ?? "Tüm tarifeler") + " için %" + nudZamYuzde.Value.ToString("0.##") + " oranında fiyat güncellemesi uygulandı.");
        }

        private void DosyadanBaremAl()
        {
            using (OpenFileDialog d = new OpenFileDialog())
            {
                d.Title = "Tarife İçeren Excel / CSV / JSON Dosyası Seçin";
                d.Filter = VeriKaynagiFabrikasi.DosyaFiltresi;
                if (d.ShowDialog(this) != DialogResult.OK)
                    return;
                try
                {
                    EkrandanProfileOku();
                    ParametreDeposu.KaynaktanProfileAktar(profil, d.FileName);
                    ProfiliEkranaYukle();
                    Durum("Tarife/takvim/hat verileri aktarıldı: " + Path.GetFileName(d.FileName));
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, "Tarifeler okunamadı: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void BaremiExceleVer()
        {
            using (SaveFileDialog d = new SaveFileDialog())
            {
                d.Filter = "Excel Dosyası|*.xlsx";
                d.FileName = "Tarifeler_" + profil.Ad + ".xlsx";
                if (d.ShowDialog(this) != DialogResult.OK)
                    return;
                try
                {
                    EkrandanProfileOku();
                    DataSet ds = new DataSet();
                    ds.Tables.Add(VeriTabloDonusturucu.TarifelerTablosu(profil.Baremler, profil.Kurallar));
                    VeriTabloDonusturucu.ExceleKaydet(ds, d.FileName);
                    Durum("Tarifeler Excel'e kaydedildi: " + d.FileName);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, "Kaydedilemedi: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void SinifSutunlariniYenile()
        {
            EkrandanProfileOku();
            ProfiliEkranaYukle();
            Durum("Araç sınıfı sütunları Barem ve Ring tablolarına yansıtıldı.");
        }

        private void TopluTakvimDoldur()
        {
            if (dtTakvim == null)
                return;
            foreach (DataRow r in dtTakvim.Rows)
            {
                if (r.RowState == DataRowState.Deleted) continue;
                for (int ay = 1; ay <= 12; ay++)
                    r[ay.ToString(CultureInfo.InvariantCulture)] = nudTopluTakvimGun.Value;
            }
            Durum("Takvimdeki tüm aylara " + nudTopluTakvimGun.Value.ToString("0.##") + " iş günü yazıldı.");
        }

        private void DosyadanHatAl()
        {
            using (OpenFileDialog d = new OpenFileDialog())
            {
                d.Title = "Hat Listesi İçeren Dosya Seçin";
                d.Filter = VeriKaynagiFabrikasi.DosyaFiltresi;
                if (d.ShowDialog(this) != DialogResult.OK)
                    return;
                try
                {
                    HakedisVerisi v = VeriKaynagiFabrikasi.Olustur(d.FileName, SutunEslestirmeAyarlari.Varsayilan()).Oku(System.Threading.CancellationToken.None);
                    if (v.Hatlar.Count == 0)
                    {
                        MessageBox.Show(this, "Seçilen dosyada Hat Listesi tablosu bulunamadı.", "Hat Listesi", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }
                    EkrandanProfileOku();
                    profil.Hatlar = v.Hatlar;
                    dtHatlar = VeriTabloDonusturucu.HatlarTablosu(profil.Hatlar);
                    gridHatlar.DataSource = dtHatlar;
                    Durum(v.Hatlar.Count + " hat aktarıldı.");
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, "Hat listesi okunamadı: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void FiyatListesiGozat()
        {
            using (OpenFileDialog d = new OpenFileDialog())
            {
                d.Filter = "Excel Dosyası (*.xlsx)|*.xlsx";
                d.Title = "FiyatListesi.xlsx Seçin";
                if (d.ShowDialog(this) == DialogResult.OK)
                    txtFiyatListesiYolu.Text = d.FileName;
            }
        }

        private void FiyatListesiDosyadanOku()
        {
            string yol = txtFiyatListesiYolu.Text.Trim();
            if (yol.Length == 0)
                yol = Path.Combine(Application.StartupPath, "FiyatListesi.xlsx");
            if (!File.Exists(yol))
            {
                FiyatListesiGozat();
                yol = txtFiyatListesiYolu.Text.Trim();
            }
            if (yol.Length == 0 || !File.Exists(yol))
                return;

            try
            {
                List<GpsFiyatSatiri> satirlar = ParametreDeposu.FiyatListesiExcelOku(yol);
                dtGpsFiyatlar.Rows.Clear();
                foreach (GpsFiyatSatiri s in satirlar)
                    dtGpsFiyatlar.Rows.Add(s.ServisTipi, s.Kilometre, s.MinibusFiyat, s.MidibusFiyat, s.OtobusFiyat);
                Durum(satirlar.Count + " fiyat satırı okundu: " + yol);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "FiyatListesi okunamadı: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void FiyatListesiDosyayaYaz()
        {
            string yol = txtFiyatListesiYolu.Text.Trim();
            if (yol.Length == 0)
            {
                using (SaveFileDialog d = new SaveFileDialog())
                {
                    d.Filter = "Excel Dosyası (*.xlsx)|*.xlsx";
                    d.FileName = "FiyatListesi.xlsx";
                    if (d.ShowDialog(this) != DialogResult.OK)
                        return;
                    yol = d.FileName;
                    txtFiyatListesiYolu.Text = yol;
                }
            }
            try
            {
                EkrandanProfileOku();
                ParametreDeposu.FiyatListesiExcelKaydet(profil.GpsAyarlari.FiyatSatirlari, yol);
                Durum("Fiyat listesi Excel dosyasına kaydedildi: " + yol);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "Dosyaya yazılamadı: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void GpsFiyatZamUygula()
        {
            TumIzgaralariOnayla();
            decimal carpan = 1m + (nudGpsZam.Value / 100m);
            foreach (DataRow r in dtGpsFiyatlar.Rows)
            {
                if (r.RowState == DataRowState.Deleted) continue;
                foreach (string col in new[] { "Minibüs", "Midibüs", "Otobüs" })
                {
                    decimal mevcut = MetinYardimcisi.SayiVeyaSifir(r[col]);
                    r[col] = Math.Round(mevcut * carpan, 2, MidpointRounding.AwayFromZero);
                }
            }
            Durum("GPS fiyat listesine %" + nudGpsZam.Value.ToString("0.##") + " güncelleme uygulandı.");
        }

        private void KaydetVeKapat()
        {
            try
            {
                EkrandanProfileOku();
                ParametreDeposu.AktifProfiliAyarla(profil, true);
                ParametreDeposu.SutunEslestirmeMetniniKaydet(txtSutunEslestirme.Text);

                try
                {
                    string sqlYol = BaglantiYoneticisi.SorguDosyasi(Application.StartupPath);
                    string sqlKlasor = Path.GetDirectoryName(sqlYol);
                    if (!string.IsNullOrEmpty(sqlKlasor))
                        Directory.CreateDirectory(sqlKlasor);
                    File.WriteAllText(sqlYol, txtHakedisSql.Text, new UTF8Encoding(true));
                }
                catch
                {
                    // Program Files altında yazma izni yoksa AppData altına kaydeder
                    string yedekSql = Path.Combine(BaglantiYoneticisi.AyarKlasoru, "HakedisSorgulari.sql");
                    File.WriteAllText(yedekSql, txtHakedisSql.Text, new UTF8Encoding(true));
                    BaglantiYoneticisi.Kaydet(BaglantiYoneticisi.BaglantiCumlesi(), yedekSql);
                }

                // FiyatListesi.xlsx varsa ve izin varsa güncel fiyatları oraya da senkronla
                if (!string.IsNullOrWhiteSpace(profil.GpsAyarlari.FiyatListesiYolu) && File.Exists(profil.GpsAyarlari.FiyatListesiYolu)
                    && profil.GpsAyarlari.FiyatSatirlari.Count > 0)
                {
                    try { ParametreDeposu.FiyatListesiExcelKaydet(profil.GpsAyarlari.FiyatSatirlari, profil.GpsAyarlari.FiyatListesiYolu); }
                    catch { }
                }

                DialogResult = DialogResult.OK;
                Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "Ayarlar kaydedilirken hata oluştu:\n\n" + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // ------------------------------------------------------------------ Yardımcılar

        private static void SeciliSatiriSil(DataGridView g)
        {
            if (g.CurrentRow != null && !g.CurrentRow.IsNewRow)
                g.Rows.Remove(g.CurrentRow);
        }

        private static decimal Sinirla(decimal d, NumericUpDown nud)
        {
            return Math.Max(nud.Minimum, Math.Min(nud.Maximum, d));
        }

        private void Durum(string metin)
        {
            lblDurum.Text = metin;
        }

        private static int EtiketEkle(Control ust, string metin, int x, int y)
        {
            Label l = new Label { Text = metin, AutoSize = true, Location = new Point(x, y) };
            ust.Controls.Add(l);
            return x + TextRenderer.MeasureText(metin, l.Font).Width + 4;
        }

        private static int DugmeEkle(Control ust, string metin, int x, int y, int genislik, Action tik)
        {
            Button b = new Button { Text = metin };
            b.SetBounds(x, y, genislik, 28);
            b.Click += (s, e) => tik();
            ust.Controls.Add(b);
            return x + genislik + 6;
        }

        private static void SatirKutuEkle(Control panel, string etiket, TextBox kutu, ref int y)
        {
            panel.Controls.Add(new Label { Text = etiket, AutoSize = true, Location = new Point(8, y + 3) });
            kutu.SetBounds(175, y, 165, 23);
            panel.Controls.Add(kutu);
            y += 28;
        }

        private static void SatirSayiEkle(Control panel, string etiket, NumericUpDown kutu, decimal min, decimal max, int ondalik, ref int y)
        {
            panel.Controls.Add(new Label { Text = etiket, AutoSize = true, Location = new Point(8, y + 3) });
            kutu.Minimum = min;
            kutu.Maximum = max;
            kutu.DecimalPlaces = ondalik;
            kutu.Value = Math.Max(min, 1m);
            kutu.SetBounds(175, y, 90, 23);
            panel.Controls.Add(kutu);
            y += 28;
        }

        public static string MetinSor(IWin32Window sahip, string baslik, string soru, string varsayilan)
        {
            using (Form f = new Form())
            {
                f.Text = baslik;
                f.FormBorderStyle = FormBorderStyle.FixedDialog;
                f.StartPosition = FormStartPosition.CenterParent;
                f.MaximizeBox = false;
                f.MinimizeBox = false;
                f.ClientSize = new Size(400, 130);
                f.Font = new Font("Segoe UI", 9F);

                Label l = new Label { Text = soru, AutoSize = true, Location = new Point(12, 14) };
                TextBox t = new TextBox { Text = varsayilan ?? "", Location = new Point(12, 40), Width = 374 };
                Button ok = new Button { Text = "Tamam", DialogResult = DialogResult.OK, Location = new Point(216, 84), Size = new Size(82, 30) };
                Button iptal = new Button { Text = "Vazgeç", DialogResult = DialogResult.Cancel, Location = new Point(304, 84), Size = new Size(82, 30) };

                f.Controls.AddRange(new Control[] { l, t, ok, iptal });
                f.AcceptButton = ok;
                f.CancelButton = iptal;
                return f.ShowDialog(sahip) == DialogResult.OK ? t.Text.Trim() : null;
            }
        }
    }
}
