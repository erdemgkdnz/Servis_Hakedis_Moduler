using System;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace Servis_Hakedis_Uygulamasi
{
    /// <summary>
    /// Hakediş hesabına giren TÜM veri tablolarını (Araçlar, Tarifeler, Takvim, Ayarlar, Hatlar, Ring,
    /// Fazla Mesai, Ekstra, Ek Kalemler/Kesinti, Çalışma Günleri) uygulama içinden doğrudan görüntüleme,
    /// satır ekleme/silme/değiştirme, Excel veya JSON olarak kaydetme ve anında yeniden hesaplatma ekranı.
    /// </summary>
    public class VeriDuzenleyiciForm : Form
    {
        private readonly DataSet veriSeti;
        private readonly List<DataGridView> izgaralar = new List<DataGridView>();
        private readonly TabControl sekmeler = new TabControl();
        private readonly TextBox txtAra = new TextBox();
        private readonly Label lblDurum = new Label();
        private readonly string onayMetni;

        public DataSet DuzenlenenVeriSeti
        {
            get { return veriSeti; }
        }

        public VeriDuzenleyiciForm(HakedisVerisi baslangicVerisi, string kaynakBilgisi)
            : this(baslangicVerisi, kaynakBilgisi, null)
        {
        }

        /// <param name="onayMetni">Onay düğmesinin yazısı (örn. yönetici panelinde "Kaydet"); null ise "Değişiklikleri Uygula ve Hesapla"</param>
        public VeriDuzenleyiciForm(HakedisVerisi baslangicVerisi, string kaynakBilgisi, string onayMetni)
        {
            this.onayMetni = onayMetni;
            Text = "Canlı Veri Düzenleyici — Tüm Hakediş Tabloları" + (string.IsNullOrEmpty(kaynakBilgisi) ? "" : " (" + kaynakBilgisi + ")");
            Font = new Font("Segoe UI", 9F);
            ClientSize = new Size(1260, 720);
            MinimumSize = new Size(960, 560);
            StartPosition = FormStartPosition.CenterParent;

            veriSeti = VeriTabloDonusturucu.VeriSetineCevir(baslangicVerisi ?? ProfilTabanliBosVeri());
            Olustur();
            SayilariGuncelle();
        }

        public static HakedisVerisi ProfilTabanliBosVeri()
        {
            HakedisVerisi v = new HakedisVerisi();
            HakedisProfili p = ParametreDeposu.AktifProfil;
            v.Ayarlar.KdvOrani = p.VarsayilanKdvOrani;
            v.Ayarlar.TevkifatOrani = p.VarsayilanTevkifatOrani;
            v.Ayarlar.RingIlaveSeferKm = p.RingIlaveSeferKm;
            v.Ayarlar.VarsayilanIsGunu = p.VarsayilanIsGunu;
            v.Ayarlar.Kurallar = p.Kurallar.Kopya();
            foreach (KeyValuePair<int, decimal> r in p.RingKmUcretleri)
                v.Ayarlar.RingKmUcretleri[r.Key] = r.Value;
            foreach (BaremSatiri b in p.Baremler)
                v.Baremler.Add(b.Kopya());
            foreach (TakvimGunu t in p.Takvim)
                v.Takvim.Add(t.Kopya());
            foreach (Hat h in p.Hatlar)
                v.Hatlar.Add(h.Kopya());
            return v;
        }

        private void Olustur()
        {
            Panel ust = new Panel { Dock = DockStyle.Top, Height = 80, BackColor = Color.FromArgb(240, 244, 250) };
            int x = 12;
            Label lblAra = new Label { Text = "Aktif sekmede ara:", AutoSize = true, Location = new Point(x, 13) };
            ust.Controls.Add(lblAra);
            x += 118;

            txtAra.SetBounds(x, 10, 210, 23);
            txtAra.TextChanged += (s, e) => Filtrele();
            ust.Controls.Add(txtAra);
            x += 224;

            x = Dugme(ust, "Sekmeyi Temizle", x, 8, 125, AktifSekmeyiTemizle);
            x += 12;
            x = Dugme(ust, "Excel Olarak Kaydet (.xlsx)...", x, 8, 190, ExceleKaydet);
            x = Dugme(ust, "JSON Olarak Kaydet (.json)...", x, 8, 190, JsonKaydet);

            // 2. satır: kayıt (satır) bazında form ile ekleme / düzenleme / silme
            x = 12;
            x = Dugme(ust, "Yeni Kayıt Ekle...", x, 44, 140, YeniKayitEkle);
            x = Dugme(ust, "Seçili Kaydı Düzenle...", x, 44, 165, SeciliKaydiDuzenle);
            x = Dugme(ust, "Seçili Kaydı Sil", x, 44, 125, SeciliSatiriSil);
            Label lblIpucu = new Label
            {
                Text = "İpucu: Bir satıra çift tıklayarak kaydı form ekranında düzenleyebilir veya hücreleri doğrudan değiştirebilirsiniz.",
                AutoSize = true,
                ForeColor = Color.DimGray,
                Location = new Point(x + 8, 51)
            };
            ust.Controls.Add(lblIpucu);

            // Sıralama: en sık düzenlenen Araçlar sekmesi ilk sırada açılsın
            string[] sira = { "Araclar", "Tarifeler", "Takvim", "Ayarlar", "Hatlar", "Ring", "Fazla Mesai", "Ekstra", "Ek Kalemler", "Calisma Gunleri" };
            foreach (string ad in sira)
            {
                if (veriSeti.Tables.Contains(ad))
                    SekmeEkle(veriSeti.Tables[ad]);
            }
            foreach (DataTable dt in veriSeti.Tables)
            {
                if (Array.IndexOf(sira, dt.TableName) < 0)
                    SekmeEkle(dt);
            }

            sekmeler.Dock = DockStyle.Fill;
            sekmeler.SelectedIndexChanged += (s, e) => Filtrele();

            Panel alt = new Panel { Dock = DockStyle.Bottom, Height = 46, BackColor = Color.FromArgb(240, 244, 250) };
            lblDurum.SetBounds(12, 13, 820, 22);
            lblDurum.ForeColor = Color.FromArgb(40, 70, 110);
            alt.Controls.Add(lblDurum);

            Button btnUygula = new Button
            {
                Text = string.IsNullOrEmpty(onayMetni) ? "Değişiklikleri Uygula ve Hesapla" : onayMetni,
                BackColor = Color.FromArgb(50, 185, 60),
                ForeColor = Color.White,
                Font = new Font(Font, FontStyle.Bold),
                Anchor = AnchorStyles.Top | AnchorStyles.Right
            };
            btnUygula.SetBounds(ClientSize.Width - 365, 7, 240, 32);
            btnUygula.Click += (s, e) => OnaylaVeKapat();
            alt.Controls.Add(btnUygula);

            Button btnKapat = new Button
            {
                Text = "Vazgeç",
                DialogResult = DialogResult.Cancel,
                Anchor = AnchorStyles.Top | AnchorStyles.Right
            };
            btnKapat.SetBounds(ClientSize.Width - 115, 7, 100, 32);
            alt.Controls.Add(btnKapat);
            CancelButton = btnKapat;

            Controls.Add(sekmeler);
            Controls.Add(alt);
            Controls.Add(ust);
        }

        private void SekmeEkle(DataTable dt)
        {
            TabPage sayfa = new TabPage(dt.TableName);
            sayfa.Tag = dt;

            DataGridView g = new DataGridView
            {
                Dock = DockStyle.Fill,
                AllowUserToAddRows = true,
                AllowUserToDeleteRows = true,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.DisplayedCells,
                RowHeadersWidth = 28,
                BackgroundColor = SystemColors.Window
            };
            g.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(245, 248, 252);
            g.DataError += (s, e) => { e.ThrowException = false; };
            g.DataSource = new DataView(dt);
            g.RowsAdded += (s, e) => SayilariGuncelle();
            g.RowsRemoved += (s, e) => SayilariGuncelle();
            g.CellDoubleClick += (s, e) =>
            {
                if (e.RowIndex >= 0)
                    SeciliKaydiDuzenle();
            };
            g.UserDeletingRow += (s, e) =>
            {
                if (MessageBox.Show(this, "Seçili satır silinsin mi?", "Satırı Sil", MessageBoxButtons.YesNo,
                        MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
                    e.Cancel = true;
            };

            izgaralar.Add(g);
            sayfa.Controls.Add(g);
            sekmeler.TabPages.Add(sayfa);
        }

        private DataGridView AktifIzgara()
        {
            if (sekmeler.SelectedTab == null || sekmeler.SelectedTab.Controls.Count == 0)
                return null;
            return sekmeler.SelectedTab.Controls[0] as DataGridView;
        }

        private void Filtrele()
        {
            DataGridView g = AktifIzgara();
            if (g == null)
                return;
            DataView dv = g.DataSource as DataView;
            if (dv == null)
                return;

            string aranan = txtAra.Text.Trim().Replace("'", "''").Replace("[", "[[]").Replace("*", "[*]").Replace("%", "[%]");
            if (aranan.Length == 0)
            {
                dv.RowFilter = "";
                return;
            }

            List<string> kosullar = new List<string>();
            foreach (DataColumn c in dv.Table.Columns)
                kosullar.Add("CONVERT([" + c.ColumnName + "], 'System.String') LIKE '%" + aranan + "%'");
            dv.RowFilter = string.Join(" OR ", kosullar);
        }

        private void SeciliSatiriSil()
        {
            DataGridView g = AktifIzgara();
            if (g == null || g.CurrentRow == null || g.CurrentRow.IsNewRow)
                return;
            if (MessageBox.Show(this, "Seçili kayıt silinsin mi?", "Kaydı Sil", MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
                return;
            g.Rows.Remove(g.CurrentRow);
            SayilariGuncelle();
        }

        private DataTable AktifTablo()
        {
            return sekmeler.SelectedTab == null ? null : sekmeler.SelectedTab.Tag as DataTable;
        }

        /// <summary>Aktif sekmenin tablosuna form ekranıyla yeni kayıt ekler.</summary>
        private void YeniKayitEkle()
        {
            DataTable dt = AktifTablo();
            DataGridView g = AktifIzgara();
            if (dt == null || g == null)
                return;
            g.EndEdit();
            using (KayitDuzenleForm f = new KayitDuzenleForm(dt, null))
                f.ShowDialog(this);
            g.Refresh();
            SayilariGuncelle();
        }

        /// <summary>Seçili satırı form ekranında düzenler (çift tıklama da buraya gelir).</summary>
        private void SeciliKaydiDuzenle()
        {
            DataTable dt = AktifTablo();
            DataGridView g = AktifIzgara();
            if (dt == null || g == null)
                return;
            g.EndEdit();
            if (g.CurrentRow == null || g.CurrentRow.IsNewRow)
            {
                YeniKayitEkle();
                return;
            }
            DataRowView drv = g.CurrentRow.DataBoundItem as DataRowView;
            if (drv == null)
                return;
            drv.EndEdit();
            using (KayitDuzenleForm f = new KayitDuzenleForm(dt, drv.Row))
                f.ShowDialog(this);
            g.Refresh();
            SayilariGuncelle();
        }

        private void AktifSekmeyiTemizle()
        {
            if (sekmeler.SelectedTab == null)
                return;
            DataTable dt = sekmeler.SelectedTab.Tag as DataTable;
            if (dt == null)
                return;
            if (MessageBox.Show(this, "\"" + dt.TableName + "\" tablosundaki tüm satırlar temizlensin mi?",
                    "Tabloyu Temizle", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes)
                return;
            dt.Rows.Clear();
            SayilariGuncelle();
        }

        private void TumDuzenlemeleriBitir()
        {
            foreach (DataGridView g in izgaralar)
            {
                g.EndEdit();
                BindingContext[g.DataSource]?.EndCurrentEdit();
                DataView dv = g.DataSource as DataView;
                if (dv != null)
                    dv.RowFilter = "";
            }
        }

        private void ExceleKaydet()
        {
            TumDuzenlemeleriBitir();
            using (SaveFileDialog d = new SaveFileDialog())
            {
                d.Filter = "Excel Dosyası (*.xlsx)|*.xlsx";
                d.FileName = "Hakedis_Duzenlenen_Veri.xlsx";
                if (d.ShowDialog(this) != DialogResult.OK)
                    return;
                try
                {
                    VeriTabloDonusturucu.ExceleKaydet(veriSeti, d.FileName);
                    lblDurum.Text = "Tüm tablolar Excel dosyasına kaydedildi: " + d.FileName;
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, "Excel kaydedilemedi: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void JsonKaydet()
        {
            TumDuzenlemeleriBitir();
            using (SaveFileDialog d = new SaveFileDialog())
            {
                d.Filter = "JSON Dosyası (*.json)|*.json";
                d.FileName = "Hakedis_Duzenlenen_Veri.json";
                if (d.ShowDialog(this) != DialogResult.OK)
                    return;
                try
                {
                    VeriTabloDonusturucu.JsonKaydet(veriSeti, d.FileName);
                    lblDurum.Text = "Tüm tablolar JSON dosyasına kaydedildi: " + d.FileName;
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, "JSON kaydedilemedi: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void OnaylaVeKapat()
        {
            TumDuzenlemeleriBitir();
            // Silinen satırlar veri setinden tamamen çıkarılsın (silinmiş satır okunurken hata vermesin)
            veriSeti.AcceptChanges();
            DialogResult = DialogResult.OK;
            Close();
        }

        private void SayilariGuncelle()
        {
            foreach (TabPage p in sekmeler.TabPages)
            {
                DataTable dt = p.Tag as DataTable;
                if (dt != null)
                    p.Text = dt.TableName + " (" + dt.Rows.Count + ")";
            }
            lblDurum.Text = string.IsNullOrEmpty(onayMetni)
                ? "Tablolardaki tüm hücreleri doğrudan değiştirebilir, yeni satır ekleyebilir, Excel/JSON olarak kaydedebilir veya anında hesaplatabilirsiniz."
                : "Kayıtları ekleyin, değiştirin veya silin; bitirince \"" + onayMetni + "\" düğmesine basın.";
        }

        private static int Dugme(Control ust, string metin, int x, int y, int genislik, Action tik)
        {
            Button b = new Button { Text = metin };
            b.SetBounds(x, y, genislik, 28);
            b.Click += (s, e) => tik();
            ust.Controls.Add(b);
            return x + genislik + 6;
        }
    }
}
