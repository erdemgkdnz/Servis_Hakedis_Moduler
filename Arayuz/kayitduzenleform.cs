using System;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Windows.Forms;

namespace Servis_Hakedis_Uygulamasi
{
    /// <summary>
    /// Tek bir kaydı (satırı) form olarak düzenleme ekranı: her sütun için etiketli bir alan gösterir,
    /// sayı ve tarih alanlarını kaydetmeden önce denetler. Yeni kayıt ekleme, değiştirme ve silme için kullanılır.
    /// Hangi tablo olursa olsun (Araçlar, Tarifeler, Hatlar, Fazla Mesai...) sütunlara göre kendini kurar;
    /// tabloya yeni sütun eklense de kod değişmeden çalışır.
    /// </summary>
    public class KayitDuzenleForm : Form
    {
        private readonly DataTable tablo;
        private DataRow satir;
        private readonly Dictionary<DataColumn, Control> alanlar = new Dictionary<DataColumn, Control>();
        private readonly Label lblHata = new Label();
        private readonly Button btnSil = new Button();
        private readonly Button btnKaydetYeni = new Button();

        /// <summary>Kayıt silindiyse true.</summary>
        public bool Silindi { get; private set; }

        /// <summary>Bu ekranda kaç kayıt eklendi veya değiştirildi.</summary>
        public int KaydedilenSayisi { get; private set; }

        /// <param name="tablo">Kaydın tablosu</param>
        /// <param name="satir">Düzenlenecek satır; yeni kayıt için null</param>
        public KayitDuzenleForm(DataTable tablo, DataRow satir)
        {
            if (tablo == null)
                throw new ArgumentNullException("tablo");
            this.tablo = tablo;
            this.satir = satir;

            Font = new Font("Segoe UI", 9F);
            StartPosition = FormStartPosition.CenterParent;
            MinimizeBox = false;
            ShowInTaskbar = false;
            Olustur();
            AlanlariDoldur();
        }

        private bool YeniKayit
        {
            get { return satir == null; }
        }

        private void Olustur()
        {
            Text = (YeniKayit ? "Yeni Kayıt — " : "Kaydı Düzenle — ") + tablo.TableName;

            TableLayoutPanel izgara = new TableLayoutPanel
            {
                ColumnCount = 2,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Top,
                Padding = new Padding(12, 10, 12, 4)
            };
            izgara.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 190F));
            izgara.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 300F));

            foreach (DataColumn c in tablo.Columns)
            {
                Label l = new Label
                {
                    Text = c.ColumnName + (SayiMi(c) ? " (sayı)" : TarihMi(c) ? " (tarih)" : ""),
                    AutoSize = false,
                    Width = 185,
                    Height = 26,
                    TextAlign = ContentAlignment.MiddleLeft
                };
                Control alan = AlanOlustur(c);
                alan.Width = 290;
                alan.Margin = new Padding(3, 3, 3, 3);
                alanlar[c] = alan;
                izgara.RowCount++;
                izgara.Controls.Add(l);
                izgara.Controls.Add(alan);
            }

            Panel kaydirma = new Panel { Dock = DockStyle.Fill, AutoScroll = true };
            kaydirma.Controls.Add(izgara);

            Panel alt = new Panel { Dock = DockStyle.Bottom, Height = 88, BackColor = Color.FromArgb(240, 244, 250) };
            lblHata.SetBounds(12, 6, 500, 34);
            lblHata.ForeColor = Color.Firebrick;
            alt.Controls.Add(lblHata);

            Button btnKaydet = new Button
            {
                Text = "Kaydet",
                BackColor = Color.FromArgb(50, 185, 60),
                ForeColor = Color.White,
                Font = new Font(Font, FontStyle.Bold)
            };
            btnKaydet.SetBounds(12, 44, 110, 32);
            btnKaydet.Click += (s, e) => { if (Kaydet()) { DialogResult = DialogResult.OK; Close(); } };
            alt.Controls.Add(btnKaydet);

            btnKaydetYeni.Text = "Kaydet ve Yeni";
            btnKaydetYeni.SetBounds(128, 44, 120, 32);
            btnKaydetYeni.Visible = YeniKayit;
            btnKaydetYeni.Click += (s, e) => { if (Kaydet()) YeniKayitIcinTemizle(); };
            alt.Controls.Add(btnKaydetYeni);

            btnSil.Text = "Kaydı Sil";
            btnSil.BackColor = Color.FromArgb(255, 220, 220);
            btnSil.SetBounds(254, 44, 100, 32);
            btnSil.Visible = !YeniKayit;
            btnSil.Click += (s, e) => KaydiSil();
            alt.Controls.Add(btnSil);

            Button btnVazgec = new Button { Text = "Vazgeç", DialogResult = DialogResult.Cancel };
            btnVazgec.SetBounds(412, 44, 100, 32);
            alt.Controls.Add(btnVazgec);
            CancelButton = btnVazgec;

            Controls.Add(kaydirma);
            Controls.Add(alt);

            int yukseklik = Math.Min(28 + tablo.Columns.Count * 32 + 20, 620);
            ClientSize = new Size(540, yukseklik + alt.Height);
            MinimumSize = new Size(560, 260);
        }

        private Control AlanOlustur(DataColumn c)
        {
            if (c.DataType == typeof(bool))
                return new CheckBox { Text = "", Height = 24 };

            // Metin sütunlarında tabloda tekrar eden değerler (araç sınıfı, tarife, hizmet türü...) öneri olarak sunulur
            if (c.DataType == typeof(string))
            {
                List<string> degerler = OneriDegerleri(c);
                if (degerler.Count > 0)
                {
                    ComboBox cmb = new ComboBox { DropDownStyle = ComboBoxStyle.DropDown };
                    cmb.Items.AddRange(degerler.Cast<object>().ToArray());
                    cmb.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
                    cmb.AutoCompleteSource = AutoCompleteSource.ListItems;
                    return cmb;
                }
            }

            return new TextBox();
        }

        private List<string> OneriDegerleri(DataColumn c)
        {
            List<string> tum = new List<string>();
            foreach (DataRow r in tablo.Rows)
            {
                if (r.RowState == DataRowState.Deleted)
                    continue;
                string d = MetinYardimcisi.Metin(r[c]);
                if (d.Length > 0)
                    tum.Add(d);
            }
            List<string> farkli = tum.Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(x => x, StringComparer.CurrentCulture).ToList();
            // Yalnızca gerçekten tekrar eden (sınıf/kod benzeri) değerler öneri olur; plaka, ad gibi her satırda farklı olanlar olmaz
            if (farkli.Count == 0 || farkli.Count > 25 || farkli.Count == tum.Count)
                return new List<string>();
            return farkli;
        }

        private static bool SayiMi(DataColumn c)
        {
            Type t = c.DataType;
            return t == typeof(decimal) || t == typeof(double) || t == typeof(float)
                   || t == typeof(int) || t == typeof(long) || t == typeof(short);
        }

        private static bool TarihMi(DataColumn c)
        {
            return c.DataType == typeof(DateTime);
        }

        private void AlanlariDoldur()
        {
            foreach (KeyValuePair<DataColumn, Control> p in alanlar)
            {
                object deger = satir != null ? satir[p.Key] : (p.Key.DefaultValue ?? DBNull.Value);
                CheckBox chk = p.Value as CheckBox;
                if (chk != null)
                {
                    chk.Checked = deger is bool && (bool)deger;
                    continue;
                }
                p.Value.Text = Goster(deger);
            }
        }

        private static string Goster(object deger)
        {
            if (deger == null || deger == DBNull.Value)
                return "";
            if (deger is DateTime)
                return ((DateTime)deger).ToString("dd.MM.yyyy", CultureInfo.InvariantCulture);
            if (deger is decimal)
                return ((decimal)deger).ToString("0.####", CultureInfo.CurrentCulture);
            if (deger is double)
                return ((double)deger).ToString("0.####", CultureInfo.CurrentCulture);
            return Convert.ToString(deger, CultureInfo.CurrentCulture);
        }

        /// <summary>Alanları denetler ve geçerliyse satıra yazar.</summary>
        private bool Kaydet()
        {
            lblHata.Text = "";
            lblHata.ForeColor = Color.Firebrick;
            Dictionary<DataColumn, object> yeni = new Dictionary<DataColumn, object>();
            bool bos = true;

            foreach (KeyValuePair<DataColumn, Control> p in alanlar)
            {
                DataColumn c = p.Key;
                CheckBox chk = p.Value as CheckBox;
                if (chk != null)
                {
                    yeni[c] = chk.Checked;
                    continue;
                }

                string metin = (p.Value.Text ?? "").Trim();
                if (metin.Length == 0)
                {
                    if (!c.AllowDBNull)
                    {
                        Hata(p.Value, "\"" + c.ColumnName + "\" boş bırakılamaz.");
                        return false;
                    }
                    yeni[c] = DBNull.Value;
                    continue;
                }
                bos = false;

                object deger;
                string hata = Cevir(c, metin, out deger);
                if (hata != null)
                {
                    Hata(p.Value, hata);
                    return false;
                }
                yeni[c] = deger;
            }

            if (bos)
            {
                lblHata.Text = "Kayıt tamamen boş. En az bir alanı doldurun veya Vazgeç'e basın.";
                return false;
            }

            try
            {
                DataRow hedef = satir ?? tablo.NewRow();
                hedef.BeginEdit();
                foreach (KeyValuePair<DataColumn, object> p in yeni)
                    hedef[p.Key] = p.Value;
                hedef.EndEdit();
                if (satir == null)
                    tablo.Rows.Add(hedef);
                satir = hedef;
                KaydedilenSayisi++;
                return true;
            }
            catch (Exception ex)
            {
                lblHata.Text = "Kaydedilemedi: " + ex.Message;
                return false;
            }
        }

        private static string Cevir(DataColumn c, string metin, out object deger)
        {
            deger = DBNull.Value;
            Type t = c.DataType;
            try
            {
                if (t == typeof(string))
                {
                    deger = metin;
                    return null;
                }
                if (t == typeof(decimal) || t == typeof(double) || t == typeof(float))
                {
                    decimal? s = MetinYardimcisi.Sayi(metin);
                    if (!s.HasValue)
                        return "\"" + c.ColumnName + "\" bir sayı olmalı (örn. 1250,50).";
                    deger = Convert.ChangeType(s.Value, t, CultureInfo.InvariantCulture);
                    return null;
                }
                if (t == typeof(int) || t == typeof(long) || t == typeof(short))
                {
                    decimal? s = MetinYardimcisi.Sayi(metin);
                    if (!s.HasValue || s.Value != Math.Truncate(s.Value))
                        return "\"" + c.ColumnName + "\" bir tam sayı olmalı.";
                    deger = Convert.ChangeType(s.Value, t, CultureInfo.InvariantCulture);
                    return null;
                }
                if (t == typeof(DateTime))
                {
                    DateTime? d = MetinYardimcisi.Tarih(metin);
                    if (!d.HasValue)
                        return "\"" + c.ColumnName + "\" bir tarih olmalı (örn. 03.12.2026).";
                    deger = d.Value;
                    return null;
                }
                deger = Convert.ChangeType(metin, t, CultureInfo.CurrentCulture);
                return null;
            }
            catch (Exception)
            {
                return "\"" + c.ColumnName + "\" değeri bu alana uygun değil.";
            }
        }

        private void Hata(Control alan, string mesaj)
        {
            lblHata.Text = mesaj;
            alan.Focus();
            TextBox tb = alan as TextBox;
            if (tb != null)
                tb.SelectAll();
        }

        private void YeniKayitIcinTemizle()
        {
            satir = null;
            AlanlariDoldur();
            lblHata.ForeColor = Color.FromArgb(30, 120, 40);
            lblHata.Text = "Kayıt eklendi (" + KaydedilenSayisi + "). Sıradaki kaydı girebilirsiniz.";
            if (alanlar.Count > 0)
                alanlar.Values.First().Focus();
        }

        private void KaydiSil()
        {
            if (satir == null)
                return;
            if (MessageBox.Show(this, "Bu kayıt \"" + tablo.TableName + "\" tablosundan silinsin mi?",
                    "Kaydı Sil", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
                return;
            satir.Delete();
            Silindi = true;
            DialogResult = DialogResult.OK;
            Close();
        }
    }
}
