using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel;
using System.IO;

namespace Servis_Hakedis_Uygulamasi
{
    public partial class Form1 : Form
    {
        string connectionString = "";
        Dictionary<string, ServisFiyatModel> servisFiyatlari = new Dictionary<string, ServisFiyatModel>();
        private bool isRunning = false;
        public Form1()
        {
            InitializeComponent();

            panel1.Visible = true;
            panel2.Visible = false;
            panel1.Dock = DockStyle.Fill;
            panel2.Dock = DockStyle.Fill;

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

        private void LoadPlakas()
        {
            try
            {
                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    string query = "SELECT DISTINCT PLATE FROM MOBILEUNIT WHERE PLATE IS NOT NULL ORDER BY PLATE";
                    SqlCommand cmd = new SqlCommand(query, conn);
                    conn.Open();
                    SqlDataReader dr = cmd.ExecuteReader();

                    comboBox1.Items.Clear();
                    comboBox1.Items.Add("TÜM PLAKALAR");

                    while (dr.Read())
                    {
                        comboBox1.Items.Add(dr["PLATE"].ToString());
                    }
                    comboBox1.SelectedIndex = 0;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Plaka listesi yüklenirken hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void LoadFiyatlarExcel()
        {
            try
            {
                string filePath = @"C:\Users\a15583\source\repos\Servis_Hakedis_Uygulamasi\FiyatListesi.xlsx";
                if (!File.Exists(filePath))
                {
                    MessageBox.Show("Fiyat listesi dosyası bulunamadı! (FiyatListesi.xlsx)", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                using (var workbook = new XLWorkbook(filePath))
                {
                    var worksheet = workbook.Worksheet(1);

                    var rows = worksheet.RangeUsed().RowsUsed().Skip(1);

                    servisFiyatlari.Clear();

                    foreach (var row in rows)
                    {
                        string servisTipi = row.Cell(1).GetValue<string>().Trim();
                        string kilometre = row.Cell(2).GetValue<string>().Trim();

                        string anahtar = $"{servisTipi}, {kilometre}";

                        servisFiyatlari[anahtar] = new ServisFiyatModel
                        {
                            MinibusFiyat = row.Cell(3).GetValue<decimal>(),
                            MidibusFiyat = row.Cell(4).GetValue<decimal>(),
                            OtobusFiyat = row.Cell(5).GetValue<decimal>()
                        };
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Excel fiyatları okunurken hata oluştu: " + ex.Message);
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            try
            {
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
                DataTable dt = GetServisData(baslangicTarihi, bitisTarihi, comboBox1.Text, isSummary);

                if (dt == null || dt.Rows.Count == 0)
                {
                    MessageBox.Show("Seçilen kriterlere uygun veri bulunamadı.", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                if (!isSummary)
                {
                    CalculateHakedis(dt);
                }

                dataGridView1.DataSource = null;
                dataGridView1.DataSource = dt;

                panel1.Visible = false;
                panel2.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void CalculateHakedis(DataTable dt)
        {
            if (!dt.Columns.Contains("Birim Fiyat"))
                dt.Columns.Add("Birim Fiyat", typeof(decimal));

            if (!dt.Columns.Contains("Toplam Tutar"))
                dt.Columns.Add("Toplam Tutar", typeof(decimal));

            foreach (DataRow row in dt.Rows)
            {
                decimal birimFiyat = 0;

                string vardiyaKodu = dt.Columns.Contains("VardiyaGrubu") ? (row["VardiyaGrubu"]?.ToString()?.Trim() ?? "") : "";
                string kapasite = dt.Columns.Contains("Servis Kapasitesi") ? (row["Servis Kapasitesi"]?.ToString() ?? "") : "";

                string excelAnahtari = ConvertVardiyaKoduToExcelKey(vardiyaKodu);

                if (!string.IsNullOrEmpty(excelAnahtari) && servisFiyatlari.ContainsKey(excelAnahtari))
                {
                    var fiyatModel = servisFiyatlari[excelAnahtari];

                    if (kapasite.Contains("46"))
                        birimFiyat = fiyatModel.OtobusFiyat;
                    else if (kapasite.Contains("27"))
                        birimFiyat = fiyatModel.MidibusFiyat;
                    else if (kapasite.Contains("19"))
                        birimFiyat = fiyatModel.MinibusFiyat;
                }

                row["Birim Fiyat"] = birimFiyat;

                if (dt.Columns.Contains("Giriş Hakediş Durumu") && dt.Columns.Contains("Çıkış Hakediş Durumu"))
                {
                    string giris = row["Giriş Hakediş Durumu"]?.ToString() ?? "";
                    string cikis = row["Çıkış Hakediş Durumu"]?.ToString() ?? "";

                    decimal valGiris = giris.Contains("1 Tek") ? 1m : 0m;
                    decimal valCikis = cikis.Contains("1 Tek") ? 1m : 0m;

                    decimal adet = (valGiris + valCikis) / 2m;
                    row["Toplam Tutar"] = adet * birimFiyat;
                }
                else
                {
                    row["Toplam Tutar"] = 0m;
                }
            }
        }
        private string ConvertVardiyaKoduToExcelKey(string kod)
        {
            if (string.IsNullOrEmpty(kod)) return string.Empty;

            string upperKod = kod.ToUpper().Trim();

            switch (upperKod)
            {
                case "N":
                    return "Normal, 20";
                case "V1":
                    return "Vardiya, 20";
                case "V2":
                    return "Vardiya, 20";
                case "V3":
                    return "Vardiya, 20";
                case "19F":
                    return "Vardiya, 20";
                default:
                    return kod;
            }
        }

        private void btnGeri_Click(object sender, EventArgs e)
        {
            panel2.Visible = false;
            panel1.Visible = true;
        }

        private DataTable GetServisData(DateTime basTarih, DateTime bitTarih, string plaka, bool isSummary)
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                string baseQuery = @"
                
                )";

                string finalQuery;
                if (isSummary)
                {
                    finalQuery = baseQuery + @"
                    select 
                        Plaka,
                        HatNo,
                        VardiyaGrubu,
                        --count(*) as [Toplam Sefer],
                        --sum(case when [Giriş Hakediş Durumu] in '1 Tek' then 1 else 0 end) as [Toplam Giriş Hakediş],
                        --sum(case when [Çıkış Hakediş Durumu] in ('1 Tek', 'Boş Sefer') then 1 else 0 end) as [Toplam Çıkış Hakediş]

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

                SqlDataAdapter da = new SqlDataAdapter(cmd);
                DataTable dtResult = new DataTable();
                da.Fill(dtResult);
                return dtResult;
            }
        }
        private void button2_Click(object sender, EventArgs e)
        {
            panel2.Visible = false;
            panel1.Visible = true;
        }
    }
}

