using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using ClosedXML.Excel;

namespace Servis_Hakedis_Uygulamasi
{
    /// <summary>Hesap sonucunu biçimli Excel raporu olarak kaydeder (özet, detay, uyarılar, servis raporu, SMS metinleri).</summary>
    public static class HakedisExcelRaporu
    {
        private const int BaslikSatiri = 6;
        private static readonly XLColor UyariRengi = XLColor.FromArgb(255, 199, 206);

        public static void Kaydet(HakedisSonucu sonuc, string dosyaYolu, string logoYolu, bool smsMetinleri)
        {
            using (XLWorkbook wb = new XLWorkbook())
            {
                string donem = SonucTablolari.AyAdi(sonuc.Ayarlar.Donem) + " " + sonuc.Ayarlar.Yil;

                IXLWorksheet ozet = TabloSayfasi(wb, "Araç Hakedişleri", "AracHakedisleri", SonucTablolari.AracOzeti(sonuc),
                    "SERVİS HAKEDİŞ ÖZETİ", "Dönem: " + donem, logoYolu, true);
                OzetAltBilgi(ozet, sonuc);

                TabloSayfasi(wb, "Hesap Detayı", "HesapDetayi", SonucTablolari.Detay(sonuc),
                    "HAKEDİŞ HESAP DETAYI", "Dönem: " + donem + "    Her satır: gün × barem × tek sefer / 2 (FM: sefer başına barem)", logoYolu, false);

                IXLWorksheet rapor = TabloSayfasi(wb, "Servis Raporu", "ServisRaporu", SonucTablolari.KmDagilimi(sonuc),
                    "SERVİS RAPORU", "Dönem: " + donem, logoYolu, false);
                ServisRaporuEki(rapor, sonuc);

                if (sonuc.Uyarilar.Count > 0)
                    TabloSayfasi(wb, "Uyarılar", "Uyarilar", SonucTablolari.Uyarilar(sonuc), "UYARILAR", "Hesabı etkileyebilecek eksik / hatalı veriler", null, false);

                if (smsMetinleri)
                    SmsSayfasi(wb, sonuc);

                wb.SaveAs(dosyaYolu);
            }
        }

        private static IXLWorksheet TabloSayfasi(XLWorkbook wb, string sayfaAdi, string tabloAdi, DataTable dt, string baslik, string altBaslik, string logoYolu, bool imza)
        {
            IXLWorksheet ws = wb.Worksheets.Add(sayfaAdi);
            int sutunSayisi = Math.Max(dt.Columns.Count, 1);
            int toplamSatiri = BaslikSatiri + dt.Rows.Count + 1;

            ws.Cell(1, 1).Value = baslik;
            ws.Cell(1, 1).Style.Font.Bold = true;
            ws.Cell(1, 1).Style.Font.FontSize = 16;
            ws.Cell(2, 1).Value = altBaslik;
            ws.Cell(3, 1).Value = "Oluşturulma: " + DateTime.Now.ToString("dd.MM.yyyy HH:mm");
            ws.Range(2, 1, 3, 1).Style.Font.FontColor = XLColor.DimGray;

            if (dt.Rows.Count == 0)
            {
                ws.Cell(BaslikSatiri, 1).Value = "(kayıt yok)";
                return ws;
            }

            IXLTable tablo = ws.Cell(BaslikSatiri, 1).InsertTable(dt, tabloAdi, true);
            tablo.Theme = XLTableTheme.TableStyleMedium2;
            tablo.ShowTotalsRow = true;

            bool toplamVar = false;
            for (int i = 0; i < dt.Columns.Count; i++)
            {
                DataColumn c = dt.Columns[i];
                IXLRange hucreler = ws.Range(BaslikSatiri + 1, i + 1, toplamSatiri, i + 1);

                if (SonucTablolari.ToplamSutunlari.Contains(c.ColumnName))
                {
                    tablo.Field(c.ColumnName).TotalsRowFunction = XLTotalsRowFunction.Sum;
                    toplamVar = true;
                }

                if (SonucTablolari.ParaSutunlari.Contains(c.ColumnName))
                    hucreler.Style.NumberFormat.Format = "#,##0.00 \"₺\"";
                else if (c.DataType == typeof(decimal))
                    hucreler.Style.NumberFormat.Format = "#,##0.##";
                else if (c.DataType == typeof(int))
                    hucreler.Style.NumberFormat.Format = "#,##0";
            }
            if (toplamVar && !SonucTablolari.ToplamSutunlari.Contains(dt.Columns[0].ColumnName))
                tablo.Field(0).TotalsRowLabel = "TOPLAM";
            if (toplamVar)
                ws.Row(toplamSatiri).Style.Font.Bold = true;
            else
                tablo.ShowTotalsRow = false;

            // Durumu dolu satırlar (fiyat eksik, araç listesinde yok) kırmızı
            if (dt.Columns.Contains(SonucTablolari.DurumSutunu))
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    if (MetinYardimcisi.Metin(dt.Rows[i][SonucTablolari.DurumSutunu]).Length > 0)
                        ws.Range(BaslikSatiri + 1 + i, 1, BaslikSatiri + 1 + i, sutunSayisi).Style.Fill.BackgroundColor = UyariRengi;
                }
            }
            if (dt.Columns.Contains("Seviye"))
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    string seviye = MetinYardimcisi.Metin(dt.Rows[i]["Seviye"]);
                    if (seviye == "Hata")
                        ws.Range(BaslikSatiri + 1 + i, 1, BaslikSatiri + 1 + i, sutunSayisi).Style.Fill.BackgroundColor = UyariRengi;
                }
            }

            ws.Columns(1, sutunSayisi).AdjustToContents(BaslikSatiri, toplamSatiri);
            foreach (IXLColumn kolon in ws.Columns(1, sutunSayisi))
                kolon.Width = Math.Min(kolon.Width + 3, 60);

            if (imza)
            {
                int imzaSatiri = toplamSatiri + 8;
                int[] imzaSutunlari = { 2, Math.Max(3, (sutunSayisi + 1) / 2), Math.Max(4, sutunSayisi - 1) };
                string[] imzaBasliklari = { "Hazırlayan", "Kontrol Eden", "Onaylayan" };
                for (int i = 0; i < imzaBasliklari.Length; i++)
                {
                    ws.Cell(imzaSatiri, imzaSutunlari[i]).Value = imzaBasliklari[i];
                    ws.Cell(imzaSatiri, imzaSutunlari[i]).Style.Font.Bold = true;
                    ws.Cell(imzaSatiri + 1, imzaSutunlari[i]).Value = "Ad Soyad:";
                    ws.Cell(imzaSatiri + 3, imzaSutunlari[i]).Value = "İmza:";
                }
            }

            if (!string.IsNullOrEmpty(logoYolu) && File.Exists(logoYolu))
            {
                try
                {
                    var resim = ws.AddPicture(logoYolu);
                    resim.MoveTo(ws.Cell(1, Math.Max(sutunSayisi - 1, 4)));
                    resim.Scale(70.0 / resim.Height);
                }
                catch (Exception)
                {
                    // Logo eklenemezse rapor logosuz kaydedilir
                }
            }

            ws.SheetView.FreezeRows(BaslikSatiri);
            ws.PageSetup.PageOrientation = XLPageOrientation.Landscape;
            ws.PageSetup.FitToPages(1, 0);
            ws.PageSetup.SetRowsToRepeatAtTop(BaslikSatiri, BaslikSatiri);
            return ws;
        }

        private static void OzetAltBilgi(IXLWorksheet ws, HakedisSonucu s)
        {
            // Tablonun toplam satırı ile imza alanı arasına
            int satir = BaslikSatiri + s.Araclar.Count + 3;

            string[][] satirlar =
            {
                new[] { "Toplam Matrah", MetinYardimcisi.Para(s.ToplamMatrah) + " ₺" },
                new[] { "KDV (%" + (s.Ayarlar.KdvOrani * 100m).ToString("0.##") + ")", MetinYardimcisi.Para(s.ToplamKdv) + " ₺" },
                new[] { "KDV Tevkifatı (" + SonucTablolari.Kesir(s.Ayarlar.TevkifatOrani) + ")", MetinYardimcisi.Para(s.ToplamTevkifat) + " ₺" },
                new[] { "Ödenecek Toplam", MetinYardimcisi.Para(s.ToplamGenel) + " ₺" }
            };
            for (int i = 0; i < satirlar.Length; i++)
            {
                ws.Cell(satir + i, 2).Value = satirlar[i][0];
                ws.Cell(satir + i, 4).Value = satirlar[i][1];
                ws.Cell(satir + i, 2).Style.Font.Bold = true;
            }
            if (s.PlakasizTutar != 0m)
                ws.Cell(satir + satirlar.Length, 2).Value = "Not: Plakası olmayan " + MetinYardimcisi.Para(s.PlakasizTutar) + " ₺ tutar hiçbir araca yazılmadı (Hesap Detayı'nda \"(plakasız)\").";
        }

        private static void ServisRaporuEki(IXLWorksheet ws, HakedisSonucu s)
        {
            IXLCell son = ws.LastCellUsed();
            int satir = (son == null ? BaslikSatiri : son.Address.RowNumber) + 3;

            ws.Cell(satir, 1).Value = "ARAÇ SAYILARI";
            ws.Cell(satir, 1).Style.Font.Bold = true;
            DataTable sayilar = SonucTablolari.AracSayilari(s);
            if (sayilar.Rows.Count > 0)
            {
                IXLTable t = ws.Cell(satir + 1, 1).InsertTable(sayilar, "AracSayilari", true);
                t.Theme = XLTableTheme.TableStyleLight9;
                satir += sayilar.Rows.Count + 3;
            }
            else
            {
                satir += 2;
            }

            foreach (string s1 in SonucTablolari.RaporOzeti(s).Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries))
                ws.Cell(satir++, 1).Value = s1;
        }

        private static void SmsSayfasi(XLWorkbook wb, HakedisSonucu s)
        {
            IXLWorksheet ws = wb.Worksheets.Add("SMS Metinleri");
            ws.Cell(1, 1).Value = "Plaka";
            ws.Cell(1, 2).Value = "Telefon";
            ws.Cell(1, 3).Value = "Metin";
            ws.Range(1, 1, 1, 3).Style.Font.Bold = true;
            int r = 2;
            foreach (AracHakedisi a in s.Araclar)
            {
                if (a.AracListesindeYok)
                    continue;
                ws.Cell(r, 1).Value = a.Plaka;
                ws.Cell(r, 2).Value = a.Telefon ?? "";
                ws.Cell(r, 3).Value = SmsMetni.Olustur(a, s.Ayarlar);
                ws.Cell(r, 3).Style.Alignment.WrapText = true;
                r++;
            }
            ws.Column(1).Width = 14;
            ws.Column(2).Width = 16;
            ws.Column(3).Width = 90;
            ws.Cell(r + 1, 1).Value = "Not: Uygulama SMS göndermez; metinler kurumun onaylı gönderim aracıyla iletilmelidir.";
        }
    }
}
