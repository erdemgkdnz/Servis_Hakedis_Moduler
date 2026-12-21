using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using ClosedXML.Excel;

namespace Servis_Hakedis_Uygulamasi
{
    /// <summary>
    /// Kullanıcının doldurabileceği boş veri şablonunu ve örnek SQL sorgu dosyasını üretir.
    /// Şablondaki sayfa / sütun adları HakedisTabloEslestirici'nin tanıdığı adlardır.
    /// </summary>
    public static class SablonOlusturucu
    {
        private static readonly string[] AracSutunlari =
        {
            "Plaka", "Servis No", "Ad Soyad", "Telefon", "Bölge", "Araç Sınıfı",
            "Normal Km", "Normal Tek Sefer", "Normal 1 Km", "Normal 1 Tek Sefer", "Normal 2 Km", "Normal 2 Tek Sefer",
            "Vardiya 1 Km", "Vardiya 1 Tek Sefer", "Vardiya 2 Km", "Vardiya 2 Tek Sefer", "Teknokent Km", "Teknokent Tek Sefer",
            "Teknokent Özel Barem", "Vardiya İlave Tek Sefer"
        };

        /// <summary>Boş şablon: ayarlar, takvim ve tarifeler dolu (örnek değerlerle), veri sayfaları yalnızca başlıklı.</summary>
        public static void BosSablonKaydet(string yol, int donem, int yil)
        {
            Kaydet(yol, donem, yil, false);
        }

        /// <summary>Örnek veriyle dolu şablon (uygulamayı denemek için; plakalar ve isimler uydurmadır).</summary>
        public static void OrnekVeriKaydet(string yol, int donem, int yil)
        {
            Kaydet(yol, donem, yil, true);
        }

        private static void Kaydet(string yol, int donem, int yil, bool ornek)
        {
            using (XLWorkbook wb = new XLWorkbook())
            {
                AciklamaSayfasi(wb, ornek);

                Sayfa(wb, "Ayarlar", new[] { "Ayar", "Değer", "Açıklama" }, new List<object[]>
                {
                    new object[] { "Dönem", donem, "Hakediş ayı (1-12)" },
                    new object[] { "Yıl", yil, "" },
                    new object[] { "KDV Oranı", "%20", "" },
                    new object[] { "Tevkifat Oranı", "5/10", "KDV'nin tevkif edilen kısmı (servis taşımacılığı: 5/10)" },
                    new object[] { "Ring Km Ücreti 46", 15, "Otobüs ring km ücreti" },
                    new object[] { "Ring Km Ücreti 27", 12, "Midibüs ring km ücreti" },
                    new object[] { "Ring Km Ücreti 19", 8, "Minibüs ring km ücreti" },
                    new object[] { "Ring İlave Sefer Km", 4, "Ring ilave seferi başına sayılan km" },
                    new object[] { "Varsayılan İş Günü", 22, "Takvimde gün yoksa kullanılır" }
                });

                List<object[]> takvim = new List<object[]>();
                foreach (string tur in new[] { "NORMAL", "VARDİYA 1", "VARDİYA 2" })
                {
                    object[] satir = new object[13];
                    satir[0] = tur;
                    for (int ay = 1; ay <= 12; ay++)
                        satir[ay] = 22;
                    takvim.Add(satir);
                }
                string[] takvimBasliklari = new string[13];
                takvimBasliklari[0] = "Tür";
                for (int ay = 1; ay <= 12; ay++)
                    takvimBasliklari[ay] = ay.ToString();
                Sayfa(wb, "Takvim", takvimBasliklari, takvim);

                Sayfa(wb, "Tarifeler", new[] { "Tarife", "Dönem", "Km", "46", "27", "19" }, OrnekTarifeler());

                Sayfa(wb, "Araclar", AracSutunlari, ornek ? new List<object[]>
                {
                    new object[] { "06 ORN 001", "101", "ÖRNEK SÜRÜCÜ 1", "", "ÖRNEK BÖLGE A", 46, 40, 2, null, null, null, null, 60, 2, null, null, null, null, null, 4 },
                    new object[] { "06 ORN 002", "102", "ÖRNEK SÜRÜCÜ 2", "", "ÖRNEK BÖLGE B", 27, null, null, null, null, null, null, null, null, 90, 2, null, null, null, 0 },
                    new object[] { "06 ORN 003", "103", "ÖRNEK SÜRÜCÜ 3", "", "ÖRNEK BÖLGE C", 19, null, null, null, null, null, null, null, null, null, null, 60, 2, null, 0 },
                } : new List<object[]>());

                Sayfa(wb, "Hatlar", new[] { "Hat No", "Hat Adı", "Km" }, new List<object[]>
                {
                    new object[] { 1, "ÖRNEK HAT 1", 90 },
                    new object[] { 2, "ÖRNEK HAT 2", 110 },
                    new object[] { 3, "ÖRNEK HAT 3", 60 }
                });

                Sayfa(wb, "Ring", new[] { "Plaka", "Koltuk", "Günlük Km", "Gün Sayısı", "İlave Sefer", "Açıklama" }, ornek ? new List<object[]>
                {
                    new object[] { "06 ORN 002", 27, 24, 20, 2, "Sabah + akşam ring" }
                } : new List<object[]>());

                Sayfa(wb, "Fazla Mesai", new[] { "Tarih", "Plaka", "Hat No", "Km", "Açıklama" }, ornek ? new List<object[]>
                {
                    new object[] { new DateTime(yil, donem, 3), "06 ORN 001", 3, null, "Örnek fazla mesai" },
                    new object[] { new DateTime(yil, donem, 10), "06 ORN 001", 1, null, "" },
                    new object[] { new DateTime(yil, donem == 1 ? 12 : donem - 1, 28), "06 ORN 002", 2, null, "Önceki ay: hesaba katılmaz" }
                } : new List<object[]>());

                Sayfa(wb, "Ekstra", new[] { "Plaka", "Açıklama", "Tarife", "Araç Sınıfı", "Km", "Tek Sefer", "Gün", "Sabit Tutar", "Kesinti" }, ornek ? new List<object[]>
                {
                    new object[] { "06 ORN 002", "Cumartesi vardiya çalışması", "Vardiya", 27, 40, 4, 4, null, null },
                    new object[] { "06 ORN 003", "Teknokent giriş sticker ücreti", "", null, null, null, null, 3000, null }
                } : new List<object[]>());

                Sayfa(wb, "Ek Kalemler", new[] { "Plaka", "Tür", "Tutar", "Açıklama" }, ornek ? new List<object[]>
                {
                    new object[] { "06 ORN 001", "Kesinti", 100, "Örnek kesinti" },
                    new object[] { "06 ORN 002", "Vardiya Yardım", 250, "" }
                } : new List<object[]>());

                Sayfa(wb, "Calisma Gunleri", new[] { "Plaka", "Normal", "Vardiya", "Teknokent" }, ornek ? new List<object[]>
                {
                    new object[] { "06 ORN 003", null, null, 18 }
                } : new List<object[]>());

                wb.SaveAs(yol);
            }
        }

        /// <summary>
        /// Örnek barem değerleri (HAKEDIS Excel şablonundaki örnek sayılar: 40 km'den 200 km'ye 10'ar km).
        /// GERÇEK TARİFELERİ BURAYA DEĞİL, ŞABLONUN "Tarifeler" SAYFASINA YAZIN.
        /// </summary>
        public static List<object[]> OrnekTarifeler()
        {
            List<object[]> l = new List<object[]>();
            // tarife, 40 km fiyatları (46/27/19), her 10 km artış
            object[][] tanim =
            {
                new object[] { "NORMAL", 6m, 4m, 2m, 0.5m, 0.3m, 0.1m },
                new object[] { "VARDİYA", 3m, 2m, 1m, 0.3m, 0.2m, 0.1m },
                new object[] { "TEKNOKENT", 6m, 4m, 2m, 0.5m, 0.3m, 0.1m },
                new object[] { "FAZLA MESAİ", 5m, 3.5m, 1.5m, 0.4m, 0.15m, 0.1m }
            };
            foreach (object[] t in tanim)
            {
                for (int i = 0; i <= 16; i++)
                {
                    int km = 40 + i * 10;
                    l.Add(new object[]
                    {
                        t[0], null, km,
                        (decimal)t[1] + i * (decimal)t[4],
                        (decimal)t[2] + i * (decimal)t[5],
                        (decimal)t[3] + i * (decimal)t[6]
                    });
                }
            }
            return l;
        }

        private static void Sayfa(XLWorkbook wb, string ad, string[] basliklar, List<object[]> satirlar)
        {
            IXLWorksheet ws = wb.Worksheets.Add(ad);
            for (int c = 0; c < basliklar.Length; c++)
                ws.Cell(1, c + 1).Value = basliklar[c];

            IXLRange baslik = ws.Range(1, 1, 1, basliklar.Length);
            baslik.Style.Font.Bold = true;
            baslik.Style.Fill.BackgroundColor = XLColor.FromArgb(221, 235, 247);
            baslik.Style.Border.BottomBorder = XLBorderStyleValues.Thin;

            for (int r = 0; r < satirlar.Count; r++)
            {
                for (int c = 0; c < satirlar[r].Length && c < basliklar.Length; c++)
                {
                    object v = satirlar[r][c];
                    IXLCell h = ws.Cell(r + 2, c + 1);
                    if (v == null) continue;
                    if (v is DateTime) { h.Value = (DateTime)v; h.Style.DateFormat.Format = "dd.MM.yyyy"; }
                    else if (v is decimal) h.Value = (double)(decimal)v;
                    else if (v is int) h.Value = (int)v;
                    else h.Value = v.ToString();
                }
            }

            ws.SheetView.FreezeRows(1);
            ws.Columns(1, basliklar.Length).AdjustToContents();
            foreach (IXLColumn c in ws.Columns(1, basliklar.Length))
                c.Width = Math.Max(10, Math.Min(c.Width + 2, 45));
        }

        private static void AciklamaSayfasi(XLWorkbook wb, bool ornek)
        {
            IXLWorksheet ws = wb.Worksheets.Add("Açıklama");
            string[] satirlar =
            {
                ornek ? "SERVİS HAKEDİŞ — ÖRNEK VERİ (plakalar ve isimler uydurmadır)" : "SERVİS HAKEDİŞ — VERİ ŞABLONU",
                "",
                "Bu dosyayı doldurup uygulamada \"Dosya Ekle\" ile seçin. Sayfaların sırası ve sütunların sırası önemsizdir;",
                "sütun adları büyük/küçük harf ve Türkçe karakter farkı gözetmeden tanınır. Kullanmadığınız sayfayı silebilirsiniz.",
                "Aynı veriler CSV, JSON, XML dosyalarından veya SQL Server'dan da okunabilir (sayfa adı = dosya / sorgu adı).",
                "",
                "HESAP KURALLARI (HAKEDIS Excel'i ile aynı):",
                "  Hizmet tutarı       = gün × barem(tarife, dönem, km, sınıf) × tek sefer / 2",
                "  Gün                 = Calisma Gunleri sayfasında plakaya özel gün varsa o, yoksa Takvim'deki iş günü",
                "  NORMAL / NORMAL 1 / NORMAL 2 → NORMAL tarifesi, normal iş günü",
                "  VARDİYA 1 / VARDİYA 2       → VARDİYA tarifesi, vardiya iş günü",
                "  TEKNOKENT                   → araca özel barem varsa o, yoksa TEKNOKENT tarifesi",
                "  Hafta sonu ilave    = VARDİYA baremi (Vardiya 1 km) × ilave tek sefer / 2",
                "  Ring                = günlük km × km ücreti × gün + ilave sefer × 4 km × km ücreti",
                "  Fazla mesai         = her sefer için FAZLA MESAİ baremi (km hat listesinden); yalnızca dönem ayındaki seferler",
                "  Ekstra              = gün × tek sefer / 2 × barem (veya Sabit Tutar)",
                "  Matrah              = normal + vardiya + teknokent + ring + FM + hafta sonu + vardiya yardım + ekstra − kesinti",
                "  KDV = matrah × KDV oranı;  Tevkifat = KDV × tevkifat oranı;  Genel toplam = matrah + KDV − tevkifat",
                "",
                "SAYFALAR:",
                "  Ayarlar         : Ayar | Değer (dönem, yıl, KDV, tevkifat, ring km ücretleri)",
                "  Takvim          : Tür | 1 | 2 | ... | 12  (aylık iş günleri; tür: NORMAL, VARDİYA 1, VARDİYA 2)",
                "  Tarifeler       : Tarife | Dönem | Km | 46 | 27 | 19  (Dönem boşsa her ay geçerli)",
                "  Araclar         : plaka, sınıf ve her hizmetin km / tek sefer bilgisi",
                "                    (alternatif: Plaka | Hizmet | Km | Tek Sefer satırlarından oluşan \"Arac Hizmetleri\" sayfası)",
                "  Hatlar          : Hat No | Hat Adı | Km  (fazla mesai km'si buradan bulunur)",
                "  Ring, Fazla Mesai, Ekstra, Ek Kalemler (Tür: Kesinti / Vardiya Yardım / Ekstra), Calisma Gunleri",
                "",
                "UYARI: Tarifeler sayfasındaki sayılar ÖRNEKTİR. Gerçek barem ücretlerini yazmadan hesap yapmayın."
            };
            for (int i = 0; i < satirlar.Length; i++)
                ws.Cell(i + 1, 1).Value = satirlar[i];
            ws.Cell(1, 1).Style.Font.Bold = true;
            ws.Cell(1, 1).Style.Font.FontSize = 14;
            ws.Cell(satirlar.Length, 1).Style.Font.Bold = true;
            ws.Cell(satirlar.Length, 1).Style.Font.FontColor = XLColor.Red;
            ws.Column(1).Width = 120;
        }

        // ------------------------------------------------------------------ SQL örnek dosyası

        public static void SqlOrnegiKaydet(string yol)
        {
            string klasor = Path.GetDirectoryName(yol);
            if (!string.IsNullOrEmpty(klasor))
                Directory.CreateDirectory(klasor);
            File.WriteAllText(yol, SqlOrnegi, new UTF8Encoding(true));
        }

        public const string SqlOrnegi =
@"-- =====================================================================================
-- SERVİS HAKEDİŞ — SQL SORGULARI
-- =====================================================================================
-- Her bölüm ""-- [TabloAdı]"" satırıyla başlar ve altındaki sorgu o tabloyu doldurur.
-- Tablo adları: Ayarlar, Takvim, Tarifeler, Araclar, AracHizmetleri, Hatlar, Ring,
--               FazlaMesai, Ekstra, EkKalemler, CalismaGunleri
--
-- Sorgu sonucundaki sütun adları uygulamanın tanıdığı adlara benzemeli (büyük/küçük harf,
-- Türkçe karakter ve boşluk farkı önemsiz). Kendi sütunlarınızı ""AS [Plaka]"" gibi yeniden
-- adlandırın. Kullanmadığınız bölümleri yorum olarak bırakın: o tablolar başka kaynaktan
-- (örn. Excel şablonu) gelebilir. Yalnızca yorumdan oluşan bölümler çalıştırılmaz.
--
-- Kullanılabilir parametreler (uygulama doldurur):
--   @Donem / @Ay   : hakediş ayı (1-12)
--   @Yil           : hakediş yılı
--   @Baslangic     : ayın ilk günü      @Bitis : ayın son günü
--
-- Güvenlik: Sorgular yalnızca okuma (SELECT) için yazılmalıdır.
-- =====================================================================================

-- [Araclar]
-- SELECT
--     a.PLATE          AS [Plaka],
--     a.SERVIS_NO      AS [Servis No],
--     a.SURUCU_ADI     AS [Ad Soyad],
--     a.KOLTUK         AS [Araç Sınıfı],          -- 46 / 27 / 19 veya Otobüs / Midibüs / Minibüs
--     a.NORMAL_KM      AS [Normal Km],
--     a.NORMAL_TEK     AS [Normal Tek Sefer],
--     a.VARDIYA1_KM    AS [Vardiya 1 Km],
--     a.VARDIYA1_TEK   AS [Vardiya 1 Tek Sefer],
--     a.TEKNOKENT_KM   AS [Teknokent Km],
--     a.TEKNOKENT_TEK  AS [Teknokent Tek Sefer]
-- FROM dbo.ARAC_LISTESI a
-- WHERE a.AKTIF = 1

-- [AracHizmetleri]
-- Uzun biçim: her satır bir araç + hizmet. Hizmet: NORMAL, NORMAL 1, NORMAL 2, VARDİYA 1, VARDİYA 2, TEKNOKENT
-- (kısa kodlar da olur: N, V1, V2, T)
-- SELECT PLAKA AS [Plaka], HIZMET AS [Hizmet], KM AS [Km], TEK_SEFER AS [Tek Sefer], KOLTUK AS [Araç Sınıfı]
-- FROM dbo.ARAC_HIZMET
-- WHERE YIL = @Yil AND AY = @Donem

-- [FazlaMesai]
-- SELECT TARIH AS [Tarih], PLAKA AS [Plaka], HAT_NO AS [Hat No], ACIKLAMA AS [Açıklama]
-- FROM dbo.FAZLA_MESAI
-- WHERE TARIH BETWEEN @Baslangic AND @Bitis

-- [CalismaGunleri]
-- Plakaya özel gün sayısı (erken çıkış vb.). Tür: NORMAL / VARDİYA / TEKNOKENT
-- SELECT PLAKA AS [Plaka], TUR AS [Tür], GUN AS [Gün]
-- FROM dbo.PLAKA_GUN
-- WHERE YIL = @Yil AND AY = @Donem

-- [EkKalemler]
-- Tür: Kesinti / Vardiya Yardım / Ekstra
-- SELECT PLAKA AS [Plaka], TUR AS [Tür], TUTAR AS [Tutar], ACIKLAMA AS [Açıklama]
-- FROM dbo.HAKEDIS_KALEM
-- WHERE YIL = @Yil AND AY = @Donem

-- [Tarifeler]
-- SELECT TARIFE AS [Tarife], AY AS [Dönem], KM AS [Km], FIYAT_46 AS [46], FIYAT_27 AS [27], FIYAT_19 AS [19]
-- FROM dbo.BAREM
-- WHERE YIL = @Yil
";
    }
}
