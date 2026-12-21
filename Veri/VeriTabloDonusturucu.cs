using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using ClosedXML.Excel;

namespace Servis_Hakedis_Uygulamasi
{
    /// <summary>
    /// Bellekte düzenlenen HakedisVerisi veya DataSet'i doğrudan hesaplama kaynağı olarak sunar.
    /// </summary>
    public class BellekVeriKaynagi : IHakedisVeriKaynagi
    {
        private readonly string ad;
        private readonly DataSet tablolar;
        private readonly SutunEslestirmeAyarlari eslestirme;

        public BellekVeriKaynagi(string ad, DataSet tablolar, SutunEslestirmeAyarlari eslestirme = null)
        {
            this.ad = string.IsNullOrWhiteSpace(ad) ? "Uygulama İçi Düzenlenen Veri" : ad;
            this.tablolar = tablolar ?? new DataSet();
            this.eslestirme = eslestirme ?? SutunEslestirmeAyarlari.Varsayilan();
        }

        public string Ad { get { return ad; } }

        public DataSet Tablolar { get { return tablolar; } }

        public HakedisVerisi Oku(CancellationToken iptal)
        {
            iptal.ThrowIfCancellationRequested();
            return new HakedisTabloEslestirici(eslestirme).Cevir(tablolar, ad);
        }
    }

    /// <summary>
    /// HakedisVerisi nesnelerini ekranda (DataGridView) düzenlenebilir DataSet'e çevirir,
    /// düzenlenen DataSet'i tekrar HakedisVerisi'ne dönüştürür ve Excel / JSON olarak dışa aktarır.
    /// </summary>
    public static class VeriTabloDonusturucu
    {
        public static DataSet VeriSetineCevir(HakedisVerisi veri, HakedisKurallari kurallar = null)
        {
            HakedisVerisi v = veri ?? new HakedisVerisi();
            HakedisKurallari k = kurallar ?? (v.Ayarlar != null ? v.Ayarlar.Kurallar : null) ?? HakedisKurallari.Aktif;
            DataSet ds = new DataSet("HakedisVerisi");

            ds.Tables.Add(AyarlarTablosu(v.Ayarlar ?? new HakedisAyarlari(), k));
            ds.Tables.Add(TakvimTablosu(v.Takvim, k));
            ds.Tables.Add(TarifelerTablosu(v.Baremler, k));
            ds.Tables.Add(AraclarTablosu(v.Araclar, k));
            ds.Tables.Add(HatlarTablosu(v.Hatlar));
            ds.Tables.Add(RingTablosu(v.RingKayitlari));
            ds.Tables.Add(FazlaMesaiTablosu(v.FazlaMesaiKayitlari));
            ds.Tables.Add(EkstraTablosu(v.EkstraCalismalar));
            ds.Tables.Add(EkKalemlerTablosu(v.EkKalemler));
            ds.Tables.Add(CalismaGunleriTablosu(v.CalismaGunleri));

            return ds;
        }

        public static List<int> SinifKapasiteleri(HakedisKurallari kurallar, IEnumerable<BaremSatiri> baremler = null, IDictionary<int, decimal> ringUcretleri = null)
        {
            List<int> sonuc = new List<int>();
            IList<AracSinifiTanimi> tanimlar = kurallar != null && kurallar.AracSiniflari != null && kurallar.AracSiniflari.Count > 0
                ? (IList<AracSinifiTanimi>)kurallar.AracSiniflari
                : AracSiniflari.Varsayilanlar();

            foreach (AracSinifiTanimi s in tanimlar)
            {
                if (s.Kapasite > 0 && !sonuc.Contains(s.Kapasite))
                    sonuc.Add(s.Kapasite);
            }
            if (baremler != null)
            {
                foreach (BaremSatiri b in baremler)
                    foreach (int s in b.Fiyatlar.Keys.OrderByDescending(x => x))
                        if (s > 0 && !sonuc.Contains(s))
                            sonuc.Add(s);
            }
            if (ringUcretleri != null)
            {
                foreach (int s in ringUcretleri.Keys.OrderByDescending(x => x))
                    if (s > 0 && !sonuc.Contains(s))
                        sonuc.Add(s);
            }
            if (sonuc.Count == 0)
            {
                sonuc.Add(AracSiniflari.Otobus);
                sonuc.Add(AracSiniflari.Midibus);
                sonuc.Add(AracSiniflari.Minibus);
            }
            return sonuc;
        }

        public static DataTable AyarlarTablosu(HakedisAyarlari a, HakedisKurallari kurallar = null)
        {
            DataTable t = new DataTable("Ayarlar");
            t.Columns.Add("Ayar", typeof(string));
            t.Columns.Add("Değer", typeof(string));
            t.Columns.Add("Açıklama", typeof(string));

            t.Rows.Add("Dönem", a.Donem.ToString(CultureInfo.InvariantCulture), "Hakediş ayı (1-12)");
            t.Rows.Add("Yıl", a.Yil.ToString(CultureInfo.InvariantCulture), "Hakediş yılı");
            t.Rows.Add("KDV Oranı", "%" + (a.KdvOrani * 100m).ToString("0.##", CultureInfo.InvariantCulture), "Örn. %20");
            t.Rows.Add("Tevkifat Oranı", SonucTablolari.Kesir(a.TevkifatOrani), "Örn. 5/10");

            List<int> siniflar = SinifKapasiteleri(kurallar, null, a.RingKmUcretleri);
            foreach (int sinif in siniflar)
            {
                decimal ucret;
                a.RingKmUcretleri.TryGetValue(sinif, out ucret);
                t.Rows.Add("Ring Km Ücreti " + sinif, ucret.ToString("0.####", CultureInfo.InvariantCulture),
                    AracSiniflari.Ad(sinif, kurallar != null ? kurallar.AracSiniflari : null) + " ring km ücreti");
            }

            t.Rows.Add("Ring İlave Sefer Km", a.RingIlaveSeferKm.ToString("0.##", CultureInfo.InvariantCulture), "İlave ring seferi başına km");
            t.Rows.Add("Varsayılan İş Günü", a.VarsayilanIsGunu.ToString("0.##", CultureInfo.InvariantCulture), "Takvimde gün bulunamazsa kullanılır");
            return t;
        }

        public static DataTable TakvimTablosu(IList<TakvimGunu> takvim, HakedisKurallari kurallar = null)
        {
            DataTable t = new DataTable("Takvim");
            t.Columns.Add("Tür", typeof(string));
            for (int ay = 1; ay <= 12; ay++)
                t.Columns.Add(ay.ToString(CultureInfo.InvariantCulture), typeof(decimal));

            List<string> turler = new List<string>();
            if (kurallar != null && kurallar.HizmetTurleri != null)
            {
                foreach (HizmetTuru h in kurallar.HizmetTurleri)
                {
                    if (!string.IsNullOrWhiteSpace(h.TakvimTuru) && !turler.Any(x => MetinYardimcisi.AyniMi(x, h.TakvimTuru)))
                        turler.Add(h.TakvimTuru.Trim().ToUpperInvariant());
                }
            }
            if (takvim != null)
            {
                foreach (TakvimGunu g in takvim)
                {
                    if (!string.IsNullOrWhiteSpace(g.Tur) && !turler.Any(x => MetinYardimcisi.AyniMi(x, g.Tur)))
                        turler.Add(g.Tur.Trim().ToUpperInvariant());
                }
            }
            if (turler.Count == 0)
            {
                turler.Add("NORMAL");
                turler.Add("VARDİYA 1");
                turler.Add("VARDİYA 2");
            }

            foreach (string tur in turler)
            {
                DataRow r = t.NewRow();
                r["Tür"] = tur;
                for (int ay = 1; ay <= 12; ay++)
                {
                    TakvimGunu kayit = takvim == null ? null :
                        (takvim.FirstOrDefault(x => MetinYardimcisi.AyniMi(x.Tur, tur) && x.Donem == ay)
                         ?? takvim.FirstOrDefault(x => MetinYardimcisi.AyniMi(x.Tur, tur) && !x.Donem.HasValue));
                    if (kayit != null)
                        r[ay.ToString(CultureInfo.InvariantCulture)] = kayit.Gun;
                    else
                        r[ay.ToString(CultureInfo.InvariantCulture)] = DBNull.Value;
                }
                t.Rows.Add(r);
            }
            return t;
        }

        public static List<TakvimGunu> TablodanTakvimOku(DataTable t)
        {
            List<TakvimGunu> sonuc = new List<TakvimGunu>();
            if (t == null)
                return sonuc;

            foreach (DataRow r in t.Rows)
            {
                if (r.RowState == DataRowState.Deleted)
                    continue;
                string tur = t.Columns.Contains("Tür") ? MetinYardimcisi.Metin(r["Tür"]) : (t.Columns.Count > 0 ? MetinYardimcisi.Metin(r[0]) : "");
                if (tur.Length == 0)
                    continue;
                for (int ay = 1; ay <= 12; ay++)
                {
                    string col = ay.ToString(CultureInfo.InvariantCulture);
                    if (!t.Columns.Contains(col))
                        continue;
                    decimal? gun = MetinYardimcisi.Sayi(r[col]);
                    if (gun.HasValue)
                        sonuc.Add(new TakvimGunu { Tur = tur, Donem = ay, Gun = gun.Value });
                }
            }
            return sonuc;
        }

        public static DataTable TarifelerTablosu(IList<BaremSatiri> baremler, HakedisKurallari kurallar = null)
        {
            DataTable t = new DataTable("Tarifeler");
            t.Columns.Add("Tarife", typeof(string));
            t.Columns.Add("Dönem", typeof(string));
            t.Columns.Add("Km", typeof(decimal));

            List<int> siniflar = SinifKapasiteleri(kurallar, baremler);
            foreach (int s in siniflar)
                t.Columns.Add(s.ToString(CultureInfo.InvariantCulture), typeof(decimal));

            if (baremler == null)
                return t;

            foreach (BaremSatiri b in baremler)
            {
                DataRow r = t.NewRow();
                r["Tarife"] = b.Tarife ?? "";
                r["Dönem"] = b.Donem.HasValue ? b.Donem.Value.ToString(CultureInfo.InvariantCulture) : "";
                r["Km"] = b.Km;
                foreach (int s in siniflar)
                {
                    decimal fiyat;
                    if (b.Fiyatlar.TryGetValue(s, out fiyat))
                        r[s.ToString(CultureInfo.InvariantCulture)] = fiyat;
                    else
                        r[s.ToString(CultureInfo.InvariantCulture)] = DBNull.Value;
                }
                t.Rows.Add(r);
            }
            return t;
        }

        public static List<BaremSatiri> TablodanTarifeleriOku(DataTable t, HakedisKurallari kurallar = null)
        {
            List<BaremSatiri> sonuc = new List<BaremSatiri>();
            if (t == null)
                return sonuc;

            Dictionary<int, int> sinifSutunlari = new Dictionary<int, int>();
            foreach (DataColumn c in t.Columns)
            {
                string ad = MetinYardimcisi.Anahtar(c.ColumnName);
                if (ad == "tarife" || ad == "donem" || ad == "ay" || ad == "km" || ad == "kilometre")
                    continue;
                int? sinif = MetinYardimcisi.Sinif(c.ColumnName, kurallar != null ? kurallar.AracSiniflari : null);
                if (sinif.HasValue && !sinifSutunlari.ContainsKey(sinif.Value))
                    sinifSutunlari[sinif.Value] = c.Ordinal;
            }

            foreach (DataRow r in t.Rows)
            {
                if (r.RowState == DataRowState.Deleted)
                    continue;
                string tarifeHam = t.Columns.Contains("Tarife") ? MetinYardimcisi.Metin(r["Tarife"]) : "";
                decimal? km = t.Columns.Contains("Km") ? MetinYardimcisi.Sayi(r["Km"]) : null;
                if (tarifeHam.Length == 0 || !km.HasValue)
                    continue;

                int? donem = t.Columns.Contains("Dönem") ? HakedisTabloEslestirici.AyNumarasi(r["Dönem"]) : null;
                BaremSatiri b = new BaremSatiri
                {
                    Tarife = Tarifeler.Standart(tarifeHam, kurallar != null ? kurallar.Tarifeler : null),
                    Donem = donem,
                    Km = km.Value
                };
                foreach (KeyValuePair<int, int> s in sinifSutunlari)
                {
                    decimal? f = MetinYardimcisi.Sayi(r[s.Value]);
                    if (f.HasValue)
                        b.Fiyatlar[s.Key] = f.Value;
                }
                sonuc.Add(b);
            }
            return sonuc;
        }

        public static DataTable AraclarTablosu(IList<Arac> araclar, HakedisKurallari kurallar = null)
        {
            DataTable t = new DataTable("Araclar");
            t.Columns.Add("Plaka", typeof(string));
            t.Columns.Add("Servis No", typeof(string));
            t.Columns.Add("Ad Soyad", typeof(string));
            t.Columns.Add("Telefon", typeof(string));
            t.Columns.Add("Bölge", typeof(string));
            t.Columns.Add("Araç Sınıfı", typeof(string));

            IList<HizmetTuru> turler = kurallar != null && kurallar.HizmetTurleri != null && kurallar.HizmetTurleri.Count > 0
                ? (IList<HizmetTuru>)kurallar.HizmetTurleri.Where(x => x.Aktif).ToList()
                : HizmetTurleri.Varsayilanlar();

            foreach (HizmetTuru h in turler)
            {
                t.Columns.Add(h.Kod + " Km", typeof(decimal));
                t.Columns.Add(h.Kod + " Tek Sefer", typeof(decimal));
            }
            t.Columns.Add("Teknokent Özel Barem", typeof(decimal));
            t.Columns.Add("Vardiya İlave Tek Sefer", typeof(decimal));

            if (araclar == null)
                return t;

            foreach (Arac a in araclar.OrderBy(x => x.Sira))
            {
                DataRow r = t.NewRow();
                r["Plaka"] = a.Plaka ?? "";
                r["Servis No"] = a.ServisNo ?? "";
                r["Ad Soyad"] = a.AdSoyad ?? "";
                r["Telefon"] = a.Telefon ?? "";
                r["Bölge"] = a.Bolge ?? "";
                r["Araç Sınıfı"] = a.Sinif.HasValue ? a.Sinif.Value.ToString(CultureInfo.InvariantCulture) : "";

                foreach (HizmetTuru h in turler)
                {
                    HizmetCalismasi c = null;
                    foreach (KeyValuePair<string, HizmetCalismasi> p in a.Calismalar)
                    {
                        if (MetinYardimcisi.AyniMi(p.Key, h.Kod))
                        {
                            c = p.Value;
                            break;
                        }
                    }
                    r[h.Kod + " Km"] = c != null && c.Km != 0m ? (object)c.Km : DBNull.Value;
                    r[h.Kod + " Tek Sefer"] = c != null && c.TekSefer != 0m ? (object)c.TekSefer : DBNull.Value;
                }

                r["Teknokent Özel Barem"] = a.TeknokentOzelBarem.HasValue ? (object)a.TeknokentOzelBarem.Value : DBNull.Value;
                r["Vardiya İlave Tek Sefer"] = a.VardiyaIlaveTekSefer != 0m ? (object)a.VardiyaIlaveTekSefer : DBNull.Value;
                t.Rows.Add(r);
            }
            return t;
        }

        public static DataTable HatlarTablosu(IList<Hat> hatlar)
        {
            DataTable t = new DataTable("Hatlar");
            t.Columns.Add("Hat No", typeof(string));
            t.Columns.Add("Hat Adı", typeof(string));
            t.Columns.Add("Km", typeof(decimal));
            if (hatlar != null)
            {
                foreach (Hat h in hatlar)
                    t.Rows.Add(h.HatNo ?? "", h.HatAdi ?? "", h.Km);
            }
            return t;
        }

        public static List<Hat> TablodanHatlariOku(DataTable t)
        {
            List<Hat> sonuc = new List<Hat>();
            if (t == null)
                return sonuc;
            foreach (DataRow r in t.Rows)
            {
                if (r.RowState == DataRowState.Deleted)
                    continue;
                string no = t.Columns.Contains("Hat No") ? MetinYardimcisi.Metin(r["Hat No"]) : "";
                decimal? km = t.Columns.Contains("Km") ? MetinYardimcisi.Sayi(r["Km"]) : null;
                if (no.Length == 0 || !km.HasValue)
                    continue;
                string ad = t.Columns.Contains("Hat Adı") ? MetinYardimcisi.Metin(r["Hat Adı"]) : "";
                sonuc.Add(new Hat { HatNo = no, HatAdi = ad, Km = km.Value });
            }
            return sonuc;
        }

        public static DataTable RingTablosu(IList<RingKaydi> kayitlar)
        {
            DataTable t = new DataTable("Ring");
            t.Columns.Add("Plaka", typeof(string));
            t.Columns.Add("Araç Sınıfı", typeof(string));
            t.Columns.Add("Günlük Km", typeof(decimal));
            t.Columns.Add("Gün Sayısı", typeof(decimal));
            t.Columns.Add("İlave Sefer", typeof(decimal));
            t.Columns.Add("İlave Km", typeof(decimal));
            t.Columns.Add("Açıklama", typeof(string));
            if (kayitlar != null)
            {
                foreach (RingKaydi r in kayitlar)
                {
                    t.Rows.Add(
                        r.Plaka ?? "",
                        r.Sinif.HasValue ? r.Sinif.Value.ToString(CultureInfo.InvariantCulture) : "",
                        r.GunlukKm,
                        r.GunSayisi,
                        r.IlaveSefer,
                        r.IlaveKm,
                        r.Aciklama ?? "");
                }
            }
            return t;
        }

        public static DataTable FazlaMesaiTablosu(IList<FazlaMesaiKaydi> kayitlar)
        {
            DataTable t = new DataTable("Fazla Mesai");
            t.Columns.Add("Tarih", typeof(string));
            t.Columns.Add("Dönem", typeof(string));
            t.Columns.Add("Plaka", typeof(string));
            t.Columns.Add("Hat No", typeof(string));
            t.Columns.Add("Km", typeof(decimal));
            t.Columns.Add("Araç Sınıfı", typeof(string));
            t.Columns.Add("Açıklama", typeof(string));
            if (kayitlar != null)
            {
                foreach (FazlaMesaiKaydi fm in kayitlar)
                {
                    t.Rows.Add(
                        fm.Tarih.HasValue ? fm.Tarih.Value.ToString("dd.MM.yyyy") : "",
                        fm.Donem.HasValue ? fm.Donem.Value.ToString(CultureInfo.InvariantCulture) : "",
                        fm.Plaka ?? "",
                        fm.HatNo ?? "",
                        fm.Km.HasValue ? (object)fm.Km.Value : DBNull.Value,
                        fm.Sinif.HasValue ? fm.Sinif.Value.ToString(CultureInfo.InvariantCulture) : "",
                        fm.Aciklama ?? "");
                }
            }
            return t;
        }

        public static DataTable EkstraTablosu(IList<EkstraCalisma> kayitlar)
        {
            DataTable t = new DataTable("Ekstra");
            t.Columns.Add("Plaka", typeof(string));
            t.Columns.Add("Açıklama", typeof(string));
            t.Columns.Add("Tarife", typeof(string));
            t.Columns.Add("Araç Sınıfı", typeof(string));
            t.Columns.Add("Km", typeof(decimal));
            t.Columns.Add("Tek Sefer", typeof(decimal));
            t.Columns.Add("Gün", typeof(decimal));
            t.Columns.Add("Sabit Tutar", typeof(decimal));
            t.Columns.Add("Kesinti", typeof(decimal));
            if (kayitlar != null)
            {
                foreach (EkstraCalisma e in kayitlar)
                {
                    t.Rows.Add(
                        e.Plaka ?? "",
                        e.Aciklama ?? "",
                        e.Tarife ?? "",
                        e.Sinif.HasValue ? e.Sinif.Value.ToString(CultureInfo.InvariantCulture) : "",
                        e.Km != 0m ? (object)e.Km : DBNull.Value,
                        e.TekSefer != 0m ? (object)e.TekSefer : DBNull.Value,
                        e.Gun != 0m ? (object)e.Gun : DBNull.Value,
                        e.SabitTutar.HasValue ? (object)e.SabitTutar.Value : DBNull.Value,
                        e.Kesinti != 0m ? (object)e.Kesinti : DBNull.Value);
                }
            }
            return t;
        }

        public static DataTable EkKalemlerTablosu(IList<EkKalem> kayitlar)
        {
            DataTable t = new DataTable("Ek Kalemler");
            t.Columns.Add("Plaka", typeof(string));
            t.Columns.Add("Tür", typeof(string));
            t.Columns.Add("Tutar", typeof(decimal));
            t.Columns.Add("Açıklama", typeof(string));
            if (kayitlar != null)
            {
                foreach (EkKalem k in kayitlar)
                    t.Rows.Add(k.Plaka ?? "", k.Tur ?? "", k.Tutar, k.Aciklama ?? "");
            }
            return t;
        }

        public static DataTable CalismaGunleriTablosu(IList<CalismaGunu> kayitlar)
        {
            DataTable t = new DataTable("Calisma Gunleri");
            t.Columns.Add("Plaka", typeof(string));
            t.Columns.Add("Tür", typeof(string));
            t.Columns.Add("Gün", typeof(decimal));
            if (kayitlar != null)
            {
                foreach (CalismaGunu g in kayitlar)
                    t.Rows.Add(g.Plaka ?? "", g.Tur ?? "", g.Gun);
            }
            return t;
        }

        /// <summary>DataSet içindeki tüm sayfaları düzenlenebilir çok sayfalı bir Excel (.xlsx) dosyasına kaydeder.</summary>
        public static void ExceleKaydet(DataSet ds, string yol)
        {
            using (XLWorkbook wb = new XLWorkbook())
            {
                foreach (DataTable dt in ds.Tables)
                {
                    IXLWorksheet ws = wb.Worksheets.Add(SayfaAdiTemizle(dt.TableName));
                    for (int c = 0; c < dt.Columns.Count; c++)
                        ws.Cell(1, c + 1).Value = dt.Columns[c].ColumnName;

                    IXLRange baslik = ws.Range(1, 1, 1, Math.Max(1, dt.Columns.Count));
                    baslik.Style.Font.Bold = true;
                    baslik.Style.Fill.BackgroundColor = XLColor.FromArgb(221, 235, 247);
                    baslik.Style.Border.BottomBorder = XLBorderStyleValues.Thin;

                    int satirNo = 2;
                    foreach (DataRow r in dt.Rows)
                    {
                        if (r.RowState == DataRowState.Deleted)
                            continue;
                        for (int c = 0; c < dt.Columns.Count; c++)
                        {
                            object v = r[c];
                            if (v == null || v == DBNull.Value)
                                continue;
                            IXLCell h = ws.Cell(satirNo, c + 1);
                            if (v is DateTime)
                            {
                                h.Value = (DateTime)v;
                                h.Style.DateFormat.Format = "dd.MM.yyyy";
                            }
                            else if (v is decimal)
                            {
                                h.Value = (double)(decimal)v;
                            }
                            else if (v is double)
                            {
                                h.Value = (double)v;
                            }
                            else if (v is int)
                            {
                                h.Value = (int)v;
                            }
                            else
                            {
                                string metin = v.ToString();
                                if (metin.Length > 0)
                                    h.Value = metin;
                            }
                        }
                        satirNo++;
                    }

                    ws.SheetView.FreezeRows(1);
                    ws.Columns(1, Math.Max(1, dt.Columns.Count)).AdjustToContents();
                    foreach (IXLColumn col in ws.Columns(1, Math.Max(1, dt.Columns.Count)))
                        col.Width = Math.Max(10, Math.Min(col.Width + 2, 48));
                }
                wb.SaveAs(yol);
            }
        }

        /// <summary>DataSet içindeki tüm tabloları JsonTabloKaynagi ile tekrar okunabilecek UTF-8 JSON biçiminde kaydeder.</summary>
        public static void JsonKaydet(DataSet ds, string yol)
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("{");
            int tabloSayisi = ds.Tables.Count;
            for (int ti = 0; ti < tabloSayisi; ti++)
            {
                DataTable dt = ds.Tables[ti];
                sb.Append("  \"").Append(JsonKacis(dt.TableName)).AppendLine("\": [");
                List<DataRow> satirlar = dt.Rows.Cast<DataRow>().Where(r => r.RowState != DataRowState.Deleted).ToList();
                for (int ri = 0; ri < satirlar.Count; ri++)
                {
                    DataRow r = satirlar[ri];
                    sb.Append("    { ");
                    List<string> alanlar = new List<string>();
                    foreach (DataColumn c in dt.Columns)
                    {
                        object v = r[c];
                        if (v == null || v == DBNull.Value)
                            continue;
                        string s = v.ToString();
                        if (s.Length == 0)
                            continue;
                        string jsonDeger;
                        if (v is decimal || v is double || v is float || v is int || v is long)
                            jsonDeger = Convert.ToDecimal(v, CultureInfo.InvariantCulture).ToString(CultureInfo.InvariantCulture);
                        else if (v is bool)
                            jsonDeger = ((bool)v) ? "true" : "false";
                        else
                            jsonDeger = "\"" + JsonKacis(s) + "\"";
                        alanlar.Add("\"" + JsonKacis(c.ColumnName) + "\": " + jsonDeger);
                    }
                    sb.Append(string.Join(", ", alanlar));
                    sb.Append(ri + 1 < satirlar.Count ? " }," : " }");
                    sb.AppendLine();
                }
                sb.Append(ti + 1 < tabloSayisi ? "  ]," : "  ]");
                sb.AppendLine();
            }
            sb.AppendLine("}");
            File.WriteAllText(yol, sb.ToString(), new UTF8Encoding(false));
        }

        private static string SayfaAdiTemizle(string ad)
        {
            if (string.IsNullOrWhiteSpace(ad))
                return "Sayfa";
            string s = ad;
            foreach (char yasak in new[] { '\\', '/', '?', '*', '[', ']', ':' })
                s = s.Replace(yasak.ToString(), " ");
            return s.Length > 31 ? s.Substring(0, 31) : s;
        }

        public static string JsonKacis(string s)
        {
            if (string.IsNullOrEmpty(s))
                return "";
            return s.Replace("\\", "\\\\").Replace("\"", "\\\"").Replace("\r", "\\r").Replace("\n", "\\n").Replace("\t", "\\t");
        }
    }
}
