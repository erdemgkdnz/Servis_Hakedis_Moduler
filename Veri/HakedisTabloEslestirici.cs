using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Linq;

namespace Servis_Hakedis_Uygulamasi
{
    /// <summary>
    /// Ham tabloları (DataSet) hakediş modeline çevirir. Tablonun türü önce adından, bulunamazsa sütunlarından anlaşılır.
    /// Sütunlar adlarına göre eşleşir; sıraları ve yazımları önemli değildir.
    /// </summary>
    public class HakedisTabloEslestirici
    {
        private readonly SutunEslestirmeAyarlari ayar;
        private HakedisVerisi veri;
        private string kaynakAdi;
        private Dictionary<string, Arac> araclar;

        public HakedisTabloEslestirici(SutunEslestirmeAyarlari ayar)
        {
            this.ayar = ayar ?? SutunEslestirmeAyarlari.Varsayilan();
        }

        public HakedisVerisi Cevir(DataSet tablolar, string kaynak)
        {
            veri = new HakedisVerisi();
            kaynakAdi = kaynak;
            araclar = new Dictionary<string, Arac>();

            // Araçlar önce okunur ki hizmet / gün tabloları araçlara bağlanabilsin
            List<KeyValuePair<string, DataTable>> sirali = new List<KeyValuePair<string, DataTable>>();
            foreach (DataTable t in tablolar.Tables)
            {
                if (t.Rows.Count == 0 && t.Columns.Count == 0)
                    continue;

                // Açıklama / not sayfaları sessizce atlanır
                string adAnahtari = MetinYardimcisi.Anahtar(t.TableName);
                if (adAnahtari == "aciklama" || adAnahtari == "aciklamalar" || adAnahtari == "notlar" || adAnahtari == "bilgi" || adAnahtari == "okubeni")
                    continue;

                string tur = TabloTurunuBul(t);
                if (tur == null)
                {
                    veri.Uyarilar.Add(new Uyari(UyariSeviyesi.Bilgi, "Kaynak",
                        kaynakAdi + " → \"" + t.TableName + "\" tablosunun ne olduğu anlaşılamadı; atlandı. (Sütunlar: "
                        + string.Join(", ", t.Columns.Cast<DataColumn>().Take(8).Select(c => c.ColumnName)) + ")"));
                    continue;
                }
                sirali.Add(new KeyValuePair<string, DataTable>(tur, t));
            }

            foreach (KeyValuePair<string, DataTable> p in sirali.OrderBy(x => x.Key == VeriSetleri.Araclar ? 0 : 1))
            {
                Tablo t = new Tablo(p.Value, p.Key, ayar);
                switch (p.Key)
                {
                    case VeriSetleri.Ayarlar: AyarlariOku(t); break;
                    case VeriSetleri.Takvim: TakvimOku(t); break;
                    case VeriSetleri.Tarifeler: TarifeleriOku(t); break;
                    case VeriSetleri.Araclar: AraclariOku(t); break;
                    case VeriSetleri.AracHizmetleri: HizmetleriOku(t); break;
                    case VeriSetleri.Hatlar: HatlariOku(t); break;
                    case VeriSetleri.Ring: RingOku(t); break;
                    case VeriSetleri.FazlaMesai: FazlaMesaiOku(t); break;
                    case VeriSetleri.Ekstra: EkstraOku(t); break;
                    case VeriSetleri.EkKalemler: EkKalemleriOku(t); break;
                    case VeriSetleri.CalismaGunleri: CalismaGunleriniOku(t); break;
                }
            }

            return veri;
        }

        // ------------------------------------------------------------------ tablo türü

        private string TabloTurunuBul(DataTable t)
        {
            string ada = ayar.TabloAdiniBul(t.TableName);
            if (ada != null)
            {
                // "Araclar" adlı tabloda "Hizmet" sütunu varsa uzun biçimdir
                if (ada == VeriSetleri.Araclar && new Tablo(t, VeriSetleri.AracHizmetleri, ayar).Var("Tur") && new Tablo(t, VeriSetleri.AracHizmetleri, ayar).Var("Km"))
                    return VeriSetleri.AracHizmetleri;
                return ada;
            }

            Func<string, string[], bool> hepsi = (set, alanlar) =>
            {
                Tablo tb = new Tablo(t, set, ayar);
                return alanlar.All(tb.Var);
            };

            if (hepsi(VeriSetleri.Ayarlar, new[] { "Ad", "Deger" })) return VeriSetleri.Ayarlar;
            if (hepsi(VeriSetleri.Tarifeler, new[] { "Tarife", "Km" })) return VeriSetleri.Tarifeler;
            if (hepsi(VeriSetleri.FazlaMesai, new[] { "Plaka", "Tarih" })) return VeriSetleri.FazlaMesai;
            if (hepsi(VeriSetleri.Ring, new[] { "Plaka", "GunlukKm" }) && new Tablo(t, VeriSetleri.Ring, ayar).SutunVar("gunlukkm")) return VeriSetleri.Ring;
            if (hepsi(VeriSetleri.AracHizmetleri, new[] { "Plaka", "Tur", "Km", "TekSefer" })) return VeriSetleri.AracHizmetleri;
            if (hepsi(VeriSetleri.Araclar, new[] { "Plaka" }) && HizmetSutunuVar(new Tablo(t, VeriSetleri.Araclar, ayar))) return VeriSetleri.Araclar;
            if (hepsi(VeriSetleri.Ekstra, new[] { "Plaka", "SabitTutar" }) && hepsi(VeriSetleri.Ekstra, new[] { "Kesinti" })) return VeriSetleri.Ekstra;
            if (hepsi(VeriSetleri.EkKalemler, new[] { "Plaka", "Tur", "Tutar" })) return VeriSetleri.EkKalemler;
            if (hepsi(VeriSetleri.CalismaGunleri, new[] { "Plaka", "Gun" })) return VeriSetleri.CalismaGunleri;
            if (hepsi(VeriSetleri.Hatlar, new[] { "HatNo", "Km" })) return VeriSetleri.Hatlar;
            if (hepsi(VeriSetleri.Takvim, new[] { "Tur", "Gun" })) return VeriSetleri.Takvim;
            if (hepsi(VeriSetleri.Araclar, new[] { "Plaka", "Sinif" })) return VeriSetleri.Araclar;
            return null;
        }

        private static bool HizmetSutunuVar(Tablo t)
        {
            return HizmetTurleri.Tumu.Any(h => t.Sutun(HizmetKmAdlari(h)) >= 0) || t.Var("Km");
        }

        // ------------------------------------------------------------------ ayarlar

        private void AyarlariOku(Tablo t)
        {
            HakedisAyarlari a = veri.Ayarlar;
            a.Kaynak = kaynakAdi;

            if (t.Var("Ad") && t.Var("Deger"))
            {
                foreach (DataRow r in t.Satirlar)
                    AyarUygula(a, MetinYardimcisi.Metin(t.Deger(r, "Ad")), t.Deger(r, "Deger"));
                return;
            }

            // Tek satırlık biçim: her sütun bir ayar
            if (t.Satirlar.Count == 0)
                return;
            DataRow ilk = t.Satirlar[0];
            foreach (DataColumn c in t.Veri.Columns)
                AyarUygula(a, c.ColumnName, ilk[c]);
        }

        private void AyarUygula(HakedisAyarlari a, string ad, object deger)
        {
            string k = MetinYardimcisi.Anahtar(ad);
            if (k.Length == 0 || deger == null || deger == DBNull.Value || MetinYardimcisi.Metin(deger).Length == 0)
                return;

            Func<string, bool> esit = alan => ayar.AlanAdlari(VeriSetleri.Ayarlar, alan).Contains(k);

            if (esit("Donem"))
            {
                int? ay = AyNumarasi(deger);
                if (ay.HasValue) a.Donem = ay.Value;
                else Uyar("Ayarlar", "Dönem okunamadı: " + MetinYardimcisi.Metin(deger));
            }
            else if (esit("Yil"))
            {
                int? yil = MetinYardimcisi.TamSayi(deger);
                if (yil.HasValue) a.Yil = yil.Value;
            }
            else if (esit("KdvOrani"))
            {
                decimal? o = Oran(deger);
                if (o.HasValue) a.KdvOrani = o.Value;
            }
            else if (esit("TevkifatOrani"))
            {
                decimal? o = Oran(deger);
                if (o.HasValue) a.TevkifatOrani = o.Value;
            }
            else if (esit("RingIlaveSeferKm"))
            {
                decimal? s = MetinYardimcisi.Sayi(deger);
                if (s.HasValue) a.RingIlaveSeferKm = s.Value;
            }
            else if (esit("VarsayilanIsGunu"))
            {
                decimal? s = MetinYardimcisi.Sayi(deger);
                if (s.HasValue) a.VarsayilanIsGunu = s.Value;
            }
            else if (k.StartsWith("ring"))
            {
                // "Ring Km Ücreti 46", "Ring Otobüs" ...
                int? sinif = MetinYardimcisi.Sinif(k.Substring(4));
                decimal? s = MetinYardimcisi.Sayi(deger);
                if (sinif.HasValue && s.HasValue)
                    a.RingKmUcretleri[sinif.Value] = s.Value;
                else
                    Uyar("Ayarlar", "\"" + ad + "\" ayarında araç sınıfı veya ücret okunamadı.");
            }
        }

        /// <summary>"%20", "20", "0,20", "5/10" → oran (0,20 / 0,50).</summary>
        public static decimal? Oran(object deger)
        {
            string s = MetinYardimcisi.Metin(deger);
            int bolu = s.IndexOf('/');
            if (bolu > 0)
            {
                decimal? pay = MetinYardimcisi.Sayi(s.Substring(0, bolu));
                decimal? payda = MetinYardimcisi.Sayi(s.Substring(bolu + 1));
                if (pay.HasValue && payda.HasValue && payda.Value != 0)
                    return pay.Value / payda.Value;
                return null;
            }
            decimal? o = MetinYardimcisi.Sayi(deger);
            if (!o.HasValue)
                return null;
            return o.Value > 1m ? o.Value / 100m : o.Value;
        }

        private static readonly string[] AyAdlari =
        {
            "ocak", "subat", "mart", "nisan", "mayis", "haziran", "temmuz", "agustos", "eylul", "ekim", "kasim", "aralik"
        };

        /// <summary>1-12 arası sayı, Türkçe ay adı ("Aralık") veya tarih → ay numarası.</summary>
        public static int? AyNumarasi(object deger)
        {
            if (deger is DateTime)
                return ((DateTime)deger).Month;

            string k = MetinYardimcisi.Anahtar(MetinYardimcisi.Metin(deger));
            for (int i = 0; i < AyAdlari.Length; i++)
            {
                if (k == AyAdlari[i] || (k.Length >= 3 && AyAdlari[i].StartsWith(k)))
                    return i + 1;
            }

            int? ay = MetinYardimcisi.TamSayi(deger);
            if (ay.HasValue && ay.Value >= 1 && ay.Value <= 12)
                return ay;

            DateTime? t = MetinYardimcisi.Tarih(deger);
            return t.HasValue ? t.Value.Month : (int?)null;
        }

        // ------------------------------------------------------------------ takvim

        private void TakvimOku(Tablo t)
        {
            // Geniş biçim: Tür | 1 | 2 | ... | 12  (veya Ocak | Şubat ...)
            Dictionary<int, int> aySutunlari = new Dictionary<int, int>();
            foreach (DataColumn c in t.Veri.Columns)
            {
                string k = MetinYardimcisi.Anahtar(c.ColumnName);
                int? ay = (k.Length > 0 && k.All(char.IsDigit)) || AyAdlari.Contains(k) ? AyNumarasi(c.ColumnName) : null;
                if (ay.HasValue && !aySutunlari.ContainsKey(ay.Value))
                    aySutunlari[ay.Value] = c.Ordinal;
            }

            foreach (DataRow r in t.Satirlar)
            {
                string tur = MetinYardimcisi.Metin(t.Deger(r, "Tur"));
                if (tur.Length == 0)
                    continue;

                if (aySutunlari.Count >= 2 && !t.Var("Gun"))
                {
                    foreach (KeyValuePair<int, int> ay in aySutunlari)
                    {
                        decimal? gun = MetinYardimcisi.Sayi(r[ay.Value]);
                        if (gun.HasValue)
                            veri.Takvim.Add(new TakvimGunu { Donem = ay.Key, Tur = tur, Gun = gun.Value });
                    }
                }
                else
                {
                    decimal? gun = MetinYardimcisi.Sayi(t.Deger(r, "Gun"));
                    if (!gun.HasValue)
                        continue;
                    veri.Takvim.Add(new TakvimGunu { Donem = AyNumarasi(t.Deger(r, "Donem")), Tur = tur, Gun = gun.Value });
                }
            }
        }

        // ------------------------------------------------------------------ tarifeler

        private void TarifeleriOku(Tablo t)
        {
            // Geniş biçim: sınıf sütunları (46 / 27 / 19 veya Otobüs / Midibüs / Minibüs)
            Dictionary<int, int> sinifSutunlari = new Dictionary<int, int>();
            HashSet<int> bilinenler = new HashSet<int>(new[] { "Tarife", "Donem", "Km", "Fiyat", "Sinif", "Aciklama" }
                                                      .Select(t.Sutun).Where(i => i >= 0));
            foreach (DataColumn c in t.Veri.Columns)
            {
                if (bilinenler.Contains(c.Ordinal))
                    continue;
                string k = MetinYardimcisi.Anahtar(c.ColumnName);
                bool sinifAdi = k.All(char.IsDigit) || k.Contains("otobus") || k.Contains("midibus") || k.Contains("minibus");
                int? sinif = sinifAdi ? MetinYardimcisi.Sinif(c.ColumnName) : null;
                if (sinif.HasValue && !sinifSutunlari.ContainsKey(sinif.Value))
                    sinifSutunlari[sinif.Value] = c.Ordinal;
            }

            bool uzun = t.Var("Fiyat") && t.Var("Sinif");
            if (!uzun && sinifSutunlari.Count == 0)
            {
                Uyar("Tarifeler", "\"" + t.Veri.TableName + "\" tablosunda fiyat sütunu bulunamadı (46/27/19, Otobüs/Midibüs/Minibüs veya Sınıf + Fiyat).");
                return;
            }

            string varsayilanTarife = Tarifeler.Standart(t.Veri.TableName);
            bool tabloAdiTarife = varsayilanTarife == Tarifeler.Normal || varsayilanTarife == Tarifeler.Vardiya
                                  || varsayilanTarife == Tarifeler.Teknokent || varsayilanTarife == Tarifeler.FazlaMesai;
            if (!t.Var("Tarife") && !tabloAdiTarife)
            {
                Uyar("Tarifeler", "\"" + t.Veri.TableName + "\" tablosunda Tarife sütunu yok; satırlar NORMAL tarife kabul edildi.");
                varsayilanTarife = Tarifeler.Normal;
            }

            Dictionary<string, BaremSatiri> satirlar = new Dictionary<string, BaremSatiri>();
            int atlanan = 0;

            foreach (DataRow r in t.Satirlar)
            {
                string tarife = t.Var("Tarife") ? Tarifeler.Standart(MetinYardimcisi.Metin(t.Deger(r, "Tarife"))) : varsayilanTarife;
                decimal? km = MetinYardimcisi.Sayi(t.Deger(r, "Km"));
                if (tarife.Length == 0 || !km.HasValue)
                {
                    if (tarife.Length > 0) atlanan++;
                    continue;
                }
                int? donem = t.Var("Donem") ? AyNumarasi(t.Deger(r, "Donem")) : null;

                string anahtar = tarife + "|" + donem + "|" + km.Value.ToString(CultureInfo.InvariantCulture);
                BaremSatiri satir;
                if (!satirlar.TryGetValue(anahtar, out satir))
                {
                    satir = new BaremSatiri { Tarife = tarife, Donem = donem, Km = km.Value };
                    satirlar[anahtar] = satir;
                    veri.Baremler.Add(satir);
                }

                if (uzun)
                {
                    int? sinif = MetinYardimcisi.Sinif(t.Deger(r, "Sinif"));
                    decimal? fiyat = MetinYardimcisi.Sayi(t.Deger(r, "Fiyat"));
                    if (sinif.HasValue && fiyat.HasValue)
                        satir.Fiyatlar[sinif.Value] = fiyat.Value;
                }
                else
                {
                    foreach (KeyValuePair<int, int> s in sinifSutunlari)
                    {
                        decimal? fiyat = MetinYardimcisi.Sayi(r[s.Value]);
                        if (fiyat.HasValue)
                            satir.Fiyatlar[s.Key] = fiyat.Value;
                    }
                }
            }

            if (atlanan > 0)
                veri.Uyarilar.Add(new Uyari(UyariSeviyesi.Bilgi, "Tarifeler", t.Veri.TableName + ": km'si olmayan " + atlanan + " satır atlandı (örn. eski fiyat listesindeki \"Boş Sefer\")."));
        }

        // ------------------------------------------------------------------ araçlar

        private static IList<string> HizmetKmAdlari(HizmetTuru h)
        {
            string k = MetinYardimcisi.Anahtar(h.Kod);
            return new[] { k + "km", k + "kilometre", k + "mesafe" };
        }

        private static IList<string> HizmetTekAdlari(HizmetTuru h)
        {
            string k = MetinYardimcisi.Anahtar(h.Kod);
            return new[] { k + "teksefer", k + "tekseferi", k + "tek", k + "sefer", k + "seferi", k + "sefersayisi" };
        }

        private Arac AracAl(string plaka, bool olustur)
        {
            string k = MetinYardimcisi.PlakaAnahtari(plaka);
            if (k.Length == 0)
                return null;
            Arac a;
            if (araclar.TryGetValue(k, out a))
                return a;
            if (!olustur)
                return null;
            a = new Arac { Plaka = MetinYardimcisi.PlakaDuzenle(plaka), Sira = veri.Araclar.Count + 1 };
            araclar[k] = a;
            veri.Araclar.Add(a);
            return a;
        }

        private void AraclariOku(Tablo t)
        {
            if (!t.Var("Plaka"))
            {
                Uyar("Araçlar", "\"" + t.Veri.TableName + "\" tablosunda Plaka sütunu bulunamadı.");
                return;
            }

            Dictionary<HizmetTuru, int[]> hizmetSutunlari = new Dictionary<HizmetTuru, int[]>();
            foreach (HizmetTuru h in HizmetTurleri.Tumu)
            {
                int km = t.Sutun(HizmetKmAdlari(h));
                int tek = t.Sutun(HizmetTekAdlari(h));
                if (km >= 0 || tek >= 0)
                    hizmetSutunlari[h] = new[] { km, tek };
            }

            // Yalnızca "Km" ve "Tek Sefer" sütunu varsa NORMAL hizmet kabul edilir
            if (hizmetSutunlari.Count == 0 && t.Var("Km"))
            {
                Tablo hz = new Tablo(t.Veri, VeriSetleri.AracHizmetleri, ayar);
                hizmetSutunlari[HizmetTurleri.Bul(HizmetTurleri.Normal)] = new[] { t.Sutun("Km"), hz.Sutun("TekSefer") };
            }

            foreach (DataRow r in t.Satirlar)
            {
                string plaka = MetinYardimcisi.Metin(t.Deger(r, "Plaka"));
                if (plaka.Length == 0)
                    continue;

                Arac a = AracAl(plaka, true);
                Doldur(a, t, r);

                foreach (KeyValuePair<HizmetTuru, int[]> h in hizmetSutunlari)
                {
                    decimal km = h.Value[0] >= 0 ? MetinYardimcisi.SayiVeyaSifir(r[h.Value[0]]) : 0m;
                    decimal tek = h.Value[1] >= 0 ? MetinYardimcisi.SayiVeyaSifir(r[h.Value[1]]) : 0m;
                    if (km == 0m && tek == 0m)
                        continue;
                    a.Calismalar[h.Key.Kod] = new HizmetCalismasi { TurKodu = h.Key.Kod, Km = km, TekSefer = tek };
                }
            }
        }

        private void Doldur(Arac a, Tablo t, DataRow r)
        {
            string s;
            if ((s = MetinYardimcisi.Metin(t.Deger(r, "ServisNo"))).Length > 0) a.ServisNo = s;
            if ((s = MetinYardimcisi.Metin(t.Deger(r, "AdSoyad"))).Length > 0) a.AdSoyad = s;
            if ((s = MetinYardimcisi.Metin(t.Deger(r, "Telefon"))).Length > 0) a.Telefon = s;
            if ((s = MetinYardimcisi.Metin(t.Deger(r, "Bolge"))).Length > 0) a.Bolge = s;

            object sinifHam = t.Deger(r, "Sinif");
            int? sinif = MetinYardimcisi.Sinif(sinifHam);
            if (sinif.HasValue) a.Sinif = sinif;
            else if (MetinYardimcisi.Metin(sinifHam).Length > 0)
                Uyar("Araçlar", "Araç sınıfı tanınmadı: \"" + MetinYardimcisi.Metin(sinifHam) + "\"", a.Plaka);

            decimal? ozel = MetinYardimcisi.Sayi(t.Deger(r, "TeknokentOzelBarem"));
            if (ozel.HasValue) a.TeknokentOzelBarem = ozel;

            decimal? ilave = MetinYardimcisi.Sayi(t.Deger(r, "VardiyaIlaveTekSefer"));
            if (ilave.HasValue) a.VardiyaIlaveTekSefer = ilave.Value;
        }

        /// <summary>Kısa kodları da tanır: N, V1, V2, T, "Vardiya" (= Vardiya 1), "Akıncı" (= Normal).</summary>
        public static HizmetTuru HizmetBul(string ad)
        {
            HizmetTuru h = HizmetTurleri.Bul(ad);
            if (h != null)
                return h;

            string k = MetinYardimcisi.Anahtar(ad);
            switch (k)
            {
                case "n": case "akinci": case "normalmesai": case "mesai": return HizmetTurleri.Bul(HizmetTurleri.Normal);
                case "n1": return HizmetTurleri.Bul(HizmetTurleri.Normal1);
                case "n2": case "vardiyayardim": return HizmetTurleri.Bul(HizmetTurleri.Normal2);
                case "v": case "v1": case "vardiya": return HizmetTurleri.Bul(HizmetTurleri.Vardiya1);
                case "v2": return HizmetTurleri.Bul(HizmetTurleri.Vardiya2);
                case "t": case "tk": case "tekno": return HizmetTurleri.Bul(HizmetTurleri.Teknokent);
            }
            return null;
        }

        private void HizmetleriOku(Tablo t)
        {
            Tablo arac = new Tablo(t.Veri, VeriSetleri.Araclar, ayar);
            foreach (DataRow r in t.Satirlar)
            {
                string plaka = MetinYardimcisi.Metin(t.Deger(r, "Plaka"));
                if (plaka.Length == 0)
                    continue;

                Arac a = AracAl(plaka, true);
                Doldur(a, arac, r);

                string turAdi = MetinYardimcisi.Metin(t.Deger(r, "Tur"));
                HizmetTuru h = HizmetBul(turAdi);
                if (h == null)
                {
                    Uyar("Araç hizmetleri", "Hizmet türü tanınmadı: \"" + turAdi + "\" (beklenen: " + string.Join(", ", HizmetTurleri.Tumu.Select(x => x.Kod)) + ")", plaka);
                    continue;
                }

                decimal km = MetinYardimcisi.SayiVeyaSifir(t.Deger(r, "Km"));
                decimal tek = MetinYardimcisi.SayiVeyaSifir(t.Deger(r, "TekSefer"));

                HizmetCalismasi mevcut;
                if (a.Calismalar.TryGetValue(h.Kod, out mevcut))
                {
                    if (mevcut.Km == km)
                    {
                        mevcut.TekSefer += tek;
                        continue;
                    }
                    Uyar("Araç hizmetleri", h.Kod + " hizmeti iki kez farklı km ile girilmiş (" + mevcut.Km + " / " + km + "); ilki kullanıldı.", plaka);
                    continue;
                }
                a.Calismalar[h.Kod] = new HizmetCalismasi { TurKodu = h.Kod, Km = km, TekSefer = tek };
            }
        }

        // ------------------------------------------------------------------ diğer tablolar

        private void HatlariOku(Tablo t)
        {
            foreach (DataRow r in t.Satirlar)
            {
                string no = MetinYardimcisi.Metin(t.Deger(r, "HatNo"));
                decimal? km = MetinYardimcisi.Sayi(t.Deger(r, "Km"));
                if (no.Length == 0 || !km.HasValue)
                    continue;
                veri.Hatlar.Add(new Hat { HatNo = no, HatAdi = MetinYardimcisi.Metin(t.Deger(r, "HatAdi")), Km = km.Value });
            }
        }

        private void RingOku(Tablo t)
        {
            foreach (DataRow r in t.Satirlar)
            {
                string plaka = MetinYardimcisi.Metin(t.Deger(r, "Plaka"));
                decimal km = MetinYardimcisi.SayiVeyaSifir(t.Deger(r, "GunlukKm"));
                if (plaka.Length == 0 && km == 0m)
                    continue;
                veri.RingKayitlari.Add(new RingKaydi
                {
                    Plaka = plaka,
                    Sinif = MetinYardimcisi.Sinif(t.Deger(r, "Sinif")),
                    GunlukKm = km,
                    GunSayisi = MetinYardimcisi.SayiVeyaSifir(t.Deger(r, "GunSayisi")),
                    IlaveSefer = MetinYardimcisi.SayiVeyaSifir(t.Deger(r, "IlaveSefer")),
                    IlaveKm = MetinYardimcisi.SayiVeyaSifir(t.Deger(r, "IlaveKm")),
                    Aciklama = MetinYardimcisi.Metin(t.Deger(r, "Aciklama"))
                });
            }
        }

        private void FazlaMesaiOku(Tablo t)
        {
            foreach (DataRow r in t.Satirlar)
            {
                string plaka = MetinYardimcisi.Metin(t.Deger(r, "Plaka"));
                DateTime? tarih = MetinYardimcisi.Tarih(t.Deger(r, "Tarih"));
                string hat = MetinYardimcisi.Metin(t.Deger(r, "HatNo"));
                if (plaka.Length == 0 && !tarih.HasValue && hat.Length == 0)
                    continue;
                veri.FazlaMesaiKayitlari.Add(new FazlaMesaiKaydi
                {
                    Plaka = plaka,
                    Tarih = tarih,
                    Donem = tarih.HasValue ? tarih.Value.Month : AyNumarasi(t.Deger(r, "Donem")),
                    HatNo = hat,
                    Km = MetinYardimcisi.Sayi(t.Deger(r, "Km")),
                    Sinif = MetinYardimcisi.Sinif(t.Deger(r, "Sinif")),
                    Aciklama = MetinYardimcisi.Metin(t.Deger(r, "Aciklama"))
                });
            }
        }

        private void EkstraOku(Tablo t)
        {
            foreach (DataRow r in t.Satirlar)
            {
                string plaka = MetinYardimcisi.Metin(t.Deger(r, "Plaka"));
                decimal? sabit = MetinYardimcisi.Sayi(t.Deger(r, "SabitTutar"));
                decimal km = MetinYardimcisi.SayiVeyaSifir(t.Deger(r, "Km"));
                decimal kesinti = MetinYardimcisi.SayiVeyaSifir(t.Deger(r, "Kesinti"));
                if (!sabit.HasValue && km == 0m && kesinti == 0m)
                    continue;

                string tarife = MetinYardimcisi.Metin(t.Deger(r, "Tarife"));
                veri.EkstraCalismalar.Add(new EkstraCalisma
                {
                    Plaka = plaka,
                    Aciklama = MetinYardimcisi.Metin(t.Deger(r, "Aciklama")),
                    Tarife = tarife.Length > 0 ? Tarifeler.Standart(tarife) : Tarifeler.Vardiya,
                    Sinif = MetinYardimcisi.Sinif(t.Deger(r, "Sinif")),
                    Km = km,
                    TekSefer = MetinYardimcisi.SayiVeyaSifir(t.Deger(r, "TekSefer")),
                    Gun = MetinYardimcisi.SayiVeyaSifir(t.Deger(r, "Gun")),
                    SabitTutar = sabit,
                    Kesinti = kesinti
                });
            }
        }

        private void EkKalemleriOku(Tablo t)
        {
            // Tablo adı "Kesintiler" / "Vardiya Yardım" ise Tür sütunu olmasa da tür adından anlaşılır
            string varsayilanTur = t.Veri.TableName;
            foreach (DataRow r in t.Satirlar)
            {
                string plaka = MetinYardimcisi.Metin(t.Deger(r, "Plaka"));
                decimal? tutar = MetinYardimcisi.Sayi(t.Deger(r, "Tutar"));
                if (plaka.Length == 0 && !tutar.HasValue)
                    continue;
                string tur = MetinYardimcisi.Metin(t.Deger(r, "Tur"));
                veri.EkKalemler.Add(new EkKalem
                {
                    Plaka = plaka,
                    Tur = tur.Length > 0 ? tur : varsayilanTur,
                    Tutar = tutar ?? 0m,
                    Aciklama = MetinYardimcisi.Metin(t.Deger(r, "Aciklama"))
                });
            }
        }

        private void CalismaGunleriniOku(Tablo t)
        {
            // Geniş biçim: Plaka | Normal | Vardiya | Teknokent
            Dictionary<string, int> grupSutunlari = new Dictionary<string, int>();
            foreach (DataColumn c in t.Veri.Columns)
            {
                string k = MetinYardimcisi.Anahtar(c.ColumnName);
                string grup = null;
                if (HizmetTurleri.Bul(c.ColumnName) != null) grup = HizmetTurleri.Bul(c.ColumnName).Kod;
                else if (k == "normal" || k.EndsWith("normal")) grup = HizmetTurleri.GrupNormal;
                else if (k == "vardiya" || k.EndsWith("vardiya")) grup = HizmetTurleri.GrupVardiya;
                else if (k == "teknokent" || k.EndsWith("teknokent")) grup = HizmetTurleri.GrupTeknokent;
                if (grup != null && !grupSutunlari.ContainsKey(grup))
                    grupSutunlari[grup] = c.Ordinal;
            }

            foreach (DataRow r in t.Satirlar)
            {
                string plaka = MetinYardimcisi.Metin(t.Deger(r, "Plaka"));
                if (plaka.Length == 0)
                    continue;

                if (t.Var("Tur") && t.Var("Gun"))
                {
                    decimal? gun = MetinYardimcisi.Sayi(t.Deger(r, "Gun"));
                    string tur = MetinYardimcisi.Metin(t.Deger(r, "Tur"));
                    if (gun.HasValue && tur.Length > 0)
                        veri.CalismaGunleri.Add(new CalismaGunu { Plaka = plaka, Tur = tur, Gun = gun.Value });
                    continue;
                }

                if (grupSutunlari.Count == 0 && t.Var("Gun"))
                {
                    decimal? gun = MetinYardimcisi.Sayi(t.Deger(r, "Gun"));
                    if (gun.HasValue)
                        foreach (string g in new[] { HizmetTurleri.GrupNormal, HizmetTurleri.GrupVardiya, HizmetTurleri.GrupTeknokent })
                            veri.CalismaGunleri.Add(new CalismaGunu { Plaka = plaka, Tur = g, Gun = gun.Value });
                    continue;
                }

                foreach (KeyValuePair<string, int> g in grupSutunlari)
                {
                    decimal? gun = MetinYardimcisi.Sayi(r[g.Value]);
                    if (gun.HasValue)
                        veri.CalismaGunleri.Add(new CalismaGunu { Plaka = plaka, Tur = g.Key, Gun = gun.Value });
                }
            }
        }

        private void Uyar(string konu, string mesaj, string plaka = null)
        {
            veri.Uyarilar.Add(new Uyari(UyariSeviyesi.Uyari, konu, kaynakAdi + ": " + mesaj, plaka));
        }

        // ------------------------------------------------------------------ tablo yardımcı sınıfı

        /// <summary>Bir DataTable'ın sütunlarını alan adlarına göre bulan küçük yardımcı.</summary>
        public class Tablo
        {
            private readonly Dictionary<string, int> sutunlar = new Dictionary<string, int>();
            private readonly Dictionary<string, int> alanOnbellek = new Dictionary<string, int>();
            private readonly string veriSeti;
            private readonly SutunEslestirmeAyarlari ayar;

            public Tablo(DataTable veri, string veriSeti, SutunEslestirmeAyarlari ayar)
            {
                Veri = veri;
                this.veriSeti = veriSeti;
                this.ayar = ayar;
                foreach (DataColumn c in veri.Columns)
                {
                    string k = MetinYardimcisi.Anahtar(c.ColumnName);
                    if (k.Length > 0 && !sutunlar.ContainsKey(k))
                        sutunlar[k] = c.Ordinal;
                }
                Satirlar = veri.Rows.Cast<DataRow>().Where(r => !BosSatir(r)).ToList();
            }

            public DataTable Veri { get; private set; }
            public List<DataRow> Satirlar { get; private set; }

            public bool SutunVar(string anahtar)
            {
                return sutunlar.ContainsKey(anahtar);
            }

            public int Sutun(IList<string> adlar)
            {
                foreach (string ad in adlar)
                {
                    int i;
                    if (sutunlar.TryGetValue(ad, out i))
                        return i;
                }
                return -1;
            }

            public int Sutun(string alan)
            {
                int i;
                if (!alanOnbellek.TryGetValue(alan, out i))
                {
                    i = Sutun(ayar.AlanAdlari(veriSeti, alan));
                    alanOnbellek[alan] = i;
                }
                return i;
            }

            public bool Var(string alan)
            {
                return Sutun(alan) >= 0;
            }

            public object Deger(DataRow r, string alan)
            {
                int i = Sutun(alan);
                return i >= 0 ? r[i] : null;
            }

            private static bool BosSatir(DataRow r)
            {
                foreach (object o in r.ItemArray)
                {
                    if (MetinYardimcisi.Metin(o).Length > 0)
                        return false;
                }
                return true;
            }
        }
    }
}
