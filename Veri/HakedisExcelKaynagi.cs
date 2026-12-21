using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;
using ClosedXML.Excel;

namespace Servis_Hakedis_Uygulamasi
{
    /// <summary>
    /// Mevcut HAKEDIS_2026.xlsm düzenindeki çalışma kitabını doğrudan okur. Hesaplanmış (formül) hücreler kullanılmaz;
    /// yalnızca girdi hücreleri okunur, hesap uygulamada Excel formüllerinin aynısıyla yapılır.
    ///
    /// Okunan sayfalar:
    ///   AYARLAR    : dönem (E5), aylık iş günleri (J1:V6), barem tabloları (11. satır başlıkları), ring km ücretleri,
    ///                hat listesi (HAT NO / HAT ADI / KM), araca özel teknokent baremi (AM:AN)
    ///   BAŞLIKLAR  : araç bilgileri, hizmet km / tek sefer sütunları, hafta sonu ilave seferleri
    ///   TUTAR      : plakaya özel "erken çıkış gün sayısı" (I/J/K)
    ///   RING, FMESAI, EXSTRA FARKLI ÇALIŞMA 1/2, VARDIYA_YARDIM
    /// Sütunlar başlık metniyle bulunur; başlık bulunamazsa şablondaki sütun konumu kullanılır.
    /// </summary>
    public class HakedisExcelKaynagi : IHakedisVeriKaynagi
    {
        private readonly string yol;
        private HakedisVerisi veri;

        public HakedisExcelKaynagi(string yol)
        {
            this.yol = yol;
        }

        public string Ad { get { return Path.GetFileName(yol) + " (Hakediş Excel'i)"; } }

        public HakedisVerisi Oku(CancellationToken iptal)
        {
            veri = new HakedisVerisi();
            veri.Ayarlar.Kaynak = Ad;
            veri.Ayarlar.KdvOrani = 0.20m;
            veri.Ayarlar.TevkifatOrani = 0.50m;   // SOLUCAN: tevkifat = matrah × 0,10 = KDV × 5/10
            veri.Ayarlar.RingIlaveSeferKm = 4m;    // RING!V = U × 4

            Match yil = Regex.Match(Path.GetFileName(yol), @"20\d\d");
            if (yil.Success)
                veri.Ayarlar.Yil = int.Parse(yil.Value);

            using (XLWorkbook wb = new XLWorkbook(yol))
            {
                Sayfa(wb, "AYARLAR", AyarlariOku);
                iptal.ThrowIfCancellationRequested();
                Sayfa(wb, "BAŞLIKLAR", AraclariOku);
                Sayfa(wb, "TUTAR", GunleriOku);
                iptal.ThrowIfCancellationRequested();
                Sayfa(wb, "RING", RingOku);
                Sayfa(wb, "FMESAI", FazlaMesaiOku);
                iptal.ThrowIfCancellationRequested();
                Sayfa(wb, "EXSTRA FARKLI ÇALIŞMA 1", EkstraOku);
                Sayfa(wb, "EXSTRA FARKLI ÇALIŞMA 2", EkstraOku);
                Sayfa(wb, "VARDIYA_YARDIM", VardiyaYardimOku);
            }

            return veri;
        }

        private void Sayfa(XLWorkbook wb, string ad, Action<IXLWorksheet> oku)
        {
            IXLWorksheet s = ExcelYardimcisi.SayfaBul(wb, ad);
            if (s == null)
            {
                if (ad != "VARDIYA_YARDIM")
                    Uyar(UyariSeviyesi.Bilgi, "\"" + ad + "\" sayfası yok; atlandı.");
                return;
            }
            try
            {
                oku(s);
            }
            catch (Exception ex)
            {
                Uyar(UyariSeviyesi.Hata, "\"" + ad + "\" sayfası okunamadı: " + ex.Message);
            }
        }

        // ------------------------------------------------------------------ yardımcılar

        private static object D(IXLWorksheet s, int r, int c)
        {
            if (r < 1 || c < 1)
                return null;
            return ExcelYardimcisi.Deger(s.Cell(r, c));
        }

        private static string M(IXLWorksheet s, int r, int c)
        {
            return MetinYardimcisi.Metin(D(s, r, c));
        }

        private static decimal? N(IXLWorksheet s, int r, int c)
        {
            return MetinYardimcisi.Sayi(D(s, r, c));
        }

        private static int SonSatir(IXLWorksheet s)
        {
            IXLRow r = s.LastRowUsed();
            return r == null ? 0 : Math.Min(r.RowNumber(), 20000);
        }

        private static int SonSutun(IXLWorksheet s)
        {
            IXLColumn c = s.LastColumnUsed();
            return c == null ? 0 : Math.Min(c.ColumnNumber(), 300);
        }

        /// <summary>Verilen satır aralığında metni eşleşen ilk hücre (satır, sütun). Bulunamazsa (0, 0).</summary>
        private static int[] Bul(IXLWorksheet s, string metin, int satirdan, int satira, int sutundan = 1, int sutuna = 120)
        {
            string k = MetinYardimcisi.Anahtar(metin);
            for (int r = satirdan; r <= satira; r++)
                for (int c = sutundan; c <= sutuna; c++)
                {
                    object d = D(s, r, c);
                    if (d is string && MetinYardimcisi.Anahtar((string)d) == k)
                        return new[] { r, c };
                }
            return new[] { 0, 0 };
        }

        private void Uyar(UyariSeviyesi seviye, string mesaj, string plaka = null)
        {
            veri.Uyarilar.Add(new Uyari(seviye, "Hakediş Excel'i", mesaj, plaka));
        }

        // ------------------------------------------------------------------ AYARLAR

        private void AyarlariOku(IXLWorksheet s)
        {
            int sonSatir = SonSatir(s);

            // Dönem: "DÖNEM" etiketinin sağındaki hücre (şablonda E5)
            int[] donem = Bul(s, "DÖNEM", 1, 12, 1, 15);
            decimal? ay = donem[0] > 0 ? N(s, donem[0], donem[1] + 1) : N(s, 5, 5);
            if (ay.HasValue && ay.Value >= 1 && ay.Value <= 12)
                veri.Ayarlar.Donem = (int)ay.Value;
            else
                Uyar(UyariSeviyesi.Uyari, "AYARLAR sayfasında dönem (ay) okunamadı; bugünün ayı kullanılacak.");

            // İş günleri: "AY" başlığının sağında 1..12, altında NORMAL / NORMAL 1 / NORMAL 2 / VARDİYA 1 / VARDİYA 2
            int[] ayBasligi = Bul(s, "AY", 1, 3, 1, 30);
            if (ayBasligi[0] > 0 && N(s, ayBasligi[0], ayBasligi[1] + 1) == 1m)
            {
                int br = ayBasligi[0], bc = ayBasligi[1];
                for (int r = br + 1; r <= br + 10; r++)
                {
                    string tur = M(s, r, bc);
                    if (tur.Length == 0)
                        break;
                    for (int c = bc + 1; c <= bc + 12; c++)
                    {
                        decimal? ayNo = N(s, br, c);
                        decimal? gun = N(s, r, c);
                        if (ayNo.HasValue && gun.HasValue)
                            veri.Takvim.Add(new TakvimGunu { Donem = (int)ayNo.Value, Tur = tur, Gun = gun.Value });
                    }
                }
            }
            else
            {
                Uyar(UyariSeviyesi.Uyari, "AYARLAR sayfasında aylık iş günü tablosu (AY 1..12) bulunamadı.");
            }

            BaremleriOku(s, sonSatir);
            HatlariOku(s, sonSatir);
            TeknokentOzelBaremleriOku(s, sonSatir);
        }

        private void BaremleriOku(IXLWorksheet s, int sonSatir)
        {
            int sonSutun = SonSutun(s);
            int blok = 0;

            for (int r = 1; r <= Math.Min(sonSatir, 30); r++)
            {
                for (int c = 1; c < sonSutun; c++)
                {
                    if (!MetinYardimcisi.AyniMi(M(s, r, c), "AY") || !MetinYardimcisi.AyniMi(M(s, r, c + 1), "KM"))
                        continue;

                    // Sınıf sütunları: KM'nin sağındaki 46 / 27 / 19 başlıkları
                    Dictionary<int, int> siniflar = new Dictionary<int, int>();
                    for (int k = c + 2; k <= c + 8; k++)
                    {
                        decimal? sinif = N(s, r, k);
                        if (!sinif.HasValue || sinif.Value < 5 || sinif.Value > 100)
                            break;
                        siniflar[k] = (int)sinif.Value;
                    }
                    if (siniflar.Count == 0)
                        continue;

                    // Tarife adı: başlığın 1-3 satır üstünde, blok genişliği içinde (AKINCI / VARDİYA / TEKNOKENT / FAZLAMESAİ)
                    string tarife = null;
                    for (int ust = r - 1; ust >= Math.Max(1, r - 3) && tarife == null; ust--)
                        for (int k = c; k <= c + 1 + siniflar.Count; k++)
                        {
                            string m = M(s, ust, k);
                            if (m.Length > 0 && !MetinYardimcisi.Anahtar(m).Contains("barem"))
                            {
                                tarife = Tarifeler.Standart(m);
                                break;
                            }
                        }
                    if (tarife == null)
                    {
                        Uyar(UyariSeviyesi.Uyari, "AYARLAR!" + s.Cell(r, c).Address + " barem tablosunun adı bulunamadı; atlandı.");
                        continue;
                    }

                    int okunan = 0;
                    for (int satir = r + 1; satir <= sonSatir; satir++)
                    {
                        string ayMetni = M(s, satir, c);
                        if (MetinYardimcisi.AyniMi(ayMetni, "RING"))
                        {
                            foreach (KeyValuePair<int, int> sn in siniflar)
                            {
                                decimal? u = N(s, satir, sn.Key);
                                if (u.HasValue)
                                    veri.Ayarlar.RingKmUcretleri[sn.Value] = u.Value;
                            }
                            continue;
                        }

                        decimal? km = N(s, satir, c + 1);
                        if (!km.HasValue)
                        {
                            if (okunan > 0) break;
                            continue;
                        }

                        // AY hücresi formülse (=$E$5) tablo her dönem için geçerlidir
                        IXLCell ayHucresi = s.Cell(satir, c);
                        int? donem = null;
                        if (!ayHucresi.HasFormula)
                        {
                            decimal? a = N(s, satir, c);
                            if (a.HasValue) donem = (int)a.Value;
                        }

                        BaremSatiri b = new BaremSatiri { Tarife = tarife, Donem = donem, Km = km.Value };
                        foreach (KeyValuePair<int, int> sn in siniflar)
                        {
                            decimal? f = N(s, satir, sn.Key);
                            if (f.HasValue)
                                b.Fiyatlar[sn.Value] = f.Value;
                        }
                        veri.Baremler.Add(b);
                        okunan++;
                    }
                    blok++;
                }
            }

            if (blok == 0)
                Uyar(UyariSeviyesi.Hata, "AYARLAR sayfasında barem tablosu (AY | KM | 46 | 27 | 19) bulunamadı.");
            if (veri.Ayarlar.RingKmUcretleri.Count == 0)
                Uyar(UyariSeviyesi.Bilgi, "AYARLAR sayfasında RING km ücretleri bulunamadı.");
        }

        private void HatlariOku(IXLWorksheet s, int sonSatir)
        {
            int[] h = Bul(s, "HAT NO", 1, 30, 1, SonSutun(s));
            if (h[0] == 0)
                return;
            int bos = 0;
            for (int r = h[0] + 1; r <= sonSatir && bos < 20; r++)
            {
                string no = M(s, r, h[1]);
                decimal? km = N(s, r, h[1] + 2);
                if (no.Length == 0 || !km.HasValue)
                {
                    bos++;
                    continue;
                }
                bos = 0;
                veri.Hatlar.Add(new Hat { HatNo = no, HatAdi = M(s, r, h[1] + 1), Km = km.Value });
            }
        }

        /// <summary>TUTAR!AI formülündeki VLOOKUP(plaka; AYARLAR!AM:AN; 2): araca özel teknokent baremi.</summary>
        private void TeknokentOzelBaremleriOku(IXLWorksheet s, int sonSatir)
        {
            int am = 39; // AM
            for (int r = 1; r <= sonSatir; r++)
            {
                string plaka = M(s, r, am);
                decimal? barem = N(s, r, am + 1);
                if (plaka.Length < 5 || !barem.HasValue || !plaka.Any(char.IsLetter) || !plaka.Any(char.IsDigit))
                    continue;
                veri.Araclar.Add(new Arac { Plaka = MetinYardimcisi.PlakaDuzenle(plaka), TeknokentOzelBarem = barem, Sira = int.MaxValue });
            }
        }

        // ------------------------------------------------------------------ BAŞLIKLAR

        private void AraclariOku(IXLWorksheet s)
        {
            int[] p = Bul(s, "PLAKA", 1, 5, 1, 30);
            int br = p[0] > 0 ? p[0] : 2;
            int pc = p[0] > 0 ? p[1] : 6; // F
            if (p[0] == 0)
                Uyar(UyariSeviyesi.Uyari, "BAŞLIKLAR sayfasında PLAKA başlığı bulunamadı; şablondaki konum (F sütunu) kullanıldı.");

            // Şablondaki sıra: F PLAKA | G SERVİS | H ADI SOYAD | I TELEFON | J ARAÇ SINIFI | K..V hizmet km / tek sefer | W ilave tek sefer
            string[] hizmetler = { HizmetTurleri.Normal, HizmetTurleri.Normal1, HizmetTurleri.Normal2, HizmetTurleri.Vardiya1, HizmetTurleri.Vardiya2, HizmetTurleri.Teknokent };
            int ilaveSutun = pc + 17;
            int[] ilaveBaslik = Bul(s, "VARDİYA İLAVE TEK SEFER", br, br, pc, pc + 40);
            if (ilaveBaslik[0] > 0)
                ilaveSutun = ilaveBaslik[1];

            // Hafta sonu gün sütunları: ilave sütununun 4 sağından itibaren ikişer (AA, AC, ... BI)
            int gunBaslangic = ilaveSutun + 4;
            int gunBitis = gunBaslangic + 34;

            Dictionary<string, Arac> mevcut = new Dictionary<string, Arac>();
            foreach (Arac ozel in veri.Araclar)
                mevcut[MetinYardimcisi.PlakaAnahtari(ozel.Plaka)] = ozel;
            int sonSatir = SonSatir(s);
            int sira = 0;

            for (int r = br + 1; r <= sonSatir; r++)
            {
                string plaka = M(s, r, pc);
                if (plaka.Length == 0)
                    continue;

                string anahtar = MetinYardimcisi.PlakaAnahtari(plaka);
                Arac a;
                if (!mevcut.TryGetValue(anahtar, out a))
                {
                    a = new Arac { Plaka = MetinYardimcisi.PlakaDuzenle(plaka) };
                    mevcut[anahtar] = a;
                    veri.Araclar.Add(a);
                }
                a.Sira = ++sira;
                a.Bolge = M(s, r, pc - 1);
                a.ServisNo = M(s, r, pc + 1);
                a.AdSoyad = M(s, r, pc + 2);
                a.Telefon = M(s, r, pc + 3);
                a.Sinif = MetinYardimcisi.Sinif(D(s, r, pc + 4));
                if (!a.Sinif.HasValue && M(s, r, pc + 4).Length > 0)
                    Uyar(UyariSeviyesi.Uyari, "Araç sınıfı tanınmadı: \"" + M(s, r, pc + 4) + "\"", plaka);

                for (int i = 0; i < hizmetler.Length; i++)
                {
                    decimal km = MetinYardimcisi.SayiVeyaSifir(D(s, r, pc + 5 + i * 2));
                    decimal tek = MetinYardimcisi.SayiVeyaSifir(D(s, r, pc + 6 + i * 2));
                    if (km != 0m || tek != 0m)
                        a.Calismalar[hizmetler[i]] = new HizmetCalismasi { TurKodu = hizmetler[i], Km = km, TekSefer = tek };
                }

                // BAŞLIKLAR!W = AA + AC + AE + ... + BI (formül yerine hücreler toplanır)
                decimal ilave = 0m;
                bool gunVar = false;
                for (int c = gunBaslangic; c <= gunBitis; c += 2)
                {
                    decimal? g = N(s, r, c);
                    if (g.HasValue) { ilave += g.Value; gunVar = true; }
                }
                if (!gunVar)
                    ilave = MetinYardimcisi.SayiVeyaSifir(D(s, r, ilaveSutun));
                a.VardiyaIlaveTekSefer = ilave;
            }

            // AM:AN'de olup BAŞLIKLAR'da olmayan plakalar
            foreach (Arac yalniz in veri.Araclar.Where(x => x.Sira == int.MaxValue).ToList())
            {
                Uyar(UyariSeviyesi.Uyari, "AYARLAR!AM:AN'de teknokent baremi olan plaka BAŞLIKLAR sayfasında yok.", yalniz.Plaka);
                veri.Araclar.Remove(yalniz);
            }

            if (sira == 0)
                Uyar(UyariSeviyesi.Uyari, "BAŞLIKLAR sayfasında plakası dolu araç yok.");
        }

        // ------------------------------------------------------------------ TUTAR (erken çıkış gün sayıları)

        private void GunleriOku(IXLWorksheet s)
        {
            int[] p = Bul(s, "PLAKA", 1, 5, 1, 20);
            int br = p[0] > 0 ? p[0] : 2;
            int pc = p[0] > 0 ? p[1] : 5; // E

            // I / J / K: ERKEN ÇIKIŞ GÜN SAYISI NORMAL / VARDİYA / TEKNOKENT
            Dictionary<int, string> gunSutunlari = new Dictionary<int, string>();
            for (int c = pc + 1; c <= pc + 10; c++)
            {
                string k = MetinYardimcisi.Anahtar(M(s, br, c));
                if (!k.Contains("gun")) continue;
                if (k.EndsWith("normal")) gunSutunlari[c] = HizmetTurleri.GrupNormal;
                else if (k.EndsWith("vardiya")) gunSutunlari[c] = HizmetTurleri.GrupVardiya;
                else if (k.EndsWith("teknokent")) gunSutunlari[c] = HizmetTurleri.GrupTeknokent;
            }
            if (gunSutunlari.Count == 0)
            {
                gunSutunlari[pc + 4] = HizmetTurleri.GrupNormal;
                gunSutunlari[pc + 5] = HizmetTurleri.GrupVardiya;
                gunSutunlari[pc + 6] = HizmetTurleri.GrupTeknokent;
            }

            HashSet<string> basliklarda = new HashSet<string>(veri.Araclar.Select(a => MetinYardimcisi.PlakaAnahtari(a.Plaka)));
            HashSet<string> tutarda = new HashSet<string>();
            int sonSatir = SonSatir(s);

            for (int r = br + 1; r <= sonSatir; r++)
            {
                string plaka = M(s, r, pc);
                if (plaka.Length == 0 || plaka == "-")
                    continue;
                tutarda.Add(MetinYardimcisi.PlakaAnahtari(plaka));
                foreach (KeyValuePair<int, string> g in gunSutunlari)
                {
                    decimal? gun = N(s, r, g.Key);
                    if (gun.HasValue)
                        veri.CalismaGunleri.Add(new CalismaGunu { Plaka = plaka, Tur = g.Value, Gun = gun.Value });
                }
            }

            // Excel yalnızca TUTAR sayfasında listelenen plakaları hesaplar; farkı kullanıcıya bildir
            if (tutarda.Count > 0)
            {
                foreach (Arac a in veri.Araclar)
                {
                    if (!tutarda.Contains(MetinYardimcisi.PlakaAnahtari(a.Plaka)) && a.Calismalar.Count > 0)
                        Uyar(UyariSeviyesi.Bilgi, "Plaka BAŞLIKLAR'da var ama TUTAR sayfasında yok; Excel bu aracın hizmetlerini toplamaz, uygulama hesapladı.", a.Plaka);
                }
                foreach (string k in tutarda.Where(x => !basliklarda.Contains(x)))
                    Uyar(UyariSeviyesi.Uyari, "Plaka TUTAR sayfasında var ama BAŞLIKLAR'da yok; km / tek sefer bilgisi bulunamadı.", k);
            }
        }

        // ------------------------------------------------------------------ RING

        private void RingOku(IXLWorksheet s)
        {
            int[] p = Bul(s, "PLAKA", 1, 10, 1, 10);
            if (p[0] == 0)
            {
                Uyar(UyariSeviyesi.Bilgi, "RING sayfasında PLAKA başlığı yok; atlandı.");
                return;
            }
            int br = p[0], pc = p[1];
            int koltuk = Bul(s, "KOLTUK", br, br, 1, 40)[1];
            int ad = Bul(s, "ADI SOYAD", br, br, 1, 40)[1];
            int seferSayisi = Bul(s, "SEFER SAYISI", br, br, 1, 60)[1];
            int gun = Bul(s, "GÜN SAYISI", br, br, 1, 60)[1];
            int ilave = Bul(s, "İLAVE SEFER", br, br, 1, 60)[1];

            int seferBas = (ad > 0 ? ad : pc + 4) + 1;
            int seferSon = seferSayisi > 0 ? seferSayisi - 1 : seferBas + 10;
            if (koltuk == 0) koltuk = pc + 3;
            if (gun == 0) gun = seferSon + 3;
            if (ilave == 0) ilave = seferSon + 4;

            int sonSatir = SonSatir(s);
            int plakasiz = 0;
            for (int r = br + 1; r <= sonSatir; r++)
            {
                string plaka = M(s, r, pc);
                decimal km = 0m;
                for (int c = seferBas; c <= seferSon; c++)
                    km += MetinYardimcisi.SayiVeyaSifir(D(s, r, c));
                decimal gunSayisi = MetinYardimcisi.SayiVeyaSifir(D(s, r, gun));
                if (plaka.Length == 0)
                {
                    if (km != 0m && gunSayisi != 0m) plakasiz++;
                    continue;
                }

                veri.RingKayitlari.Add(new RingKaydi
                {
                    Plaka = plaka,
                    Sinif = MetinYardimcisi.Sinif(D(s, r, koltuk)),
                    GunlukKm = km,
                    GunSayisi = gunSayisi,
                    IlaveSefer = MetinYardimcisi.SayiVeyaSifir(D(s, r, ilave)),
                    Aciklama = "RING satır " + r
                });
            }
            if (plakasiz > 0)
                Uyar(UyariSeviyesi.Bilgi, "RING sayfasında plakası boş " + plakasiz + " satır atlandı (Excel de bunları araç hakedişine katmaz).");
        }

        // ------------------------------------------------------------------ FMESAI

        private void FazlaMesaiOku(IXLWorksheet s)
        {
            int[] p = Bul(s, "PLAKA", 1, 10, 1, 15);
            int br = p[0] > 0 ? p[0] : 3;
            int pc = p[0] > 0 ? p[1] : 5;
            int tarih = Bul(s, "TARİH", br, br, 1, 15)[1];
            int hatAdi = Bul(s, "HAT ADI", br, br, 1, 20)[1];
            int aciklama = Bul(s, "AÇIKLAMA", br, br, 1, 25)[1];
            if (tarih == 0) tarih = pc - 2;
            int hatNo = hatAdi > 0 ? hatAdi - 1 : pc + 5; // şablonda başlıksız J sütunu

            int sonSatir = SonSatir(s);
            int plakasiz = 0;
            for (int r = br + 1; r <= sonSatir; r++)
            {
                string plaka = M(s, r, pc);
                string hat = M(s, r, hatNo);
                if (plaka.Length == 0)
                {
                    if (hat.Length > 0) plakasiz++;
                    continue;
                }

                DateTime? t = MetinYardimcisi.Tarih(D(s, r, tarih));
                veri.FazlaMesaiKayitlari.Add(new FazlaMesaiKaydi
                {
                    Plaka = plaka,
                    Tarih = t,
                    Donem = t.HasValue ? t.Value.Month : (int?)null,
                    HatNo = hat,
                    Aciklama = aciklama > 0 ? M(s, r, aciklama) : ""
                });
            }
            if (plakasiz > 0)
                Uyar(UyariSeviyesi.Bilgi, "FMESAI sayfasında plakası boş " + plakasiz + " satır atlandı.");
        }

        // ------------------------------------------------------------------ EXSTRA FARKLI ÇALIŞMA 1 / 2

        private void EkstraOku(IXLWorksheet s)
        {
            int[] p = Bul(s, "PLAKA", 1, 6, 1, 10);
            int br = p[0] > 0 ? p[0] : 3;
            int pc = p[0] > 0 ? p[1] : 2; // B
            int bolge = pc - 1;

            // Dört bacak: (sınıf, km, tek, gün) × 4 → D..G, H..K vardiya; L..O, P..S normal
            int ilk = pc + 2;
            int vardiyaUcret = ilk + 16, normalUcret = ilk + 17, toplam = ilk + 18, kesinti = ilk + 19;
            int sonSatir = SonSatir(s);
            string sayfa = s.Name;

            for (int r = br + 1; r <= sonSatir; r++)
            {
                string plaka = M(s, r, pc);
                string aciklama = M(s, r, bolge);
                decimal kes = MetinYardimcisi.SayiVeyaSifir(D(s, r, kesinti));

                // Elle yazılmış tutar (örn. sticker ücreti): TOPLAM hücresi formül değil
                IXLCell toplamHucre = s.Cell(r, toplam);
                if (!toplamHucre.HasFormula && N(s, r, toplam).HasValue)
                {
                    veri.EkstraCalismalar.Add(new EkstraCalisma
                    {
                        Plaka = plaka,
                        Aciklama = sayfa + ": " + aciklama,
                        SabitTutar = N(s, r, toplam),
                        Kesinti = kes
                    });
                    continue;
                }

                string vardiyaTarifesi = FormuldenTarife(s.Cell(r, vardiyaUcret), Tarifeler.Vardiya);
                string normalTarifesi = FormuldenTarife(s.Cell(r, normalUcret), Tarifeler.Normal);
                bool eklendi = false;

                for (int bacak = 0; bacak < 4; bacak++)
                {
                    int c = ilk + bacak * 4;
                    decimal km = MetinYardimcisi.SayiVeyaSifir(D(s, r, c + 1));
                    decimal tek = MetinYardimcisi.SayiVeyaSifir(D(s, r, c + 2));
                    decimal gun = MetinYardimcisi.SayiVeyaSifir(D(s, r, c + 3));
                    if (km == 0m || tek == 0m || gun == 0m)
                        continue;

                    veri.EkstraCalismalar.Add(new EkstraCalisma
                    {
                        Plaka = plaka,
                        Aciklama = sayfa + ": " + aciklama,
                        Tarife = bacak < 2 ? vardiyaTarifesi : normalTarifesi,
                        Sinif = MetinYardimcisi.Sinif(D(s, r, c)),
                        Km = km,
                        TekSefer = tek,
                        Gun = gun,
                        Kesinti = eklendi ? 0m : kes
                    });
                    eklendi = true;
                }

                if (!eklendi && kes != 0m)
                    veri.EkstraCalismalar.Add(new EkstraCalisma { Plaka = plaka, Aciklama = sayfa + ": " + aciklama, SabitTutar = 0m, Kesinti = kes });
            }
        }

        /// <summary>
        /// Ücret formülünün hangi barem sütununu kullandığına bakar. Şablonda EXSTRA 1'in "normal" bacakları
        /// satıra göre AKINCI (AYARLAR!D) veya FAZLA MESAİ (AYARLAR!V) baremini kullanıyor.
        /// </summary>
        private static string FormuldenTarife(IXLCell hucre, string varsayilan)
        {
            if (!hucre.HasFormula)
                return varsayilan;
            string f = hucre.FormulaA1.ToUpperInvariant().Replace("'", "");
            if (f.Contains("AYARLAR!$V$") || f.Contains("AYARLAR!V")) return Tarifeler.FazlaMesai;
            if (f.Contains("AYARLAR!$P$") || f.Contains("AYARLAR!P")) return Tarifeler.Teknokent;
            if (f.Contains("AYARLAR!$J$") || f.Contains("AYARLAR!J")) return Tarifeler.Vardiya;
            if (f.Contains("AYARLAR!$D$") || f.Contains("AYARLAR!D")) return Tarifeler.Normal;
            return varsayilan;
        }

        // ------------------------------------------------------------------ VARDIYA_YARDIM

        private void VardiyaYardimOku(IXLWorksheet s)
        {
            // ARAC!M = SUMIFS(VARDIYA_YARDIM!H:H; VARDIYA_YARDIM!C:C; plaka)
            int sonSatir = SonSatir(s);
            for (int r = 1; r <= sonSatir; r++)
            {
                string plaka = M(s, r, 3);
                decimal? tutar = N(s, r, 8);
                if (plaka.Length < 5 || !tutar.HasValue || !plaka.Any(char.IsDigit))
                    continue;
                veri.EkKalemler.Add(new EkKalem { Plaka = plaka, Tur = "Vardiya Yardım", Tutar = tutar.Value, Aciklama = "VARDIYA_YARDIM satır " + r });
            }
        }
    }
}
