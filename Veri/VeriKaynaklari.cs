using System;
using System.Collections.Generic;
using System.Data;
using System.Threading;

namespace Servis_Hakedis_Uygulamasi
{
    /// <summary>
    /// Hakediş verisi üreten her şey. Uygulama yalnızca bu arayüzü bilir; yeni bir dosya türü veya
    /// veritabanı eklemek için bu arayüzü (veya ITabloKaynagi'nı) uygulayan bir sınıf yazmak yeterlidir.
    /// </summary>
    public interface IHakedisVeriKaynagi
    {
        /// <summary>Listede gösterilecek kısa ad, örn. "HAKEDIS_2026.xlsm (Hakediş Excel'i)".</summary>
        string Ad { get; }

        HakedisVerisi Oku(CancellationToken iptal);
    }

    /// <summary>
    /// Veriyi ham tablolar olarak veren kaynak (Excel sayfaları, CSV dosyaları, SQL sorguları, JSON dizileri...).
    /// Tablolar HakedisTabloEslestirici ile sütun adlarına göre modele çevrilir.
    /// </summary>
    public interface ITabloKaynagi
    {
        string Ad { get; }

        /// <summary>Her tablo bir DataTable; TableName tablonun adıdır (sayfa adı, dosya adı, sorgu adı).</summary>
        DataSet TablolariOku(CancellationToken iptal);
    }

    /// <summary>Ham tablo kaynağını sütun eşleştirmesiyle hakediş verisine çeviren sarmalayıcı.</summary>
    public class TabloluHakedisKaynagi : IHakedisVeriKaynagi
    {
        private readonly ITabloKaynagi kaynak;
        private readonly SutunEslestirmeAyarlari eslestirme;

        public TabloluHakedisKaynagi(ITabloKaynagi kaynak, SutunEslestirmeAyarlari eslestirme = null)
        {
            if (kaynak == null)
                throw new ArgumentNullException("kaynak");
            this.kaynak = kaynak;
            this.eslestirme = eslestirme ?? SutunEslestirmeAyarlari.Varsayilan();
        }

        public string Ad { get { return kaynak.Ad; } }

        public HakedisVerisi Oku(CancellationToken iptal)
        {
            DataSet tablolar = kaynak.TablolariOku(iptal);
            iptal.ThrowIfCancellationRequested();
            return new HakedisTabloEslestirici(eslestirme).Cevir(tablolar, kaynak.Ad);
        }
    }

    /// <summary>
    /// Birden fazla kaynağı birleştirir: örn. tarifeler bir Excel'den, araçlar SQL'den, fazla mesailer CSV'den.
    /// Listeler arka arkaya eklenir; ayarlar ve tek değerli bilgiler (dönem, oranlar) son dolu kaynaktan alınır.
    /// </summary>
    public class BirlesikVeriKaynagi : IHakedisVeriKaynagi
    {
        private readonly List<IHakedisVeriKaynagi> kaynaklar;

        public BirlesikVeriKaynagi(IEnumerable<IHakedisVeriKaynagi> kaynaklar)
        {
            this.kaynaklar = new List<IHakedisVeriKaynagi>(kaynaklar);
        }

        public string Ad { get { return kaynaklar.Count + " kaynak"; } }

        public HakedisVerisi Oku(CancellationToken iptal)
        {
            HakedisVerisi toplam = new HakedisVerisi();
            bool ayarAlindi = false;

            foreach (IHakedisVeriKaynagi k in kaynaklar)
            {
                iptal.ThrowIfCancellationRequested();
                HakedisVerisi v;
                try
                {
                    v = k.Oku(iptal);
                }
                catch (OperationCanceledException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    toplam.Uyarilar.Add(new Uyari(UyariSeviyesi.Hata, "Kaynak", k.Ad + " okunamadı: " + ex.Message));
                    continue;
                }

                Birlestir(toplam, v);
                if (!string.IsNullOrEmpty(v.Ayarlar.Kaynak))
                {
                    toplam.Ayarlar = v.Ayarlar;
                    ayarAlindi = true;
                }
                else if (!ayarAlindi)
                {
                    foreach (KeyValuePair<int, decimal> u in v.Ayarlar.RingKmUcretleri)
                        toplam.Ayarlar.RingKmUcretleri[u.Key] = u.Value;
                }
            }

            return toplam;
        }

        public static void Birlestir(HakedisVerisi hedef, HakedisVerisi ek)
        {
            AraclariBirlestir(hedef.Araclar, ek.Araclar);
            hedef.Baremler.AddRange(ek.Baremler);
            hedef.Hatlar.AddRange(ek.Hatlar);
            hedef.RingKayitlari.AddRange(ek.RingKayitlari);
            hedef.FazlaMesaiKayitlari.AddRange(ek.FazlaMesaiKayitlari);
            hedef.EkstraCalismalar.AddRange(ek.EkstraCalismalar);
            hedef.EkKalemler.AddRange(ek.EkKalemler);
            hedef.CalismaGunleri.AddRange(ek.CalismaGunleri);
            hedef.Takvim.AddRange(ek.Takvim);
            hedef.Uyarilar.AddRange(ek.Uyarilar);
        }

        /// <summary>
        /// Aynı plaka iki kaynakta varsa bilgiler tamamlanır (örn. sınıf ve km Excel'den, ad soyad SQL'den).
        /// Sonraki kaynaktaki dolu değerler önceki boş değerleri doldurur.
        /// </summary>
        private static void AraclariBirlestir(List<Arac> hedef, List<Arac> ek)
        {
            Dictionary<string, Arac> mevcut = new Dictionary<string, Arac>();
            foreach (Arac a in hedef)
            {
                string k = MetinYardimcisi.PlakaAnahtari(a.Plaka);
                if (k.Length > 0 && !mevcut.ContainsKey(k))
                    mevcut[k] = a;
            }

            foreach (Arac a in ek)
            {
                string k = MetinYardimcisi.PlakaAnahtari(a.Plaka);
                Arac eski;
                if (k.Length == 0 || !mevcut.TryGetValue(k, out eski))
                {
                    a.Sira = hedef.Count + 1;
                    hedef.Add(a);
                    if (k.Length > 0)
                        mevcut[k] = a;
                    continue;
                }

                if (string.IsNullOrWhiteSpace(eski.ServisNo)) eski.ServisNo = a.ServisNo;
                if (string.IsNullOrWhiteSpace(eski.AdSoyad)) eski.AdSoyad = a.AdSoyad;
                if (string.IsNullOrWhiteSpace(eski.Telefon)) eski.Telefon = a.Telefon;
                if (string.IsNullOrWhiteSpace(eski.Bolge)) eski.Bolge = a.Bolge;
                if (!eski.Sinif.HasValue) eski.Sinif = a.Sinif;
                if (!eski.TeknokentOzelBarem.HasValue) eski.TeknokentOzelBarem = a.TeknokentOzelBarem;
                if (eski.VardiyaIlaveTekSefer == 0m) eski.VardiyaIlaveTekSefer = a.VardiyaIlaveTekSefer;
                foreach (KeyValuePair<string, HizmetCalismasi> c in a.Calismalar)
                {
                    if (!eski.Calismalar.ContainsKey(c.Key))
                        eski.Calismalar[c.Key] = c.Value;
                }
            }
        }
    }
}
