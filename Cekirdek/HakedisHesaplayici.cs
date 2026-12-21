using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;

namespace Servis_Hakedis_Uygulamasi
{
    /// <summary>
    /// HAKEDIS Excel'inin hesap mantığı. Arayüzden ve veri kaynağından bağımsızdır; yalnızca HakedisVerisi alır.
    ///
    /// Excel karşılıkları:
    ///   TUTAR    : gün × barem(tarife, dönem, km, sınıf) × tek sefer / 2   (her hizmet türü için)
    ///   BAŞLIKLAR!X : hafta sonu ilave = vardiya baremi(Vardiya 1 km) × ilave tek sefer / 2
    ///   RING     : (günlük km × km ücreti) × gün + ilave km × km ücreti
    ///   FMESAI   : her sefer = fazla mesai baremi(hat km)
    ///   EXSTRA   : gün × tek sefer / 2 × barem   veya elle yazılmış sabit tutar; kesinti ayrı
    ///   ARAC     : matrah = normal + vardiya + teknokent + ring + FM + hafta sonu + vardiya yardım + ekstra − kesinti
    ///   SOLUCAN  : KDV = matrah × %20, tevkifat = KDV × 5/10, genel toplam = matrah + KDV − tevkifat
    /// </summary>
    public class HakedisHesaplayici
    {
        public const string KalemHaftaSonu = "HAFTA SONU İLAVE";
        public const string KalemRing = "RİNG";
        public const string KalemFazlaMesai = "FAZLA MESAİ";
        public const string KalemEkstra = "EKSTRA ÇALIŞMA";
        public const string KalemKesinti = "KESİNTİ";
        public const string KalemVardiyaYardim = "VARDİYA YARDIM";

        private readonly HakedisKurallari ozelKurallar;
        private HakedisVerisi veri;
        private HakedisAyarlari ayar;
        private HakedisKurallari kurallar;
        private IList<HizmetTuru> hizmetTurleri;
        private BaremTablosu barem;
        private HakedisSonucu sonuc;
        private Dictionary<string, AracHakedisi> hakedisler;
        private Dictionary<string, Arac> araclar;
        private Dictionary<string, decimal> calismaGunleri;

        public HakedisHesaplayici()
        {
        }

        public HakedisHesaplayici(HakedisKurallari kurallar)
        {
            ozelKurallar = kurallar;
        }

        public HakedisSonucu Hesapla(HakedisVerisi girdi)
        {
            return Hesapla(girdi, CancellationToken.None);
        }

        public HakedisSonucu Hesapla(HakedisVerisi girdi, CancellationToken iptal)
        {
            if (girdi == null)
                throw new ArgumentNullException("girdi");

            veri = girdi;
            ayar = girdi.Ayarlar ?? new HakedisAyarlari();
            kurallar = ozelKurallar ?? ayar.Kurallar ?? HakedisKurallari.Aktif ?? HakedisKurallari.Varsayilan();
            ayar.Kurallar = kurallar;
            hizmetTurleri = kurallar.HizmetTurleri != null && kurallar.HizmetTurleri.Count > 0
                ? (IList<HizmetTuru>)kurallar.HizmetTurleri.Where(t => t.Aktif).ToList()
                : HizmetTurleri.Varsayilanlar();
            barem = new BaremTablosu(girdi.Baremler, kurallar.Tarifeler, kurallar.BaremAralikEslestir);
            sonuc = new HakedisSonucu { Ayarlar = ayar };
            sonuc.Uyarilar.AddRange(girdi.Uyarilar);
            hakedisler = new Dictionary<string, AracHakedisi>();
            araclar = new Dictionary<string, Arac>();
            takvimUyarilari.Clear();

            OnKontroller();
            CalismaGunleriniHazirla();

            foreach (Arac arac in girdi.Araclar.OrderBy(a => a.Sira))
            {
                iptal.ThrowIfCancellationRequested();

                string anahtar = MetinYardimcisi.PlakaAnahtari(arac.Plaka);
                if (anahtar.Length == 0)
                    continue;

                if (araclar.ContainsKey(anahtar))
                {
                    Uyar(UyariSeviyesi.Uyari, "Araçlar", "Plaka araç listesinde birden fazla kez geçiyor; ilk kayıt kullanıldı.", arac.Plaka);
                    continue;
                }

                araclar[anahtar] = arac;
                AracHakedisi h = HakedisAl(arac.Plaka);
                HizmetleriHesapla(arac, h);
                HaftaSonuIlaveHesapla(arac, h);
            }

            iptal.ThrowIfCancellationRequested();
            RingHesapla();
            FazlaMesaiHesapla();
            EkstraHesapla();
            EkKalemleriHesapla();
            iptal.ThrowIfCancellationRequested();

            Toplamlar();
            RaporHazirla();

            return sonuc;
        }

        // ------------------------------------------------------------------ hazırlık

        private void OnKontroller()
        {
            if (veri.Araclar.Count == 0)
                Uyar(UyariSeviyesi.Hata, "Araçlar", "Araç listesi bulunamadı veya boş. Normal/vardiya/teknokent hakedişi hesaplanamaz.");
            if (veri.Baremler.Count == 0)
                Uyar(UyariSeviyesi.Hata, "Tarifeler", "Barem tarifeleri bulunamadı. Tutarlar 0 hesaplanacak.");
            if (ayar.Donem < 1 || ayar.Donem > 12)
                Uyar(UyariSeviyesi.Hata, "Ayarlar", "Dönem (ay) 1-12 arasında olmalı: " + ayar.Donem);

            foreach (string tarife in hizmetTurleri.Select(t => t.Tarife).Where(t => !string.IsNullOrWhiteSpace(t)).Distinct())
            {
                if (veri.Baremler.Count > 0 && !barem.TarifeVarMi(tarife))
                    Uyar(UyariSeviyesi.Uyari, "Tarifeler", "\"" + tarife + "\" tarifesi bulunamadı; bu tarifeyle fiyatlanan hizmetler 0 hesaplanacak.");
            }
        }

        private void CalismaGunleriniHazirla()
        {
            calismaGunleri = new Dictionary<string, decimal>();
            foreach (CalismaGunu g in veri.CalismaGunleri)
            {
                string plaka = MetinYardimcisi.PlakaAnahtari(g.Plaka);
                if (plaka.Length == 0)
                    continue;
                string tur = MetinYardimcisi.Anahtar(HizmetTurleri.GrupVeyaTur(g.Tur, hizmetTurleri));
                calismaGunleri[plaka + "|" + tur] = g.Gun;
            }
        }

        /// <summary>
        /// Gün sayısı: önce plakaya özel gün (Excel: "erken çıkış gün sayısı"), yoksa takvimdeki iş günü.
        /// Excel'de NORMAL 1 / NORMAL 2 / TEKNOKENT de NORMAL iş gününü kullanır.
        /// </summary>
        private decimal GunSayisi(Arac arac, HizmetTuru tur, out string kaynak)
        {
            string plaka = MetinYardimcisi.PlakaAnahtari(arac.Plaka);
            decimal gun;

            if (tur.Kod != tur.GunGrubu && calismaGunleri.TryGetValue(plaka + "|" + MetinYardimcisi.Anahtar(tur.Kod), out gun))
            {
                kaynak = "plakaya özel gün";
                return gun;
            }
            if (calismaGunleri.TryGetValue(plaka + "|" + MetinYardimcisi.Anahtar(tur.GunGrubu), out gun))
            {
                kaynak = "plakaya özel gün";
                return gun;
            }

            return TakvimGunu(tur.TakvimTuru, out kaynak);
        }

        private readonly HashSet<string> takvimUyarilari = new HashSet<string>();

        private decimal TakvimGunu(string takvimTuru, out string kaynak)
        {
            string anahtar = MetinYardimcisi.Anahtar(takvimTuru);
            TakvimGunu satir = veri.Takvim.FirstOrDefault(t => MetinYardimcisi.Anahtar(t.Tur) == anahtar && t.Donem == ayar.Donem)
                            ?? veri.Takvim.FirstOrDefault(t => MetinYardimcisi.Anahtar(t.Tur) == anahtar && !t.Donem.HasValue);
            if (satir != null)
            {
                kaynak = "takvim";
                return satir.Gun;
            }

            if (takvimUyarilari.Add(anahtar))
            {
                Uyar(UyariSeviyesi.Uyari, "Takvim",
                    ayar.Donem + ". ay için \"" + takvimTuru + "\" iş günü bulunamadı; varsayılan " + ayar.VarsayilanIsGunu.ToString("0.##") + " gün kullanıldı.");
            }
            kaynak = "varsayılan gün";
            return ayar.VarsayilanIsGunu;
        }

        private AracHakedisi HakedisAl(string plaka)
        {
            string anahtar = MetinYardimcisi.PlakaAnahtari(plaka);
            AracHakedisi h;
            if (hakedisler.TryGetValue(anahtar, out h))
                return h;

            Arac arac;
            araclar.TryGetValue(anahtar, out arac);

            h = new AracHakedisi
            {
                Sira = hakedisler.Count + 1,
                Plaka = arac != null ? MetinYardimcisi.PlakaDuzenle(arac.Plaka) : MetinYardimcisi.PlakaDuzenle(plaka),
                ServisNo = arac != null ? arac.ServisNo : "",
                AdSoyad = arac != null ? arac.AdSoyad : "",
                Telefon = arac != null ? arac.Telefon : "",
                Sinif = arac != null ? arac.Sinif : null,
                AracListesindeYok = arac == null
            };

            if (arac == null)
                Uyar(UyariSeviyesi.Uyari, "Araçlar", "Plaka araç listesinde yok; tutarları ayrı satırda gösterildi.", plaka);

            hakedisler[anahtar] = h;
            return h;
        }

        // ------------------------------------------------------------------ hizmetler (TUTAR sayfası)

        private static HizmetCalismasi CalismaBul(Arac arac, string turKodu)
        {
            HizmetCalismasi c;
            if (arac.Calismalar.TryGetValue(turKodu, out c))
                return c;
            string anahtar = MetinYardimcisi.Anahtar(turKodu);
            foreach (KeyValuePair<string, HizmetCalismasi> p in arac.Calismalar)
            {
                if (MetinYardimcisi.Anahtar(p.Key) == anahtar)
                    return p.Value;
            }
            return null;
        }

        private void HizmetleriHesapla(Arac arac, AracHakedisi h)
        {
            if (!arac.Sinif.HasValue)
            {
                IList<AracSinifiTanimi> tanimliSiniflar = kurallar.AracSiniflari != null && kurallar.AracSiniflari.Count > 0
                    ? (IList<AracSinifiTanimi>)kurallar.AracSiniflari
                    : AracSiniflari.Varsayilanlar();
                string sinifEtiketi = string.Join("/", tanimliSiniflar.Select(s => s.Kapasite.ToString()));
                Uyar(UyariSeviyesi.Uyari, "Araçlar", "Araç sınıfı (" + sinifEtiketi + ") okunamadı; fiyat bulunamaz.", arac.Plaka);
            }

            bool normalGunuYazildi = false;
            decimal normalBarem = 0m;
            decimal vardiya1Barem = 0m;

            foreach (HizmetTuru tur in hizmetTurleri)
            {
                HizmetCalismasi c = CalismaBul(arac, tur.Kod);
                if (c == null)
                    continue;

                if (c.Km <= 0 && c.TekSefer <= 0)
                    continue;

                if (c.Km <= 0 || c.TekSefer <= 0)
                {
                    Uyar(UyariSeviyesi.Uyari, "Araçlar", tur.Kod + " için km veya tek sefer eksik (km: " + c.Km + ", tek sefer: " + c.TekSefer + ").", arac.Plaka);
                }

                string gunKaynagi;
                decimal gun = GunSayisi(arac, tur, out gunKaynagi);

                decimal? fiyat;
                string tarifeAdi = tur.Tarife;
                if (MetinYardimcisi.AyniMi(tur.Kod, HizmetTurleri.Teknokent) && arac.TeknokentOzelBarem.HasValue)
                {
                    fiyat = arac.TeknokentOzelBarem.Value;
                    tarifeAdi = "Araca özel teknokent baremi";
                }
                else
                {
                    fiyat = barem.Bul(tur.Tarife, ayar.Donem, c.Km, arac.Sinif);
                }

                bool fiyatYok = !fiyat.HasValue && c.Km > 0 && c.TekSefer > 0;
                if (fiyatYok)
                    FiyatYokUyarisi(tur.Tarife, c.Km, arac.Sinif, arac.Plaka, tur.Kod);

                decimal birim = fiyat ?? 0m;
                decimal bolen = tur.Bolen <= 0m ? 1m : tur.Bolen;
                decimal tutar = gun * birim * c.TekSefer * tur.Carpan / bolen;

                if (MetinYardimcisi.AyniMi(tur.Kod, HizmetTurleri.Normal)) normalBarem = birim;
                if (MetinYardimcisi.AyniMi(tur.Kod, HizmetTurleri.Vardiya1)) vardiya1Barem = birim;

                switch (tur.OzetKolonu)
                {
                    case OzetKolonu.Normal: h.Normal += tutar; break;
                    case OzetKolonu.Vardiya: h.Vardiya += tutar; break;
                    case OzetKolonu.Teknokent: h.Teknokent += tutar; break;
                    case OzetKolonu.Ekstra: h.Ekstra += tutar; break;
                }

                if (MetinYardimcisi.AyniMi(tur.GunGrubu, HizmetTurleri.GrupNormal) && !normalGunuYazildi)
                {
                    h.CalismaGunu = gun;
                    normalGunuYazildi = true;
                }

                string aciklama = "gün: " + gunKaynagi;
                if (tur.Carpan != 1m || bolen != 2m)
                    aciklama += " (×" + tur.Carpan.ToString("0.##") + "/" + bolen.ToString("0.##") + ")";

                Detay(new HesapSatiri
                {
                    Plaka = h.Plaka,
                    AdSoyad = h.AdSoyad,
                    Kalem = tur.Kod,
                    Tarife = tarifeAdi,
                    Sinif = arac.Sinif,
                    Km = c.Km,
                    TekSefer = c.TekSefer,
                    Gun = gun,
                    BirimFiyat = fiyat,
                    Tutar = tutar,
                    FiyatYok = fiyatYok,
                    OzetSutunu = tur.OzetKolonu.ToString(),
                    Aciklama = aciklama
                });
            }

            if (!normalGunuYazildi)
            {
                string kaynak;
                h.CalismaGunu = TakvimGunu("NORMAL", out kaynak);
            }

            // Excel SOLUCAN!J: normal barem 0 ise vardiya 1 baremi gösterilir
            h.Barem = normalBarem != 0m ? normalBarem : vardiya1Barem;
        }

        private void HaftaSonuIlaveHesapla(Arac arac, AracHakedisi h)
        {
            if (arac.VardiyaIlaveTekSefer <= 0)
                return;

            string kmHizmetKodu = string.IsNullOrWhiteSpace(kurallar.HaftaSonuKmHizmeti) ? HizmetTurleri.Vardiya1 : kurallar.HaftaSonuKmHizmeti;
            string hsTarife = string.IsNullOrWhiteSpace(kurallar.HaftaSonuTarifesi) ? Tarifeler.Vardiya : kurallar.HaftaSonuTarifesi;
            HizmetCalismasi v1 = CalismaBul(arac, kmHizmetKodu);
            decimal km = v1 != null ? v1.Km : 0m;
            if (km <= 0)
            {
                Uyar(UyariSeviyesi.Uyari, "Hafta sonu ilave", "Hafta sonu ilave sefer var ama " + kmHizmetKodu + " km'si yok; tutar 0.", arac.Plaka);
            }

            decimal? fiyat = km > 0 ? barem.Bul(hsTarife, ayar.Donem, km, arac.Sinif) : null;
            if (!fiyat.HasValue && km > 0)
                FiyatYokUyarisi(hsTarife, km, arac.Sinif, arac.Plaka, KalemHaftaSonu);

            decimal hsBolen = kurallar.HaftaSonuBolen <= 0m ? 1m : kurallar.HaftaSonuBolen;
            decimal tutar = (fiyat ?? 0m) * arac.VardiyaIlaveTekSefer * kurallar.HaftaSonuCarpan / hsBolen;
            h.HaftaSonuIlave += tutar;

            Detay(new HesapSatiri
            {
                Plaka = h.Plaka,
                AdSoyad = h.AdSoyad,
                Kalem = KalemHaftaSonu,
                Tarife = hsTarife,
                Sinif = arac.Sinif,
                Km = km,
                TekSefer = arac.VardiyaIlaveTekSefer,
                BirimFiyat = fiyat,
                Tutar = tutar,
                FiyatYok = !fiyat.HasValue,
                OzetSutunu = "HaftaSonuIlave",
                Aciklama = hsTarife.ToLowerInvariant() + " baremi × ilave tek sefer / " + hsBolen.ToString("0.##")
            });
        }

        // ------------------------------------------------------------------ ring

        private void RingHesapla()
        {
            foreach (RingKaydi r in veri.RingKayitlari)
            {
                if (string.IsNullOrWhiteSpace(r.Plaka))
                {
                    Uyar(UyariSeviyesi.Uyari, "Ring", "Plakası olmayan ring satırı atlandı (günlük " + r.GunlukKm.ToString("0.##") + " km).");
                    continue;
                }

                AracHakedisi h = HakedisAl(r.Plaka);
                int? sinif = r.Sinif ?? h.Sinif;

                decimal ucret = 0m;
                bool ucretVar = sinif.HasValue && ayar.RingKmUcretleri.TryGetValue(sinif.Value, out ucret);
                if (!ucretVar)
                {
                    Uyar(UyariSeviyesi.Uyari, "Ring", "Ring km ücreti bulunamadı (sınıf: " + AracSiniflari.Ad(sinif, kurallar.AracSiniflari) + "); tutar 0.", r.Plaka);
                }

                decimal ilaveKm = r.IlaveKm + r.IlaveSefer * ayar.RingIlaveSeferKm;
                decimal gunluk = r.GunlukKm * ucret;
                decimal tutar = gunluk * r.GunSayisi + ilaveKm * ucret;
                h.Ring += tutar;

                Detay(new HesapSatiri
                {
                    Plaka = h.Plaka,
                    AdSoyad = h.AdSoyad,
                    Kalem = KalemRing,
                    Tarife = "Ring km ücreti",
                    Sinif = sinif,
                    Km = r.GunlukKm,
                    Gun = r.GunSayisi,
                    BirimFiyat = ucretVar ? ucret : (decimal?)null,
                    Tutar = tutar,
                    FiyatYok = !ucretVar,
                    OzetSutunu = "Ring",
                    Aciklama = "günlük km × km ücreti × gün" + (ilaveKm > 0 ? " + ilave " + ilaveKm.ToString("0.##") + " km × km ücreti" : "")
                               + (string.IsNullOrWhiteSpace(r.Aciklama) ? "" : " — " + r.Aciklama)
                });
            }
        }

        // ------------------------------------------------------------------ fazla mesai

        private void FazlaMesaiHesapla()
        {
            Dictionary<string, Hat> hatlar = new Dictionary<string, Hat>();
            foreach (Hat hat in veri.Hatlar)
            {
                string no = MetinYardimcisi.Anahtar(hat.HatNo);
                if (no.Length > 0 && !hatlar.ContainsKey(no))
                    hatlar[no] = hat;
            }

            string fmTarife = string.IsNullOrWhiteSpace(kurallar.FazlaMesaiTarifesi) ? Tarifeler.FazlaMesai : kurallar.FazlaMesaiTarifesi;
            int donemDisi = 0;
            foreach (FazlaMesaiKaydi fm in veri.FazlaMesaiKayitlari)
            {
                int? kayitDonemi = fm.Tarih.HasValue ? fm.Tarih.Value.Month : fm.Donem;

                // Excel ARAC!K: yalnızca hakediş ayına ait seferler toplanır
                if (kayitDonemi.HasValue && kayitDonemi.Value != ayar.Donem)
                {
                    donemDisi++;
                    continue;
                }

                if (string.IsNullOrWhiteSpace(fm.Plaka))
                {
                    Uyar(UyariSeviyesi.Uyari, "Fazla mesai", "Plakası olmayan fazla mesai satırı atlandı (" + (fm.Tarih.HasValue ? fm.Tarih.Value.ToString("dd.MM.yyyy") : "tarihsiz") + ").");
                    continue;
                }

                AracHakedisi h = HakedisAl(fm.Plaka);
                int? sinif = fm.Sinif ?? h.Sinif;

                decimal km = 0m;
                string hatAdi = "";
                if (fm.Km.HasValue)
                {
                    km = fm.Km.Value;
                }
                else
                {
                    Hat hat;
                    if (hatlar.TryGetValue(MetinYardimcisi.Anahtar(fm.HatNo), out hat))
                    {
                        km = hat.Km;
                        hatAdi = hat.HatAdi;
                    }
                    else
                    {
                        Uyar(UyariSeviyesi.Uyari, "Fazla mesai", "Hat no \"" + fm.HatNo + "\" hat listesinde yok; km bulunamadı.", fm.Plaka);
                    }
                }

                decimal? fiyat = km > 0 ? barem.Bul(fmTarife, kayitDonemi ?? ayar.Donem, km, sinif) : null;
                if (!fiyat.HasValue && km > 0)
                    FiyatYokUyarisi(fmTarife, km, sinif, fm.Plaka, KalemFazlaMesai);

                decimal tutar = (fiyat ?? 0m) * kurallar.FazlaMesaiCarpan;
                h.FazlaMesai += tutar;
                h.FazlaMesaiSeferSayisi++;

                Detay(new HesapSatiri
                {
                    Plaka = h.Plaka,
                    AdSoyad = h.AdSoyad,
                    Kalem = KalemFazlaMesai,
                    Tarife = fmTarife,
                    Sinif = sinif,
                    Km = km,
                    TekSefer = 1,
                    BirimFiyat = fiyat,
                    Tutar = tutar,
                    FiyatYok = !fiyat.HasValue,
                    OzetSutunu = "FazlaMesai",
                    Aciklama = (fm.Tarih.HasValue ? fm.Tarih.Value.ToString("dd.MM.yyyy") + " " : "")
                               + (string.IsNullOrWhiteSpace(fm.HatNo) ? "" : "hat " + fm.HatNo + " ")
                               + hatAdi
                               + (string.IsNullOrWhiteSpace(fm.Aciklama) ? "" : " — " + fm.Aciklama)
                });
            }

            if (donemDisi > 0)
                Uyar(UyariSeviyesi.Bilgi, "Fazla mesai", donemDisi + " fazla mesai seferi " + ayar.Donem + ". aya ait olmadığı için hesaba katılmadı.");
        }

        // ------------------------------------------------------------------ ekstra / farklı çalışma

        private void EkstraHesapla()
        {
            int plakasizAdet = 0;
            decimal plakasizToplam = 0m;
            foreach (EkstraCalisma e in veri.EkstraCalismalar)
            {
                bool plakasiz = string.IsNullOrWhiteSpace(e.Plaka);
                AracHakedisi h = plakasiz ? null : HakedisAl(e.Plaka);
                int? sinif = e.Sinif ?? (h != null ? h.Sinif : null);

                decimal tutar;
                decimal? fiyat = null;
                bool fiyatYok = false;
                string tarife = string.IsNullOrWhiteSpace(e.Tarife)
                    ? (string.IsNullOrWhiteSpace(kurallar.VarsayilanEkstraTarifesi) ? Tarifeler.Vardiya : kurallar.VarsayilanEkstraTarifesi)
                    : Tarifeler.Standart(e.Tarife, kurallar.Tarifeler);

                if (e.SabitTutar.HasValue)
                {
                    tutar = e.SabitTutar.Value;
                    tarife = "Sabit tutar";
                }
                else
                {
                    if (e.Km > 0 && e.TekSefer > 0 && e.Gun > 0)
                    {
                        fiyat = barem.Bul(tarife, ayar.Donem, e.Km, sinif);
                        fiyatYok = !fiyat.HasValue;
                        if (fiyatYok)
                            FiyatYokUyarisi(tarife, e.Km, sinif, e.Plaka, KalemEkstra);
                    }
                    tutar = e.Gun * e.TekSefer / 2m * (fiyat ?? 0m);
                }

                if (plakasiz)
                {
                    if (tutar != 0m || e.Kesinti != 0m)
                    {
                        sonuc.PlakasizTutar += tutar - e.Kesinti;
                        plakasizAdet++;
                        plakasizToplam += tutar - e.Kesinti;
                    }
                }
                else
                {
                    h.Ekstra += tutar;
                    h.Kesinti += e.Kesinti;
                }

                Detay(new HesapSatiri
                {
                    Plaka = plakasiz ? "(plakasız)" : h.Plaka,
                    AdSoyad = plakasiz ? "" : h.AdSoyad,
                    Kalem = KalemEkstra,
                    Tarife = tarife,
                    Sinif = sinif,
                    Km = e.SabitTutar.HasValue ? (decimal?)null : e.Km,
                    TekSefer = e.SabitTutar.HasValue ? (decimal?)null : e.TekSefer,
                    Gun = e.SabitTutar.HasValue ? (decimal?)null : e.Gun,
                    BirimFiyat = fiyat,
                    Tutar = tutar,
                    FiyatYok = fiyatYok,
                    OzetSutunu = "Ekstra",
                    Aciklama = (e.Aciklama ?? "") + (e.Kesinti != 0m ? " — kesinti: " + MetinYardimcisi.Para(e.Kesinti) : "")
                });
            }

            if (plakasizAdet > 0)
                Uyar(UyariSeviyesi.Uyari, "Ekstra çalışma",
                    "Plakası boş " + plakasizAdet + " ekstra çalışma satırı (toplam " + MetinYardimcisi.Para(plakasizToplam)
                    + " TL) hiçbir araca yazılmadı. Detay sekmesinde \"(plakasız)\" olarak görünür.");
        }

        // ------------------------------------------------------------------ elle girilen kalemler

        private void EkKalemleriHesapla()
        {
            foreach (EkKalem k in veri.EkKalemler)
            {
                if (string.IsNullOrWhiteSpace(k.Plaka))
                {
                    Uyar(UyariSeviyesi.Uyari, "Ek kalemler", "Plakası olmayan \"" + k.Tur + "\" satırı atlandı (" + MetinYardimcisi.Para(k.Tutar) + " TL).");
                    continue;
                }

                AracHakedisi h = HakedisAl(k.Plaka);
                string tur = MetinYardimcisi.Anahtar(k.Tur);
                string kalem;
                string sutun;

                if (tur.Contains("kesinti") || tur.Contains("ceza"))
                {
                    h.Kesinti += Math.Abs(k.Tutar);
                    kalem = KalemKesinti;
                    sutun = "Kesinti";
                }
                else if (tur.Contains("vardiyayardim"))
                {
                    h.VardiyaYardim += k.Tutar;
                    kalem = KalemVardiyaYardim;
                    sutun = "VardiyaYardim";
                }
                else if (tur.Contains("haftasonu"))
                {
                    h.HaftaSonuIlave += k.Tutar;
                    kalem = KalemHaftaSonu;
                    sutun = "HaftaSonuIlave";
                }
                else
                {
                    if (!(tur.Contains("ekstra") || tur.Contains("extra") || tur.Contains("exstra") || tur.Contains("farkli") || tur.Contains("ekodeme")))
                        Uyar(UyariSeviyesi.Bilgi, "Ek kalemler", "\"" + k.Tur + "\" türü tanınmadı; ekstra çalışmaya eklendi.", k.Plaka);
                    h.Ekstra += k.Tutar;
                    kalem = KalemEkstra;
                    sutun = "Ekstra";
                }

                Detay(new HesapSatiri
                {
                    Plaka = h.Plaka,
                    AdSoyad = h.AdSoyad,
                    Kalem = kalem,
                    Tarife = "Elle girilen tutar",
                    Tutar = kalem == KalemKesinti ? -Math.Abs(k.Tutar) : k.Tutar,
                    OzetSutunu = sutun,
                    Aciklama = k.Aciklama
                });
            }
        }

        // ------------------------------------------------------------------ toplamlar ve rapor

        private void Toplamlar()
        {
            HashSet<string> fiyatEksik = new HashSet<string>(
                sonuc.Detaylar.Where(d => d.FiyatYok).Select(d => MetinYardimcisi.PlakaAnahtari(d.Plaka)));

            foreach (AracHakedisi h in hakedisler.Values)
            {
                h.Matrah = h.Normal + h.Vardiya + h.Teknokent + h.Ring + h.FazlaMesai
                         + h.HaftaSonuIlave + h.VardiyaYardim + h.Ekstra - h.Kesinti;
                h.Kdv = h.Matrah * ayar.KdvOrani;
                h.Tevkifat = h.Kdv * ayar.TevkifatOrani;
                h.GenelToplam = h.Matrah + h.Kdv - h.Tevkifat;
                h.FiyatEksik = fiyatEksik.Contains(MetinYardimcisi.PlakaAnahtari(h.Plaka));
            }

            // Araç listesindekiler kaynaktaki sırayla, listede olmayanlar en sonda
            int sira = 1;
            foreach (AracHakedisi h in hakedisler.Values.OrderBy(x => x.AracListesindeYok).ThenBy(x => x.Sira))
            {
                h.Sira = sira++;
                sonuc.Araclar.Add(h);
            }
        }

        private void RaporHazirla()
        {
            ServisRaporu r = sonuc.Rapor;

            foreach (Arac a in araclar.Values)
            {
                if (a.Sinif.HasValue)
                {
                    int adet;
                    r.AracSayilari.TryGetValue(a.Sinif.Value, out adet);
                    r.AracSayilari[a.Sinif.Value] = adet + 1;
                }

                foreach (HizmetTuru tur in hizmetTurleri)
                {
                    HizmetCalismasi c = CalismaBul(a, tur.Kod);
                    if (string.IsNullOrWhiteSpace(tur.RaporGrubu) || c == null || c.Km <= 0)
                        continue;

                    string raporGrubu = tur.RaporGrubu.Trim();
                    SortedDictionary<int, int> grup;
                    if (!r.HatSayilari.TryGetValue(raporGrubu, out grup))
                    {
                        grup = new SortedDictionary<int, int>();
                        r.HatSayilari[raporGrubu] = grup;
                    }
                    int sinif = a.Sinif ?? 0;
                    int hat;
                    grup.TryGetValue(sinif, out hat);
                    grup[sinif] = hat + 1;

                    KmRaporSatiri km;
                    if (!r.KmDagilimi.TryGetValue(c.Km, out km))
                    {
                        km = new KmRaporSatiri { Km = c.Km };
                        r.KmDagilimi[c.Km] = km;
                    }
                    Ekle(km.Koltuk, raporGrubu, sinif);
                    Ekle(km.HatSayisi, raporGrubu, 1);
                    r.ToplamKoltuk += sinif;
                }
            }

            // Km bazında tutarlar (Excel: SERVİS RAPORU E/H/K sütunları):
            //   Normal    = NORMAL;  Vardiya = NORMAL 2 + VARDİYA 1 + VARDİYA 2 + hafta sonu ilave (Vardiya 1 km'sine göre)
            //   Teknokent = TEKNOKENT.  Excel'de NORMAL 1 bu tabloya girmiyor; kurallardaki ServisRaporuTutarinaDahil ile yönetilir.
            foreach (HesapSatiri d in sonuc.Detaylar)
            {
                if (!d.Km.HasValue)
                    continue;
                string grup;
                if (d.Kalem == KalemHaftaSonu)
                    grup = "Vardiya";
                else
                {
                    HizmetTuru tur = HizmetTurleri.Bul(d.Kalem, hizmetTurleri);
                    if (tur == null || !tur.ServisRaporuTutarinaDahil)
                        continue;
                    grup = tur.OzetKolonu == OzetKolonu.Vardiya ? "Vardiya" : tur.OzetKolonu.ToString();
                }
                KmRaporSatiri km;
                if (!r.KmDagilimi.TryGetValue(d.Km.Value, out km))
                {
                    km = new KmRaporSatiri { Km = d.Km.Value };
                    r.KmDagilimi[d.Km.Value] = km;
                }
                decimal t;
                km.Tutar.TryGetValue(grup, out t);
                km.Tutar[grup] = t + d.Tutar;
            }

            r.Matrah = sonuc.ToplamMatrah;
            r.Kdv = sonuc.ToplamKdv;
            r.MatrahArtiKdv = r.Matrah + r.Kdv;
        }

        private static void Ekle(Dictionary<string, int> sozluk, string anahtar, int deger)
        {
            int mevcut;
            sozluk.TryGetValue(anahtar, out mevcut);
            sozluk[anahtar] = mevcut + deger;
        }

        // ------------------------------------------------------------------ yardımcılar

        private void Detay(HesapSatiri satir)
        {
            sonuc.Detaylar.Add(satir);
        }

        private void Uyar(UyariSeviyesi seviye, string konu, string mesaj, string plaka = null)
        {
            sonuc.Uyarilar.Add(new Uyari(seviye, konu, mesaj, plaka));
        }

        private void FiyatYokUyarisi(string tarife, decimal km, int? sinif, string plaka, string kalem)
        {
            string ek = "";
            IList<decimal> kademeler = barem.KmKademeleri(tarife);
            if (kademeler.Count > 0 && !kademeler.Contains(km))
                ek = " Tarifedeki km kademeleri: " + string.Join(", ", kademeler.Select(k => k.ToString("0.##")));

            Uyar(UyariSeviyesi.Uyari, "Fiyat bulunamadı",
                kalem + ": \"" + tarife + "\" tarifesinde " + ayar.Donem + ". ay, " + km.ToString("0.##") + " km, "
                + (sinif.HasValue ? AracSiniflari.Ad(sinif, kurallar.AracSiniflari) + " (" + sinif + ")" : "sınıfı bilinmeyen araç")
                + " için fiyat yok; tutar 0." + ek, plaka);
        }
    }
}
