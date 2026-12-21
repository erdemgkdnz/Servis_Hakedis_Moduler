using System.Collections.Generic;
using System.Linq;

namespace Servis_Hakedis_Uygulamasi
{
    /// <summary>
    /// Barem fiyatlarını arar. Excel'deki
    /// SUMIFS(AYARLAR!D15:D31; AYARLAR!B15:B31; dönem; AYARLAR!C15:C31; km) formüllerinin karşılığıdır.
    /// </summary>
    public class BaremTablosu
    {
        private readonly Dictionary<string, List<BaremSatiri>> tarifeler = new Dictionary<string, List<BaremSatiri>>();
        private readonly IList<TarifeTanimi> tarifeTanimlari;
        private readonly bool aralikEslestir;

        public BaremTablosu(IEnumerable<BaremSatiri> satirlar, IList<TarifeTanimi> tarifeTanimlari = null, bool aralikEslestir = false)
        {
            this.tarifeTanimlari = tarifeTanimlari;
            this.aralikEslestir = aralikEslestir;
            foreach (BaremSatiri satir in satirlar)
            {
                string anahtar = MetinYardimcisi.Anahtar(Tarifeler.Standart(satir.Tarife, tarifeTanimlari));
                List<BaremSatiri> liste;
                if (!tarifeler.TryGetValue(anahtar, out liste))
                {
                    liste = new List<BaremSatiri>();
                    tarifeler[anahtar] = liste;
                }
                liste.Add(satir);
            }
        }

        public bool TarifeVarMi(string tarife)
        {
            return tarifeler.ContainsKey(MetinYardimcisi.Anahtar(Tarifeler.Standart(tarife, tarifeTanimlari)));
        }

        public IEnumerable<string> TarifeAdlari
        {
            get { return tarifeler.Values.Select(l => Tarifeler.Standart(l[0].Tarife, tarifeTanimlari)); }
        }

        /// <summary>
        /// Fiyatı bulur. Önce dönemi tutan satıra, yoksa dönemi boş (her ay geçerli) satıra bakar.
        /// Varsayılan olarak km tam eşleşmelidir (Excel'de de öyle); aralık eşleştirme açıksa bir üst km kademesini alır.
        /// </summary>
        public decimal? Bul(string tarife, int donem, decimal km, int? sinif)
        {
            if (!sinif.HasValue)
                return null;

            List<BaremSatiri> liste;
            if (!tarifeler.TryGetValue(MetinYardimcisi.Anahtar(Tarifeler.Standart(tarife, tarifeTanimlari)), out liste))
                return null;

            BaremSatiri satir = liste.FirstOrDefault(s => s.Km == km && s.Donem == donem)
                             ?? liste.FirstOrDefault(s => s.Km == km && !s.Donem.HasValue);

            if (satir == null && aralikEslestir && km > 0)
            {
                satir = liste.Where(s => s.Donem == donem && s.Km >= km).OrderBy(s => s.Km).FirstOrDefault()
                     ?? liste.Where(s => !s.Donem.HasValue && s.Km >= km).OrderBy(s => s.Km).FirstOrDefault();
            }

            if (satir == null)
                return null;

            decimal fiyat;
            if (satir.Fiyatlar.TryGetValue(sinif.Value, out fiyat))
                return fiyat;
            return null;
        }

        /// <summary>Tarifedeki km kademeleri (uyarı mesajlarında önermek için).</summary>
        public IList<decimal> KmKademeleri(string tarife)
        {
            List<BaremSatiri> liste;
            if (!tarifeler.TryGetValue(MetinYardimcisi.Anahtar(Tarifeler.Standart(tarife, tarifeTanimlari)), out liste))
                return new List<decimal>();
            return liste.Select(s => s.Km).Distinct().OrderBy(k => k).ToList();
        }
    }
}
