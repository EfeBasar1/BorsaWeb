namespace BorsaWeb.Models
{
    public class Hisse
    {
        public int Id { get; set; }
        public string Sembol { get; set; }
        public string SirketAdi { get; set; }
        public int Adet { get; set; }

        public double Fiyat { get; set; }   // Şu anki Güncel Fiyat
        public double Maliyet { get; set; } // Bizim Alış Fiyatımız (YENİ)

        // Kâr/Zarar Oranı Hesaplama (Otomatik)
        public double KarZararYuzdesi
        {
            get
            {
                if (Maliyet == 0) return 0;
                // Formül: ((Güncel - Maliyet) / Maliyet) * 100
                return ((Fiyat - Maliyet) / Maliyet) * 100;
            }
        }

        // Net Kâr/Zarar Miktarı (TL olarak)
        public double NetKarZarar
        {
            get
            {
                return (Fiyat - Maliyet) * Adet;
            }
        }
    }
}