using System;

namespace BorsaWeb.Models
{
    public class GecmisIslem
    {
        public int Id { get; set; }
        public string Sembol { get; set; }
        public int Adet { get; set; }
        public double AlisFiyati { get; set; }
        public double SatisFiyati { get; set; }
        public double KarZarar { get; set; }
        public DateTime Tarih { get; set; }
    }
}