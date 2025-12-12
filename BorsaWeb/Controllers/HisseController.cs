using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Http;
using System.Data.SqlClient;
using BorsaWeb.Models;
using System.Collections.Generic;
using System.Xml;
using HtmlAgilityPack;
using System.Globalization;
using System;
using System.Linq;
using System.Net.Http; // 🌍 İNTERNET BAĞLANTISI İÇİN ŞART

namespace BorsaWeb.Controllers
{
    public class HisseController : Controller
    {
        string baglantiAdresi = @"Server=DESKTOP-QTSHQ8F\SQLEXPRESS; Database=BorsaDB; Integrated Security=True; TrustServerCertificate=True;";

        // 1. ANA SAYFA (YEDEKLİ HABER SİSTEMİ)
        public IActionResult Index()
        {
            if (HttpContext.Session.GetString("GirisDurumu") != "Basarili") return RedirectToAction("Giris", "Login");

            // --- 📰 HABERLERİ ÇEK (CNN TÜRK + YEDEK NTV) ---
            List<Haber> haberler = new List<Haber>();
            try
            {
                // Önce CNN Türk Ekonomi Haberlerini deneyelim
                haberler = HaberCek("https://www.cnnturk.com/feed/rss/ekonomi/index.rss");

                // Eğer CNN'den haber gelmezse (Liste boşsa), NTV Ekonomi'yi dene
                if (haberler.Count == 0)
                {
                    haberler = HaberCek("https://www.ntv.com.tr/ekonomi.rss");
                }
            }
            catch
            {
                // İkisi de çalışmazsa manuel bir uyarı ekle
                haberler.Add(new Haber { Baslik = "⚠️ Haber akışına şu an ulaşılamıyor.", Link = "#", Tarih = DateTime.Now.ToString("HH:mm") });
            }
            ViewBag.Haberler = haberler;
            // ------------------------------------------------

            // DÖVİZ
            double dolarKuru = 0;
            try
            {
                var xmlDoc = new XmlDocument();
                xmlDoc.Load("https://www.tcmb.gov.tr/kurlar/today.xml");
                dolarKuru = Convert.ToDouble(xmlDoc.SelectSingleNode("Tarih_Date/Currency[@Kod='USD']/BanknoteSelling").InnerXml.Replace(".", ","));
                double euroKuru = Convert.ToDouble(xmlDoc.SelectSingleNode("Tarih_Date/Currency[@Kod='EUR']/BanknoteSelling").InnerXml.Replace(".", ","));
                ViewBag.Dolar = dolarKuru.ToString("N2");
                ViewBag.Euro = euroKuru.ToString("N2");
            }
            catch { ViewBag.Dolar = "0,00"; ViewBag.Euro = "0,00"; }

            // HİSSELER
            List<Hisse> hisselerim = new List<Hisse>();
            double toplamVarlik = 0;
            double toplamMaliyet = 0;
            List<string> grafikEtiketleri = new List<string>();
            List<double> grafikVerileri = new List<double>();

            using (SqlConnection baglanti = new SqlConnection(baglantiAdresi))
            {
                baglanti.Open();
                SqlCommand komut = new SqlCommand("SELECT * FROM Hisseler", baglanti);
                SqlDataReader okuyucu = komut.ExecuteReader();
                while (okuyucu.Read())
                {
                    Hisse h = new Hisse();
                    h.Id = Convert.ToInt32(okuyucu["Id"]);
                    h.Sembol = okuyucu["Sembol"].ToString();
                    h.SirketAdi = okuyucu["SirketAdi"].ToString();
                    h.Fiyat = Convert.ToDouble(okuyucu["Fiyat"]);
                    h.Maliyet = okuyucu["Maliyet"] != DBNull.Value ? Convert.ToDouble(okuyucu["Maliyet"]) : h.Fiyat;
                    h.Adet = Convert.ToInt32(okuyucu["Adet"]);

                    hisselerim.Add(h);
                    double guncelDeger = h.Fiyat * h.Adet;
                    toplamVarlik += guncelDeger;
                    toplamMaliyet += (h.Maliyet * h.Adet);
                    grafikEtiketleri.Add(h.Sembol);
                    grafikVerileri.Add(guncelDeger);
                }
            }

            ViewBag.ToplamPara = toplamVarlik;
            ViewBag.ToplamKarZarar = toplamVarlik - toplamMaliyet;
            ViewBag.Semboller = grafikEtiketleri;
            ViewBag.Degerler = grafikVerileri;
            ViewBag.ToplamDolarVarlik = dolarKuru > 0 ? (toplamVarlik / dolarKuru) : 0;

            return View(hisselerim);
        }

        // 🛠️ YARDIMCI METOT: RSS ÇEKİCİ
        private List<Haber> HaberCek(string url)
        {
            List<Haber> liste = new List<Haber>();
            try
            {
                using (var client = new HttpClient())
                {
                    // Tarayıcı taklidi yap
                    client.DefaultRequestHeaders.Add("User-Agent", "Mozilla/5.0 (Windows NT 10.0; Win64; x64) Chrome/120.0.0.0 Safari/537.36");
                    string xmlData = client.GetStringAsync(url).Result;

                    var rss = new XmlDocument();
                    rss.LoadXml(xmlData);
                    var items = rss.SelectNodes("//item");

                    if (items != null)
                    {
                        foreach (XmlNode item in items)
                        {
                            if (liste.Count >= 5) break; // En son 5 haber
                            Haber h = new Haber();
                            h.Baslik = item["title"].InnerText;
                            h.Link = item["link"].InnerText;
                            // Tarihten sadece saati veya günü alalım (Okunurluk için)
                            try
                            {
                                h.Tarih = item["pubDate"].InnerText.Substring(0, 16);
                            }
                            catch { h.Tarih = "Az Önce"; }

                            liste.Add(h);
                        }
                    }
                }
            }
            catch { } // Hata olursa boş liste dön
            return liste;
        }

        public IActionResult Grafik(string id)
        {
            if (HttpContext.Session.GetString("GirisDurumu") != "Basarili") return RedirectToAction("Giris", "Login");
            ViewBag.Sembol = id;
            return View();
        }

        public IActionResult GecmisIslemler()
        {
            if (HttpContext.Session.GetString("GirisDurumu") != "Basarili") return RedirectToAction("Giris", "Login");
            List<GecmisIslem> islemler = new List<GecmisIslem>();
            double toplamGerceklesenKar = 0;
            using (SqlConnection baglanti = new SqlConnection(baglantiAdresi))
            {
                baglanti.Open();
                SqlCommand komut = new SqlCommand("SELECT * FROM GecmisIslemler ORDER BY Tarih DESC", baglanti);
                SqlDataReader okuyucu = komut.ExecuteReader();
                while (okuyucu.Read())
                {
                    GecmisIslem islem = new GecmisIslem();
                    islem.Id = Convert.ToInt32(okuyucu["Id"]);
                    islem.Sembol = okuyucu["Sembol"].ToString();
                    islem.Adet = Convert.ToInt32(okuyucu["Adet"]);
                    islem.AlisFiyati = Convert.ToDouble(okuyucu["AlisFiyati"]);
                    islem.SatisFiyati = Convert.ToDouble(okuyucu["SatisFiyati"]);
                    islem.KarZarar = Convert.ToDouble(okuyucu["KarZarar"]);
                    islem.Tarih = Convert.ToDateTime(okuyucu["Tarih"]);
                    islemler.Add(islem);
                    toplamGerceklesenKar += islem.KarZarar;
                }
            }
            ViewBag.ToplamGerceklesenKar = toplamGerceklesenKar;
            return View(islemler);
        }

        [HttpGet]
        public IActionResult Ekle() { return View(); }

        [HttpPost]
        public IActionResult Ekle(Hisse h)
        {
            using (SqlConnection baglanti = new SqlConnection(baglantiAdresi))
            {
                baglanti.Open();
                string sql = "INSERT INTO Hisseler (Sembol, SirketAdi, Fiyat, Maliyet, Adet) VALUES (@p1, @p2, @p3, @p4, @p5)";
                SqlCommand komut = new SqlCommand(sql, baglanti);
                komut.Parameters.AddWithValue("@p1", h.Sembol.ToUpper());
                komut.Parameters.AddWithValue("@p2", h.SirketAdi);
                komut.Parameters.AddWithValue("@p3", h.Fiyat);
                komut.Parameters.AddWithValue("@p4", h.Maliyet);
                komut.Parameters.AddWithValue("@p5", h.Adet);
                komut.ExecuteNonQuery();
            }
            return RedirectToAction("Index");
        }

        public IActionResult Sat(int id)
        {
            using (SqlConnection baglanti = new SqlConnection(baglantiAdresi))
            {
                baglanti.Open();
                SqlCommand bulKomut = new SqlCommand("SELECT * FROM Hisseler WHERE Id=@id", baglanti);
                bulKomut.Parameters.AddWithValue("@id", id);
                SqlDataReader okuyucu = bulKomut.ExecuteReader();
                if (okuyucu.Read())
                {
                    string sembol = okuyucu["Sembol"].ToString();
                    int adet = Convert.ToInt32(okuyucu["Adet"]);
                    double maliyet = Convert.ToDouble(okuyucu["Maliyet"]);
                    double guncelFiyat = Convert.ToDouble(okuyucu["Fiyat"]);
                    double karZarar = (guncelFiyat - maliyet) * adet;
                    okuyucu.Close();
                    string arsivSql = "INSERT INTO GecmisIslemler (Sembol, Adet, AlisFiyati, SatisFiyati, KarZarar, Tarih) VALUES (@p1, @p2, @p3, @p4, @p5, @p6)";
                    SqlCommand arsivKomut = new SqlCommand(arsivSql, baglanti);
                    arsivKomut.Parameters.AddWithValue("@p1", sembol);
                    arsivKomut.Parameters.AddWithValue("@p2", adet);
                    arsivKomut.Parameters.AddWithValue("@p3", maliyet);
                    arsivKomut.Parameters.AddWithValue("@p4", guncelFiyat);
                    arsivKomut.Parameters.AddWithValue("@p5", karZarar);
                    arsivKomut.Parameters.AddWithValue("@p6", DateTime.Now);
                    arsivKomut.ExecuteNonQuery();
                    SqlCommand silKomut = new SqlCommand("DELETE FROM Hisseler WHERE Id = @id", baglanti);
                    silKomut.Parameters.AddWithValue("@id", id);
                    silKomut.ExecuteNonQuery();
                }
            }
            return RedirectToAction("Index");
        }

        public IActionResult PiyasayiGuncelle()
        {
            using (SqlConnection baglanti = new SqlConnection(baglantiAdresi))
            {
                baglanti.Open();
                List<Hisse> hisseler = new List<Hisse>();
                SqlCommand komut = new SqlCommand("SELECT * FROM Hisseler", baglanti);
                SqlDataReader okuyucu = komut.ExecuteReader();
                while (okuyucu.Read())
                {
                    Hisse h = new Hisse();
                    h.Id = Convert.ToInt32(okuyucu["Id"]);
                    h.Sembol = okuyucu["Sembol"].ToString();
                    h.Fiyat = Convert.ToDouble(okuyucu["Fiyat"]);
                    hisseler.Add(h);
                }
                okuyucu.Close();
                foreach (var h in hisseler)
                {
                    double yeniFiyat = CanliFiyatBul(h.Sembol);
                    if (yeniFiyat == 0)
                    {
                        Random rastgele = new Random();
                        yeniFiyat = h.Fiyat + (h.Fiyat * (rastgele.NextDouble() * 4 - 2) / 100);
                    }
                    SqlCommand updateKomut = new SqlCommand("UPDATE Hisseler SET Fiyat = @fiyat WHERE Id = @id", baglanti);
                    updateKomut.Parameters.AddWithValue("@fiyat", yeniFiyat);
                    updateKomut.Parameters.AddWithValue("@id", h.Id);
                    updateKomut.ExecuteNonQuery();
                }
            }
            return RedirectToAction("Index");
        }

        public IActionResult Analiz()
        {
            if (HttpContext.Session.GetString("GirisDurumu") != "Basarili") return RedirectToAction("Giris", "Login");
            List<string> tavsiyeler = new List<string>();
            List<Hisse> hisseler = new List<Hisse>();
            using (SqlConnection baglanti = new SqlConnection(baglantiAdresi))
            {
                baglanti.Open();
                SqlCommand komut = new SqlCommand("SELECT * FROM Hisseler", baglanti);
                SqlDataReader okuyucu = komut.ExecuteReader();
                while (okuyucu.Read())
                {
                    Hisse h = new Hisse();
                    h.Sembol = okuyucu["Sembol"].ToString();
                    h.Fiyat = Convert.ToDouble(okuyucu["Fiyat"]);
                    h.Maliyet = okuyucu["Maliyet"] != DBNull.Value ? Convert.ToDouble(okuyucu["Maliyet"]) : h.Fiyat;
                    h.Adet = Convert.ToInt32(okuyucu["Adet"]);
                    hisseler.Add(h);
                }
            }
            if (hisseler.Count < 3) tavsiyeler.Add("⚠️ **Risk Uyarısı:** Portföyünde çok az çeşit var. Farklı sektörlerden en az 3-4 hisse daha eklemelisin.");
            foreach (var h in hisseler)
            {
                if (h.KarZararYuzdesi > 40) tavsiyeler.Add($"🚀 **Kâr Fırsatı ({h.Sembol}):** Tebrikler! %{h.KarZararYuzdesi:N0} kâra ulaştın. Kârı realize etmeyi düşünebilirsin.");
                else if (h.KarZararYuzdesi < -10) tavsiyeler.Add($"📉 **Zarar Kes ({h.Sembol}):** Zarar %{Math.Abs(h.KarZararYuzdesi):N0} seviyesine ulaştı. Stop-loss koymayı değerlendir.");
            }
            if (hisseler.Count == 0) tavsiyeler.Add("ℹ️ Portföyün bomboş. Analiz yapabilmem için önce hisse eklemelisin.");
            else if (tavsiyeler.Count == 0) tavsiyeler.Add("✅ **Durum Stabil:** Portföyünde şu an acil bir risk görünmüyor.");
            ViewBag.Tavsiyeler = tavsiyeler;
            return View();
        }

        private double CanliFiyatBul(string sembol)
        {
            try
            {
                HtmlWeb web = new HtmlWeb();
                web.UserAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) Chrome/120.0.0.0 Safari/537.36";
                HtmlDocument doc = web.Load($"https://borsa.doviz.com/hisseler/{sembol.ToLower()}");
                var kutular = doc.DocumentNode.SelectNodes("//div[contains(@class, 'text-4xl')]");
                if (kutular != null)
                {
                    foreach (var kutu in kutular)
                    {
                        string temiz = kutu.InnerText.Trim().Replace(".", "").Replace(",", ".");
                        if (double.TryParse(temiz, NumberStyles.Any, CultureInfo.InvariantCulture, out double fiyat) && fiyat < 20000)
                            return fiyat;
                    }
                }
            }
            catch { return 0; }
            return 0;
        }
    }
}