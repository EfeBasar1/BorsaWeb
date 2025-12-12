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
using System.Net.Http;
using OfficeOpenXml; // 📊 EXCEL İÇİN GEREKLİ KÜTÜPHANE

namespace BorsaWeb.Controllers
{
    public class HisseController : Controller
    {
        string baglantiAdresi = @"Server=DESKTOP-QTSHQ8F\SQLEXPRESS; Database=BorsaDB; Integrated Security=True; TrustServerCertificate=True;";

        // 1. ANA SAYFA
        public IActionResult Index()
        {
            if (HttpContext.Session.GetString("GirisDurumu") != "Basarili") return RedirectToAction("Giris", "Login");

            // HABERLER
            List<Haber> haberler = new List<Haber>();
            try
            {
                haberler = HaberCek("https://www.cnnturk.com/feed/rss/ekonomi/index.rss");
                if (haberler.Count == 0) haberler = HaberCek("https://www.ntv.com.tr/ekonomi.rss");
            }
            catch { haberler.Add(new Haber { Baslik = "⚠️ Haber akışına ulaşılamıyor.", Link = "#", Tarih = DateTime.Now.ToString("HH:mm") }); }
            ViewBag.Haberler = haberler;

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

        // 📊 YENİ: EXCEL RAPORU İNDİR
        public IActionResult ExcelIndir()
        {
            if (HttpContext.Session.GetString("GirisDurumu") != "Basarili") return RedirectToAction("Giris", "Login");

            // Lisans Ayarı (Ücretsiz kullanım için şart)
            // Tam adres veriyoruz ki karışıklık olmasın
            // EPPlus 8 İçin Yeni Lisans Kodu (Senin Adına Lisansladık)
            OfficeOpenXml.ExcelPackage.License.SetNonCommercialPersonal("Efe");

            using (var package = new ExcelPackage())
            {
                var workSheet = package.Workbook.Worksheets.Add("Portföy Raporu");

                // --- BAŞLIKLAR ---
                workSheet.Cells[1, 1].Value = "Sembol";
                workSheet.Cells[1, 2].Value = "Şirket Adı";
                workSheet.Cells[1, 3].Value = "Adet";
                workSheet.Cells[1, 4].Value = "Maliyet (TL)";
                workSheet.Cells[1, 5].Value = "Güncel Fiyat (TL)";
                workSheet.Cells[1, 6].Value = "Toplam Değer (TL)";
                workSheet.Cells[1, 7].Value = "Kâr/Zarar (TL)";

                // Başlıkları Kalın Yap
                using (var range = workSheet.Cells[1, 1, 1, 7])
                {
                    range.Style.Font.Bold = true;
                    range.Style.Fill.PatternType = OfficeOpenXml.Style.ExcelFillStyle.Solid;
                    range.Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.LightGray);
                }

                // --- VERİLERİ DOLDUR ---
                int satir = 2;
                using (SqlConnection baglanti = new SqlConnection(baglantiAdresi))
                {
                    baglanti.Open();
                    SqlCommand komut = new SqlCommand("SELECT * FROM Hisseler", baglanti);
                    SqlDataReader okuyucu = komut.ExecuteReader();
                    while (okuyucu.Read())
                    {
                        double fiyat = Convert.ToDouble(okuyucu["Fiyat"]);
                        double maliyet = okuyucu["Maliyet"] != DBNull.Value ? Convert.ToDouble(okuyucu["Maliyet"]) : fiyat;
                        int adet = Convert.ToInt32(okuyucu["Adet"]);
                        double toplamDeger = fiyat * adet;
                        double karZarar = (fiyat - maliyet) * adet;

                        workSheet.Cells[satir, 1].Value = okuyucu["Sembol"].ToString();
                        workSheet.Cells[satir, 2].Value = okuyucu["SirketAdi"].ToString();
                        workSheet.Cells[satir, 3].Value = adet;
                        workSheet.Cells[satir, 4].Value = maliyet;
                        workSheet.Cells[satir, 5].Value = fiyat;
                        workSheet.Cells[satir, 6].Value = toplamDeger;
                        workSheet.Cells[satir, 7].Value = karZarar;

                        // Kâr ise Yeşil, Zarar ise Kırmızı yap
                        if (karZarar >= 0) workSheet.Cells[satir, 7].Style.Font.Color.SetColor(System.Drawing.Color.Green);
                        else workSheet.Cells[satir, 7].Style.Font.Color.SetColor(System.Drawing.Color.Red);

                        satir++;
                    }
                }

                // Sütunları Otomatik Genişlet
                workSheet.Cells.AutoFitColumns();

                // Dosyayı İndir
                var stream = new System.IO.MemoryStream();
                package.SaveAs(stream);
                string dosyaAdi = "Portfoy_Raporu_" + DateTime.Now.ToString("yyyy-MM-dd_HH-mm") + ".xlsx";

                stream.Position = 0;
                return File(stream, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", dosyaAdi);
            }
        }

        // Diğer Metotlar (Aynı)
        private List<Haber> HaberCek(string url)
        {
            List<Haber> liste = new List<Haber>();
            try
            {
                using (var client = new HttpClient())
                {
                    client.DefaultRequestHeaders.Add("User-Agent", "Mozilla/5.0 (Windows NT 10.0; Win64; x64) Chrome/120.0.0.0 Safari/537.36");
                    string xmlData = client.GetStringAsync(url).Result;
                    var rss = new XmlDocument(); rss.LoadXml(xmlData);
                    var items = rss.SelectNodes("//item");
                    if (items != null)
                    {
                        foreach (XmlNode item in items)
                        {
                            if (liste.Count >= 5) break;
                            Haber h = new Haber();
                            h.Baslik = item["title"].InnerText;
                            h.Link = item["link"].InnerText;
                            try { h.Tarih = item["pubDate"].InnerText.Substring(0, 16); } catch { h.Tarih = "Az Önce"; }
                            liste.Add(h);
                        }
                    }
                }
            }
            catch { }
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

        [HttpGet] public IActionResult Ekle() { return View(); }
        [HttpPost]
        public IActionResult Ekle(Hisse h)
        {
            using (SqlConnection baglanti = new SqlConnection(baglantiAdresi))
            {
                baglanti.Open();
                SqlCommand komut = new SqlCommand("INSERT INTO Hisseler (Sembol, SirketAdi, Fiyat, Maliyet, Adet) VALUES (@p1, @p2, @p3, @p4, @p5)", baglanti);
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
                    SqlCommand arsivKomut = new SqlCommand("INSERT INTO GecmisIslemler (Sembol, Adet, AlisFiyati, SatisFiyati, KarZarar, Tarih) VALUES (@p1, @p2, @p3, @p4, @p5, @p6)", baglanti);
                    arsivKomut.Parameters.AddWithValue("@p1", sembol); arsivKomut.Parameters.AddWithValue("@p2", adet); arsivKomut.Parameters.AddWithValue("@p3", maliyet); arsivKomut.Parameters.AddWithValue("@p4", guncelFiyat); arsivKomut.Parameters.AddWithValue("@p5", karZarar); arsivKomut.Parameters.AddWithValue("@p6", DateTime.Now);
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
                while (okuyucu.Read()) { Hisse h = new Hisse(); h.Id = Convert.ToInt32(okuyucu["Id"]); h.Sembol = okuyucu["Sembol"].ToString(); h.Fiyat = Convert.ToDouble(okuyucu["Fiyat"]); hisseler.Add(h); }
                okuyucu.Close();
                foreach (var h in hisseler)
                {
                    double yeniFiyat = CanliFiyatBul(h.Sembol);
                    if (yeniFiyat == 0) { Random rastgele = new Random(); yeniFiyat = h.Fiyat + (h.Fiyat * (rastgele.NextDouble() * 4 - 2) / 100); }
                    SqlCommand updateKomut = new SqlCommand("UPDATE Hisseler SET Fiyat = @fiyat WHERE Id = @id", baglanti);
                    updateKomut.Parameters.AddWithValue("@fiyat", yeniFiyat); updateKomut.Parameters.AddWithValue("@id", h.Id); updateKomut.ExecuteNonQuery();
                }
            }
            return RedirectToAction("Index");
        }

        public IActionResult Analiz()
        {
            if (HttpContext.Session.GetString("GirisDurumu") != "Basarili") return RedirectToAction("Giris", "Login");
            List<string> tavsiyeler = new List<string>();
            List<Hisse> hisseler = new List<Hisse>();
            using (SqlConnection baglanti = new SqlConnection(baglantiAdresi)) { baglanti.Open(); SqlCommand komut = new SqlCommand("SELECT * FROM Hisseler", baglanti); SqlDataReader okuyucu = komut.ExecuteReader(); while (okuyucu.Read()) { Hisse h = new Hisse(); h.Sembol = okuyucu["Sembol"].ToString(); h.Fiyat = Convert.ToDouble(okuyucu["Fiyat"]); h.Maliyet = okuyucu["Maliyet"] != DBNull.Value ? Convert.ToDouble(okuyucu["Maliyet"]) : h.Fiyat; h.Adet = Convert.ToInt32(okuyucu["Adet"]); hisseler.Add(h); } }
            if (hisseler.Count < 3) tavsiyeler.Add("⚠️ **Risk Uyarısı:** Portföyünde çok az çeşit var. Farklı sektörlerden en az 3-4 hisse daha eklemelisin.");
            foreach (var h in hisseler) { if (h.KarZararYuzdesi > 40) tavsiyeler.Add($"🚀 **Kâr Fırsatı ({h.Sembol}):** Tebrikler! %{h.KarZararYuzdesi:N0} kâra ulaştın. Kârı realize etmeyi düşünebilirsin."); else if (h.KarZararYuzdesi < -10) tavsiyeler.Add($"📉 **Zarar Kes ({h.Sembol}):** Zarar %{Math.Abs(h.KarZararYuzdesi):N0} seviyesine ulaştı. Stop-loss koymayı değerlendir."); }
            if (hisseler.Count == 0) tavsiyeler.Add("ℹ️ Portföyün bomboş. Analiz yapabilmem için önce hisse eklemelisin."); else if (tavsiyeler.Count == 0) tavsiyeler.Add("✅ **Durum Stabil:** Portföyünde şu an acil bir risk görünmüyor.");
            ViewBag.Tavsiyeler = tavsiyeler;
            return View();
        }

        private double CanliFiyatBul(string sembol)
        {
            try
            {
                HtmlWeb web = new HtmlWeb(); web.UserAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) Chrome/120.0.0.0 Safari/537.36";
                HtmlDocument doc = web.Load($"https://borsa.doviz.com/hisseler/{sembol.ToLower()}");
                var kutular = doc.DocumentNode.SelectNodes("//div[contains(@class, 'text-4xl')]");
                if (kutular != null) { foreach (var kutu in kutular) { string temiz = kutu.InnerText.Trim().Replace(".", "").Replace(",", "."); if (double.TryParse(temiz, NumberStyles.Any, CultureInfo.InvariantCulture, out double fiyat) && fiyat < 20000) return fiyat; } }
            }
            catch { return 0; }
            return 0;
        }
    }
}