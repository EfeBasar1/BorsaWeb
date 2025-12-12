using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Http; // Session için gerekli

namespace BorsaWeb.Controllers
{
    public class LoginController : Controller
    {
        // 1. Giriş Sayfasını Göster
        [HttpGet]
        public IActionResult Giris()
        {
            return View();
        }

        // 2. Şifreyi Kontrol Et
        [HttpPost]
        public IActionResult GirisYap(string kadi, string sifre)
        {
            // Basitlik olsun diye şifreyi elle yazıyoruz
            // İstersen burayı veritabanından da kontrol ettirebiliriz ileride
            if (kadi == "admin" && sifre == "1234")
            {
                // Şifre doğruysa "GirisYapildi" diye bir mühür basıyoruz
                HttpContext.Session.SetString("GirisDurumu", "Basarili");

                // Ana sayfaya (Portföye) gönder
                return RedirectToAction("Index", "Hisse");
            }
            else
            {
                // Hatalıysa uyarı ver
                ViewBag.Hata = "Hatalı Kullanıcı Adı veya Şifre!";
                return View("Giris");
            }
        }

        // 3. Çıkış Yap
        public IActionResult Cikis()
        {
            HttpContext.Session.Clear(); // Mührü sil
            return RedirectToAction("Giris");
        }
    }
}