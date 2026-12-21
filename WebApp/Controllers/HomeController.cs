using System.Diagnostics;
using CurrencyRecognitionWeb.Models;
using CurrencyRecognitionWeb.Services;
using Microsoft.AspNetCore.Mvc;

namespace CurrencyRecognitionWeb.Controllers
{
    public class HomeController : Controller
    {
        private readonly AiServiceClient _ai;
        private readonly IWebHostEnvironment _env;

        public HomeController(AiServiceClient ai, IWebHostEnvironment env)
        {
            _ai = ai;
            _env = env;
        }

        // Trang chủ (Landing page)
        public async Task<IActionResult> Index()
        {
            ViewBag.Health = await _ai.GetHealthAsync();
            ViewBag.HasApk = System.IO.File.Exists(Path.Combine(_env.WebRootPath, "downloads", "NhanDienTienAI.apk"));
            return View();
        }

        // Trang giới thiệu & so sánh mô hình AI
        public async Task<IActionResult> Model()
        {
            ViewBag.Health = await _ai.GetHealthAsync();
            return View();
        }

        // API kiểm tra trạng thái dịch vụ AI
        [HttpGet]
        public async Task<IActionResult> AiStatus() => Json(await _ai.GetHealthAsync());

        // Phát lại giọng đọc tiếng Việt (gTTS)
        [HttpGet]
        public async Task<IActionResult> Speak(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return BadRequest();
            var mp3 = await _ai.TextToSpeechAsync(text.Length > 300 ? text[..300] : text);
            return mp3 == null ? StatusCode(502) : File(mp3, "audio/mpeg");
        }

        [ResponseCache(Duration = 0, Location = ResponseCacheLocation.None, NoStore = true)]
        public IActionResult Error()
        {
            return View(new ErrorViewModel { RequestId = Activity.Current?.Id ?? HttpContext.TraceIdentifier });
        }
    }
}
