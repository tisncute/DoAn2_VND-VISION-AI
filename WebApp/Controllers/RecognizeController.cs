using CurrencyRecognitionWeb.Models;
using CurrencyRecognitionWeb.Services;
using Microsoft.AspNetCore.Mvc;

namespace CurrencyRecognitionWeb.Controllers
{
    /// <summary>Nhận diện mệnh giá: Upload ảnh và Webcam thời gian thực (không lưu DB).</summary>
    public class RecognizeController : Controller
    {
        private readonly RecognitionService _service;
        private readonly AiServiceClient _ai;

        public RecognizeController(RecognitionService service, AiServiceClient ai)
        {
            _service = service;
            _ai = ai;
        }

        [HttpGet]
        public async Task<IActionResult> Index()
            => View(new RecognizeViewModel { Health = await _ai.GetHealthAsync() });

        [HttpPost]
        [ValidateAntiForgeryToken]
        [RequestSizeLimit(12 * 1024 * 1024)]
        public async Task<IActionResult> Index(IFormFile? imageFile)
        {
            var vm = new RecognizeViewModel();
            var error = RecognitionService.ValidateFile(imageFile);
            if (error != null)
            {
                vm.Error = error;
                vm.Health = await _ai.GetHealthAsync();
                return View(vm);
            }

            try
            {
                using var ms = new MemoryStream();
                await imageFile!.CopyToAsync(ms);
                var bytes = ms.ToArray();
                var mime = string.IsNullOrWhiteSpace(imageFile.ContentType) ? "image/jpeg" : imageFile.ContentType;
                vm.OriginalImageDataUrl = $"data:{mime};base64,{Convert.ToBase64String(bytes)}";
                vm.Result = await _service.RecognizeAsync(bytes, imageFile.FileName, gradcam: true, audio: true);
            }
            catch (AiServiceException ex)
            {
                vm.Error = ex.Message;
            }
            vm.Health = await _ai.GetHealthAsync();
            return View(vm);
        }

        [HttpGet]
        public async Task<IActionResult> Webcam()
        {
            ViewBag.Health = await _ai.GetHealthAsync();
            return View();
        }

        // Giao diện toàn màn hình riêng cho iPhone / điện thoại (PWA)
        [HttpGet]
        public async Task<IActionResult> Mobile()
        {
            ViewBag.Health = await _ai.GetHealthAsync();
            return View();
        }

        [HttpPost]
        [ValidateAntiForgeryToken]
        [RequestSizeLimit(5 * 1024 * 1024)]
        public async Task<IActionResult> Frame(IFormFile? frame, bool gradcam = false, bool audio = false, bool roi = true)
        {
            if (frame == null || frame.Length == 0) return BadRequest(new { error = "Không nhận được khung hình." });
            try
            {
                using var ms = new MemoryStream();
                await frame.CopyToAsync(ms);
                var r = await _service.RecognizeAsync(ms.ToArray(), frame.FileName ?? "webcam.jpg", gradcam, audio, roi);
                return Json(new
                {
                    r.PredictedClass, r.Label, r.Value, r.Confidence, r.Status, r.Sentence, r.InferenceMs,
                    gradcam = string.IsNullOrEmpty(r.GradcamJpgBase64) ? null : "data:image/jpeg;base64," + r.GradcamJpgBase64,
                    audio = string.IsNullOrEmpty(r.AudioMp3Base64) ? null : "data:audio/mpeg;base64," + r.AudioMp3Base64,
                    top = r.Probabilities.Take(3)
                });
            }
            catch (AiServiceException ex)
            {
                return StatusCode(503, new { error = ex.Message });
            }
        }
    }
}
