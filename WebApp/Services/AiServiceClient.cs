using System.Net.Http.Headers;
using System.Net.Http.Json;
using CurrencyRecognitionWeb.Models;

namespace CurrencyRecognitionWeb.Services
{
    /// <summary>
    /// Typed HttpClient giao tiếp với dịch vụ AI Python (FastAPI) qua REST/JSON.
    /// </summary>
    public class AiServiceClient
    {
        private readonly HttpClient _http;
        private readonly ILogger<AiServiceClient> _logger;

        public AiServiceClient(HttpClient http, ILogger<AiServiceClient> logger)
        {
            _http = http;
            _logger = logger;
        }

        public async Task<AiHealth> GetHealthAsync()
        {
            try
            {
                using var cts = new CancellationTokenSource(TimeSpan.FromSeconds(8));
                var h = await _http.GetFromJsonAsync<AiHealth>("health", cts.Token) ?? new AiHealth();
                h.Online = true;
                return h;
            }
            catch (Exception ex)
            {
                _logger.LogWarning("AI Service không phản hồi: {msg}", ex.Message);
                return new AiHealth { Online = false, Status = "offline", Message = "Không kết nối được dịch vụ AI (http://127.0.0.1:8001). Hãy chạy AIService trước." };
            }
        }

        /// <summary>Gửi ảnh sang /predict (tự động thử lại 1 lần nếu dịch vụ AI trên Render đang thức dậy từ trạng thái ngủ và trả 502/503/504).</summary>
        public async Task<AiPredictResult> PredictAsync(byte[] image, string fileName, bool gradcam, bool audio, bool roi = false)
        {
            HttpResponseMessage? resp = null;
            for (var attempt = 1; attempt <= 2; attempt++)
            {
                using var form = new MultipartFormDataContent();
                var img = new ByteArrayContent(image);
                img.Headers.ContentType = new MediaTypeHeaderValue("image/jpeg");
                form.Add(img, "file", string.IsNullOrWhiteSpace(fileName) ? "frame.jpg" : fileName);
                form.Add(new StringContent(gradcam ? "true" : "false"), "gradcam");
                form.Add(new StringContent(audio ? "true" : "false"), "audio");
                form.Add(new StringContent(roi ? "true" : "false"), "roi");

                try
                {
                    resp = await _http.PostAsync("predict", form);
                }
                catch (Exception ex) when (attempt == 1)
                {
                    _logger.LogWarning("Predict lần 1 lỗi kết nối ({msg}), thử lại sau 1.5s...", ex.Message);
                    await Task.Delay(1500);
                    continue;
                }
                catch (Exception ex)
                {
                    throw new AiServiceException("Không kết nối được dịch vụ AI. Vui lòng thử lại sau vài giây. (" + ex.Message + ")");
                }

                if ((int)resp.StatusCode is 502 or 503 or 504 && attempt == 1)
                {
                    resp.Dispose();
                    await Task.Delay(1800);
                    continue;
                }
                break;
            }

            using (resp!)
            {
                if (!resp!.IsSuccessStatusCode)
                {
                    var detail = await ReadDetailAsync(resp);
                    throw new AiServiceException(detail);
                }
                return await resp.Content.ReadFromJsonAsync<AiPredictResult>()
                       ?? throw new AiServiceException("Dịch vụ AI trả về dữ liệu rỗng.");
            }
        }

        public async Task<byte[]?> TextToSpeechAsync(string text)
        {
            try
            {
                using var form = new MultipartFormDataContent { { new StringContent(text), "text" } };
                var resp = await _http.PostAsync("tts", form);
                return resp.IsSuccessStatusCode ? await resp.Content.ReadAsByteArrayAsync() : null;
            }
            catch { return null; }
        }

        private static async Task<string> ReadDetailAsync(HttpResponseMessage resp)
        {
            try
            {
                var obj = await resp.Content.ReadFromJsonAsync<Dictionary<string, object>>();
                if (obj != null && obj.TryGetValue("detail", out var d) && d != null) return d.ToString()!;
            }
            catch { /* ignore */ }
            return $"Dịch vụ AI báo lỗi HTTP {(int)resp.StatusCode}.";
        }
    }

    public class AiServiceException : Exception
    {
        public AiServiceException(string message) : base(message) { }
    }
}

