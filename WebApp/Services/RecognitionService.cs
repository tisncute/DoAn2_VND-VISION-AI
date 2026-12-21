using CurrencyRecognitionWeb.Models;

namespace CurrencyRecognitionWeb.Services
{
    /// <summary>Nghiệp vụ nhận diện ảnh tiền tệ: kiểm tra file hợp lệ và gọi dịch vụ AI FastAPI (không lưu DB).</summary>
    public class RecognitionService
    {
        public static readonly string[] AllowedExtensions = { ".jpg", ".jpeg", ".png", ".bmp", ".webp" };
        public const long MaxFileBytes = 10 * 1024 * 1024;

        private readonly AiServiceClient _ai;

        public RecognitionService(AiServiceClient ai)
        {
            _ai = ai;
        }

        public static string? ValidateFile(IFormFile? file)
        {
            if (file == null || file.Length == 0) return "Vui lòng chọn một ảnh tờ tiền.";
            if (file.Length > MaxFileBytes) return "Ảnh vượt quá dung lượng cho phép (10MB).";
            var ext = Path.GetExtension(file.FileName).ToLowerInvariant();
            if (!AllowedExtensions.Contains(ext)) return "Định dạng không hỗ trợ. Chỉ nhận JPG, PNG, BMP, WEBP.";
            return null;
        }

        public Task<AiPredictResult> RecognizeAsync(byte[] image, string fileName, bool gradcam, bool audio, bool roi = false)
            => _ai.PredictAsync(image, fileName, gradcam, audio, roi);

        public static string StatusText(string status) => status switch
        {
            "ok" => "Nhận diện thành công",
            "khong_chac" => "Không chắc chắn",
            "khong_tien" => "Không phải tiền",
            _ => status
        };

        public static string StatusBadge(string status) => status switch
        {
            "ok" => "success",
            "khong_chac" => "warning",
            "khong_tien" => "secondary",
            _ => "dark"
        };
    }
}
