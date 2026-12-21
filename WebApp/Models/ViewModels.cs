using System.Text.Json.Serialization;

namespace CurrencyRecognitionWeb.Models
{
    /// <summary>Kết quả JSON trả về từ dịch vụ AI Python (FastAPI /predict).</summary>
    public class AiPredictResult
    {
        [JsonPropertyName("predicted_class")] public string PredictedClass { get; set; } = "";
        [JsonPropertyName("label")] public string Label { get; set; } = "";
        [JsonPropertyName("value")] public int Value { get; set; }
        [JsonPropertyName("confidence")] public double Confidence { get; set; }
        [JsonPropertyName("status")] public string Status { get; set; } = "";
        [JsonPropertyName("sentence")] public string Sentence { get; set; } = "";
        [JsonPropertyName("inference_ms")] public double InferenceMs { get; set; }
        [JsonPropertyName("probabilities")] public List<AiProbability> Probabilities { get; set; } = new();
        [JsonPropertyName("gradcam_jpg_base64")] public string GradcamJpgBase64 { get; set; } = "";
        [JsonPropertyName("audio_mp3_base64")] public string AudioMp3Base64 { get; set; } = "";
    }

    public class AiProbability
    {
        [JsonPropertyName("class")] public string Class { get; set; } = "";
        [JsonPropertyName("label")] public string Label { get; set; } = "";
        [JsonPropertyName("prob")] public double Prob { get; set; }
    }

    public class AiHealth
    {
        [JsonPropertyName("status")] public string Status { get; set; } = "offline";
        [JsonPropertyName("model_loaded")] public bool ModelLoaded { get; set; }
        [JsonPropertyName("model_path")] public string? ModelPath { get; set; }
        [JsonPropertyName("gradcam_layer")] public string? GradcamLayer { get; set; }
        [JsonPropertyName("message")] public string? Message { get; set; }
        [JsonPropertyName("conf_threshold")] public double ConfThreshold { get; set; }
        public bool Online { get; set; }
    }

    /// <summary>ViewModel trang Nhận diện ảnh (không lưu DB).</summary>
    public class RecognizeViewModel
    {
        public AiPredictResult? Result { get; set; }
        public string? OriginalImageDataUrl { get; set; }
        public string? Error { get; set; }
        public AiHealth Health { get; set; } = new();
    }
}
