// Hàm đọc tiếng Việt: ưu tiên âm thanh MP3 từ gTTS, dự phòng Web Speech API của trình duyệt
window.VndAudio = {
    currentAudio: null,
    playBase64OrSpeak(base64Mp3, text) {
        if (this.currentAudio) {
            try { this.currentAudio.pause(); } catch (_) {}
        }
        if (base64Mp3) {
            const src = base64Mp3.startsWith("data:") ? base64Mp3 : ("data:audio/mpeg;base64," + base64Mp3);
            this.currentAudio = new Audio(src);
            this.currentAudio.play().catch(() => this.speakFallback(text));
            return;
        }
        if (text) {
            // Gọi endpoint proxy /Home/Speak để lấy giọng gTTS tiếng Việt mượt nhất
            const url = "/Home/Speak?text=" + encodeURIComponent(text);
            this.currentAudio = new Audio(url);
            this.currentAudio.play().catch(() => this.speakFallback(text));
        }
    },
    speakFallback(text) {
        if (!text || !("speechSynthesis" in window)) return;
        try {
            window.speechSynthesis.cancel();
            const u = new SpeechSynthesisUtterance(text);
            u.lang = "vi-VN";
            u.rate = 1.0;
            window.speechSynthesis.speak(u);
        } catch (_) {}
    }
};

// Tự động cập nhật đèn trạng thái dịch vụ AI trên thanh điều hướng (tự kiểm tra lại khi AI đang khởi động)
document.addEventListener("DOMContentLoaded", () => {
    const badge = document.getElementById("navAiStatus");
    if (!badge) return;
    let tries = 0;
    function pollStatus() {
        fetch("/Home/AiStatus")
            .then(r => r.json())
            .then(h => {
                if (h.online && h.model_loaded) {
                    badge.innerHTML = '<span class="ai-dot online"></span>AI Sẵn sàng';
                    badge.title = "Mô hình đã nạp: " + (h.model_path || "MobileNetV2");
                    return;
                } else if (h.online) {
                    badge.innerHTML = '<span class="ai-dot warn"></span>Chưa có file .keras';
                    badge.title = h.message || "Chưa tìm thấy file mô hình";
                } else {
                    badge.innerHTML = tries < 18
                        ? '<span class="ai-dot warn"></span>Đang khởi động AI...'
                        : '<span class="ai-dot offline"></span>AI Ngoại tuyến';
                    badge.title = h.message || "AIService chưa chạy";
                }
                if (++tries <= 24) setTimeout(pollStatus, 2500);
            })
            .catch(() => {
                badge.innerHTML = '<span class="ai-dot offline"></span>AI Ngoại tuyến';
                if (++tries <= 24) setTimeout(pollStatus, 2500);
            });
    }
    pollStatus();
});
