# Xây dựng hệ thống AI nhận diện mệnh giá tiền Việt Nam hỗ trợ người khiếm thị

- **Học phần:** Đồ án cơ sở 02 — Khoa Công nghệ thông tin, Trường Đại học Nam Cần Thơ
- **Sinh viên thực hiện:** Lê Dương Huỳnh Tín — MSSV: `222908` — Lớp: `DH23TIN09`
- **Cán bộ hướng dẫn:** Trần Văn Thiện
- **Web trực tuyến:** https://vnd-vision-ai.onrender.com
- **Tên miền cục bộ:** `https://vnd-vision.ai`

## 1. Thành phần hệ thống

- **WebApp (`ASP.NET Core 8 MVC`)**: Giao diện Web tương phản cao gồm Trang chủ, Nhận diện ảnh tĩnh kèm bản đồ nhiệt Grad-CAM, Nhận diện thời gian thực qua Webcam và Đánh giá mô hình.
- **AIService (`FastAPI + Python 3.12`)**: Suy luận mệnh giá tiền Việt Nam bằng MobileNetV2 (`server_mobilenetv2_full.tflite` / `best_mobilenetv2_currency.keras`), kết hợp đa góc nhìn nhận biết vùng cắt, bộ lọc vật thể lạ 2 tầng (`money_prototypes.npz`) và đọc tiếng Việt tự động.
- **Ứng dụng iPhone PWA (`/Recognize/Mobile`)**: Cài đặt toàn màn hình từ trình duyệt Safari, cắt vùng khung ngắm và phát giọng đọc tiếng Việt qua Web Audio API.
- **Ứng dụng Android ngoại tuyến (`MobileApp` / `NhanDienTienAI.apk`)**: Viết bằng Kotlin, Jetpack Compose, CameraX và LiteRT (`currency_mobilenetv2.tflite` — 2,83 MB), chạy không cần mạng, tích hợp giọng đọc tiếng Việt và 9 mẫu rung xúc giác theo mệnh giá.

## 2. Cài đặt và chạy trên máy cục bộ

### Thiết lập HTTPS cho tên miền nội bộ (chạy 1 lần)
```powershell
.\setup_domain.bat
```

### Khởi chạy trong Visual Studio Code
1. Mở thư mục `D:\DoAn2_NhanDienTien` bằng Visual Studio Code.
2. Nhấn **F5** để khởi chạy đồng thời `WebApp` và `AIService` (cổng `8001`), trình duyệt tự mở tại `https://vnd-vision.ai`.

## 3. Sử dụng trên điện thoại

- **iPhone (Safari):** Mở `https://vnd-vision-ai.onrender.com/Recognize/Mobile` (hoặc chạy `.\start_iphone_https.ps1` khi dùng mạng nội bộ), chọn **Chia sẻ → Thêm vào Màn hình chính**.
- **Android (Offline):** Tải và cài tệp `NhanDienTienAI.apk`, cấp quyền Camera để sử dụng ngoại tuyến.
