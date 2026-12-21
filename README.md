# Xây dựng hệ thống AI nhận diện mệnh giá tiền Việt Nam hỗ trợ người khiếm thị

> **Đồ án Cơ sở 02** — Tên hệ thống: **VNĐ Vision AI** • Sinh viên thực hiện: **Lê Dương Huỳnh Tín** — MSSV: `222908` — Lớp: `DH23TIN09`  
> **Trường:** Đại học Nam Cần Thơ — Khoa Công nghệ Thông tin  
> **Tên miền cục bộ:** `https://vnd-vision.ai` • **Web Demo trực tuyến:** [https://vnd-vision-ai.onrender.com](https://vnd-vision-ai.onrender.com) • **Giao diện:** Minimalism & Swiss Style — High-Contrast Accessible (`ui-ux-pro-max`)  
> **Công nghệ:** ASP.NET Core 8 MVC (C#) • FastAPI + TensorFlow MobileNetV2 + Multi-View TTA + Dual-Layer OOD Detection (Python 3.12) • iOS Safari PWA (Web Audio API + Cloudflare HTTPS) • Android Native Offline (Kotlin, Jetpack Compose, CameraX, TensorFlow Lite)

---

## 1. Kiến trúc hệ thống (3 trải nghiệm thiết bị)

### A. Ứng dụng Web trên Máy tính (`WebApp` + `AIService`)
- **Thiết kế giao diện `VNĐ Vision AI` (`design-system/vnd-vision-ai/MASTER.md`)**: Phong cách **Minimalism & Swiss Style** sáng, tương phản cao đạt chuẩn trợ năng WCAG AA cho người thị lực yếu (`#1E40AF` Royal Blue, `#15803D` Service Green, nền `#F7F9FC` / `#FFFFFF`, bộ phông `Lexend` + `Source Sans 3` + `JetBrains Mono`, vùng chạm ≥ 44–48px, hỗ trợ bàn phím & `prefers-reduced-motion`).
- **Trang chủ (`/`)**: Bảng trạng thái AI Engine theo thời gian thực, lối tắt mở nhanh **Nhận diện ảnh**, **Webcam Realtime**, **App iPhone PWA** và tải trực tiếp **`NhanDienTienAI.apk`**.
- **Nhận diện ảnh (`/Recognize`)**: Upload ảnh tờ tiền VNĐ (JPG/PNG/BMP/WEBP ≤ 10MB) → chạy Multi-View TTA + lọc OOD 2 tầng, hiển thị Top 5 xác suất đã hiệu chỉnh, bản đồ nhiệt **Grad-CAM** (`out_relu`) và tự động đọc giọng tiếng Việt (**gTTS** + Web Speech API).
- **Webcam Realtime (`/Recognize/Webcam`)**: Quét tự động mỗi 1,2 giây, cắt vùng khung canh, lọc OOD 2 tầng + ổn định 2 khung liên tiếp, hiển thị Grad-CAM trực tiếp và cảnh báo nếu trình duyệt chặn Camera trên HTTP tên miền riêng.
- **Mô hình AI (`/Home/Model`)**: Bảng so sánh Custom CNN (`84,97%`) vs MobileNetV2 + Multi-View TTA + OOD 2 tầng (`94,95%` trên 317 ảnh thật / `92,79%` Test gốc) vs MobileNetV2 TFLite (`2,83 MB`, khớp `60/60 = 100%`) kèm toàn bộ biểu đồ huấn luyện, Confusion Matrix và Edge Cases.
- **Nâng cấp lõi AI (`AIService/currency_model.py`)**:
  - **Multi-View Weighted TTA (Đa góc nhìn có trọng số)**: Kết hợp ảnh toàn khung + vùng cắt trung tâm 72% & 60% + xoay 180° + tự động thêm góc xoay 90° khi ảnh đặt dọc → loại bỏ nhiễu nền (như bàn phím LED xanh / sổ xanh khiến tờ 500.000₫ bị nhầm sang 20.000₫), nâng độ chính xác trên **317 ảnh tiền thật** từ **`92,2%` → `94,95%`** (`301/317`, ~170 ms/ảnh) với **`0` lỗi chặn nhầm tiền thật**.
  - **Bộ lọc vật thể lạ 2 tầng (Dual-Layer OOD Detection) + Hiệu chỉnh phân bố xác suất**:
    - Dùng `models/money_prototypes.npz` (`gap_layer` 1280-D + `dense_2` 256-D) với 4 điều kiện: `gap_sim >= 0.81`, `dense_sim >= 0.60`, `dense_sim >= dense_not_money + 0.06` và `Softmax >= 72%`.
    - Khi chặn vật thể lạ, hệ thống tự động hiệu chỉnh thanh xác suất để `Không phải tiền` đứng #1 (thay vì hiển thị Softmax ảo của tờ tiền).
    - Kiểm chứng thực tế: chặn **5/5 vật thể lạ** (màn hình laptop, túi nilon, bàn phím + chuột + sổ xanh, ly nước/mặt bàn, khuôn mặt người qua Webcam).

### B. Ứng dụng cho iPhone — iOS PWA toàn màn hình (`/Recognize/Mobile`)
- Cài trực tiếp lên màn hình chính iPhone từ **Safari → Chia sẻ → Thêm vào Màn hình chính** (`manifest.json`, `sw.js`, `apple-touch-icon.png`).
- **Tối ưu đặc thù cho iOS Safari & Laptop**:
  - Sử dụng **Web Audio API (`AudioContext`)** thay cho thẻ `<audio>` để phát giọng đọc tiếng Việt mượt mà **không làm đứng/tạm dừng luồng Camera `<video>` trên iPhone**.
  - Cắt đúng vùng khung nét đứt màu xanh (`captureGuideBlob()`) để giảm nhiễu nền.
  - Hỗ trợ **xem trước ảnh đã chọn (`#photoPreview`)** khi bấm **Chọn ảnh** (không còn màn hình đen), tự ẩn khung nét đứt khi xem ảnh tĩnh và tự nhắc chuyển sang `localhost:5050` hoặc HTTPS khi cần bật Camera.
  - Bộ lọc ổn định **2 khung liên tiếp** cho cả hiển thị lẫn giọng nói + `AbortController` timeout 7 giây + tự phục hồi camera khi khóa/mở màn hình.

### C. Ứng dụng Điện thoại Android chạy AI Offline (`MobileApp` → `NhanDienTienAI.apk`)
- Chạy **Offline 100%** (không cần Internet/server) với `currency_mobilenetv2.tflite` (`2,83 MB`, nhỏ hơn `9,5` lần so với file `.keras` `26,95 MB`, độ khớp `60/60 = 100%`).
- Giao diện tối giản tương phản cao, chữ siêu lớn `36sp`, chạm toàn màn hình để quét, đọc tiếng Việt offline (`Android TextToSpeech`), **rung xúc giác theo bảng mã 9 mệnh giá** (`1k–5k`: 1–3 nhịp ngắn; `10k–50k`: 1 dài + 0–2 ngắn; `100k–500k`: 2–3 nhịp dài), chọn ảnh từ thư viện, bật/tắt đèn Flash và hộp thoại **Mã rung** thử trực tiếp.

---

## 2. Hướng dẫn chạy trên Visual Studio Code & Tên miền `http://vnd-vision.ai`

### A. Thiết lập tên miền bảo mật HTTPS `https://vnd-vision.ai` (Chạy 1 lần duy nhất)
Chạy lệnh sau trong Terminal (sẽ hiện hộp thoại UAC chọn **Yes**):
```powershell
.\setup_domain.ps1
```
Script tự động ánh xạ `vnd-vision.ai` vào file `hosts`, tạo & tin cậy chứng chỉ SSL nội bộ (`WebApp/certs/vnd-vision-ai.pfx`) và chuyển tiếp cổng `80 -> 5050`, `443 -> 5051` để bạn mở trực tiếp **`https://vnd-vision.ai`** (có HTTPS bảo mật, **bật được Webcam trực tiếp** và mất chữ "Không bảo mật").

### B. Khởi chạy trên Visual Studio Code
1. Kiểm tra thư mục `models/` đã có đủ các tệp:
   - `server_mobilenetv2_full.tflite` (`9,71 MB` — Float32 4-đầu-ra LiteRT siêu nhẹ cho Server & Cloud Render)
   - `best_mobilenetv2_currency.keras` (`26,95 MB` — mô hình Keras gốc)
   - `money_prototypes.npz` (tâm cụm đa tỷ lệ 2 tầng lọc OOD + trọng số Grad-CAM giải tích)
   - `currency_mobilenetv2.tflite` (`2,83 MB` cho Android Offline)
2. Mở **Visual Studio Code** → **File → Open Folder...** → chọn `D:\DoAn2_NhanDienTien`.
3. Nhấn **F5** (WebApp tích hợp `AiServiceLauncher` tự động bật AIService ngầm ở cổng `8001` và tự mở **`https://vnd-vision.ai`**).
4. Đợi 5–8 giây đèn góc trên chuyển xanh **`AI Sẵn sàng`**.

### C. Deploy Online lên tên miền HTTPS cố định miễn phí (Render.com)
Dự án đã có sẵn file **`render.yaml`**:
1. Đẩy thư mục `D:\DoAn2_NhanDienTien` lên GitHub.
2. Đăng nhập [render.com](https://render.com) → **New + → Blueprint** → chọn Repo GitHub → Render tự triển khai 2 service (`vnd-vision-ai` + `vnd-vision-engine`) với tên miền HTTPS cố định dạng **`https://vnd-vision-ai.onrender.com`**.

---

## 3. Hướng dẫn mở & cài App trên iPhone (Link HTTPS cho Camera sau)

Mở Terminal trong VS Code tại `D:\DoAn2_NhanDienTien` và chạy:
```powershell
.\start_iphone_https.ps1
```
1. Terminal sẽ tự khởi động WebApp + AIService (nếu chưa bật) và cấp ngay link **`https://....trycloudflare.com`**.
2. Mở link `https://....trycloudflare.com/Recognize/Mobile` bằng **Safari trên iPhone**.
3. Bấm **Chia sẻ (↑) → Thêm vào Màn hình chính** để cài thành icon App **VNĐ Vision AI** ngoài màn hình iPhone.

---

## 4. Hướng dẫn cài App Android Offline (`NhanDienTienAI.apk`)

1. Chép tệp `D:\DoAn2_NhanDienTien\NhanDienTienAI.apk` vào điện thoại Android (Android 8.0 / API 26+) hoặc bấm nút **APK Android** trên Trang chủ Web.
2. Cài đặt file `.apk`, mở **Nhận Diện Tiền AI**, cấp quyền **Camera** và sử dụng ngoại tuyến hoàn toàn.

### Build lại APK khi chỉnh sửa mã nguồn Kotlin
```powershell
cd D:\DoAn2_NhanDienTien\MobileApp
$env:JAVA_HOME = "C:\Program Files\Eclipse Adoptium\jdk-21.0.13.10002-hotspot"
$env:ANDROID_HOME = "C:\Users\NiTro\AppData\Local\Android\Sdk"
.\gradlew.bat assembleDebug
```
