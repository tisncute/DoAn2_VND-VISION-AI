CÁC TỆP MÔ HÌNH AI TRONG THƯ MỤC NÀY (`D:\DoAn2_NhanDienTien\models\`)
=======================================================================
1. best_mobilenetv2_currency.keras (26,95 MB)
   - Mô hình MobileNetV2 Transfer Learning đã huấn luyện trên Google Colab (92,79% Test độc lập).
   - Dùng cho AIService (FastAPI cổng 8001) phục vụ Web & iPhone PWA (kèm Multi-View TTA
     đạt 94,95% trên 317 ảnh thực tế và bản đồ nhiệt Grad-CAM tầng out_relu).

2. money_prototypes.npz
   - Bộ vector đặc trưng chuẩn 2 tầng: gap_prototypes (10 x 1280) và dense_prototypes (10 x 256).
   - Dùng cho Bộ lọc OOD 2 tầng (Dual-Layer OOD Detection) kết hợp hiệu chỉnh phân bố xác suất,
     chặn 100% vật thể lạ (màn hình laptop, túi nilon, bàn phím, ly nước, khuôn mặt...) và
     0 trường hợp chặn nhầm tiền thật.

3. currency_mobilenetv2.tflite (2,83 MB)
   - Bản lượng tử hóa Dynamic-Range từ file .keras (nhỏ hơn 9,5 lần, khớp 60/60 = 100%).
   - Được nhúng trực tiếp vào MobileApp/app/src/main/assets/ để chạy AI Offline trên Android.
