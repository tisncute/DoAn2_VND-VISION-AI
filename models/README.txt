CÁC TỆP MÔ HÌNH AI TRONG THƯ MỤC NÀY (`D:\DoAn2_NhanDienTien\models\`)
=======================================================================
1. server_mobilenetv2_full.tflite (9,71 MB)
   - Bản xuất Float32 4-đầu-ra [out_relu, gap_layer, dense_2, predictions] khớp 100% với file .keras.
   - Dùng cho AIService (LiteRT / TFLite trên máy cục bộ và Render.com Cloud) giúp chạy cực nhanh (~36 ms CPU)
     và chỉ tốn ~85 MB RAM (không tràn giới hạn 512 MB RAM của Render Free Tier), hỗ trợ đầy đủ Grad-CAM giải tích.

2. best_mobilenetv2_currency.keras (26,95 MB)
   - Mô hình gốc MobileNetV2 Transfer Learning đã huấn luyện trên Google Colab (92,79% Test độc lập;
     96,53% trên 317 ảnh tiền thật khi kết hợp ROI-Aware TTA + Prototype Fusion).

3. money_prototypes.npz
   - Bộ vector đặc trưng chuẩn đa tỷ lệ 2 tầng: gap_prototypes (10 x 1280), dense_prototypes (10 x 256),
     vector khử lệch logit_bias và trọng số Grad-CAM giải tích (gradcam_bn_scale, gradcam_w1, gradcam_w2).
   - Dùng cho Bộ lọc OOD 2 tầng (Dual-Layer OOD Detection) chặn 100% vật thể lạ và 0 lỗi chặn nhầm tiền thật.

4. currency_mobilenetv2.tflite (2,83 MB)
   - Bản lượng tử hóa Dynamic-Range từ file .keras (nhỏ hơn 9,5 lần, khớp 60/60 = 100%).
   - Được nhúng trực tiếp vào MobileApp/app/src/main/assets/ để chạy AI Offline trên Android.
