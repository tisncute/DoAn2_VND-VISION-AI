# -*- coding: utf-8 -*-
"""
Vẽ 4 sơ đồ UML tiếng Việt chuẩn Quyết định 309/QĐ-ĐHNCT (ĐH Nam Cần Thơ):
- Sử dụng phông chữ Times New Roman tiếng Việt, chữ đen trên nền trắng.
- Không đóng khung bao quanh toàn bộ bức hình (đúng mục 1.2.5 QĐ 309: 'không làm khung cho hình').
- Độ phân giải cao để khi chèn inline with text rộng 14,5 - 15,0 cm hiển thị sắc nét khi in A4.
"""
import os
from PIL import Image, ImageDraw, ImageFont

ROOT = r"D:\DoAn2_NhanDienTien"
OUT_DIR = os.path.join(ROOT, "WebApp", "wwwroot", "images", "model")
FONT_REG = r"C:\Windows\Fonts\times.ttf"
FONT_BOLD = r"C:\Windows\Fonts\timesbd.ttf"
FONT_ITALIC = r"C:\Windows\Fonts\timesi.ttf"


def fnt(bold=False, italic=False, size=24):
    path = FONT_BOLD if bold else (FONT_ITALIC if italic else FONT_REG)
    return ImageFont.truetype(path, size)


def draw_centered(draw, box, lines, font, fill=(0, 0, 0), line_gap=6):
    x1, y1, x2, y2 = box
    heights = []
    widths = []
    for ln in lines:
        bb = draw.textbbox((0, 0), ln, font=font)
        widths.append(bb[2] - bb[0])
        heights.append(bb[3] - bb[1])
    total_h = sum(heights) + line_gap * max(0, len(lines) - 1)
    cy = y1 + (y2 - y1 - total_h) / 2
    for ln, w, h in zip(lines, widths, heights):
        cx = x1 + (x2 - x1 - w) / 2
        draw.text((cx, cy), ln, font=font, fill=fill)
        cy += h + line_gap


def draw_arrow(draw, x1, y1, x2, y2, dashed=False, width=3, head=13):
    import math
    if dashed:
        dist = math.hypot(x2 - x1, y2 - y1)
        steps = max(1, int(dist // 16))
        for i in range(0, steps, 2):
            sx = x1 + (x2 - x1) * (i / steps)
            sy = y1 + (y2 - y1) * (i / steps)
            ex = x1 + (x2 - x1) * (min(i + 1, steps) / steps)
            ey = y1 + (y2 - y1) * (min(i + 1, steps) / steps)
            draw.line((sx, sy, ex, ey), fill=(0, 0, 0), width=width)
    else:
        draw.line((x1, y1, x2, y2), fill=(0, 0, 0), width=width)
    ang = math.atan2(y2 - y1, x2 - x1)
    p1 = (x2 - head * math.cos(ang - 0.45), y2 - head * math.sin(ang - 0.45))
    p2 = (x2 - head * math.cos(ang + 0.45), y2 - head * math.sin(ang + 0.45))
    draw.polygon([(x2, y2), p1, p2], fill=(0, 0, 0))


def build_usecase():
    W, H = 1600, 940
    im = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(im)

    # Khối ranh giới hệ thống (ranh giới nội bộ UML, lề ngoài ảnh để trắng hoàn toàn không viền ảnh)
    sys_box = (410, 40, 1540, 900)
    d.rectangle(sys_box, outline=(0, 0, 0), width=3)
    draw_centered(d, (410, 52, 1540, 108),
                  ["HỆ THỐNG AI NHẬN DIỆN MỆNH GIÁ TIỀN VIỆT NAM HỖ TRỢ NGƯỜI KHIẾM THỊ"],
                  fnt(bold=True, size=26))

    # Tác nhân (Actor stick figure)
    ax, ay = 175, 430
    d.ellipse((ax - 34, ay - 110, ax + 34, ay - 42), outline=(0, 0, 0), width=4)
    d.line((ax, ay - 42, ax, ay + 65), fill=(0, 0, 0), width=4)
    d.line((ax - 55, ay - 5, ax + 55, ay - 5), fill=(0, 0, 0), width=4)
    d.line((ax, ay + 65, ax - 45, ay + 135), fill=(0, 0, 0), width=4)
    d.line((ax, ay + 65, ax + 45, ay + 135), fill=(0, 0, 0), width=4)
    draw_centered(d, (25, ay + 148, 325, ay + 225),
                  ["Người khiếm thị /", "Người sử dụng"], fnt(bold=True, size=25))

    ucs = [
        "Nhận diện mệnh giá từ ảnh tải lên và xem bản đồ nhiệt",
        "Nhận diện thời gian thực qua máy quay máy tính",
        "Xem kết quả đánh giá mô hình và tải gói cài đặt Android",
        "Quét tiền bằng máy ảnh sau và cài ứng dụng trên iPhone",
        "Quét tiền ngoại tuyến và chạm màn hình trên Android",
        "Chọn ảnh tờ tiền có sẵn từ thư viện điện thoại",
        "Nghe đọc tiếng Việt, rung theo mệnh giá và bật đèn trợ sáng",
    ]
    y0 = 135
    step = 106
    for idx, text in enumerate(ucs):
        cy = y0 + idx * step + 38
        oval = (520, cy - 38, 1470, cy + 38)
        d.ellipse(oval, outline=(0, 0, 0), width=3, fill=(252, 252, 252))
        draw_centered(d, oval, [text], fnt(size=24))
        draw_arrow(d, ax + 68, ay + 10, 518, cy, width=2, head=11)

    im.save(os.path.join(OUT_DIR, "uml_usecase.png"), format="PNG")


def build_seq_web():
    W, H = 1650, 900
    im = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(im)

    cols = [
        (185, ["Người dùng", "(Web / iPhone)"]),
        (585, ["Ứng dụng Web", "(ASP.NET Core 8)"]),
        (1015, ["Dịch vụ AI", "(FastAPI Python)"]),
        (1435, ["Mô hình MobileNetV2", "và Bộ lọc hai tầng"]),
    ]
    for cx, labels in cols:
        box = (cx - 155, 35, cx + 155, 125)
        d.rectangle(box, outline=(0, 0, 0), width=3, fill=(248, 248, 248))
        draw_centered(d, box, labels, fnt(bold=True, size=23))
        for y in range(125, 855, 18):
            d.line((cx, y, cx, min(y + 10, 855)), fill=(80, 80, 80), width=2)

    msgs = [
        (185, 585, 195, False, "1. Gửi ảnh tải lên hoặc khung hình cắt từ khung ngắm"),
        (585, 1015, 285, False, "2. Chuyển tiếp yêu cầu phân tích ảnh sang giao diện lập trình"),
        (1015, 1435, 375, False, "3. Suy luận đa góc nhìn nhận biết vùng cắt (bộ 4-5 góc nhìn)"),
        (1435, 1015, 470, True, "4. Trả đặc trưng hai tầng (1280 chiều, 256 chiều) và xác suất"),
        (1015, 1015, 570, False, "5. Kiểm tra ngưỡng lọc vật thể lạ, hiệu chỉnh xác suất và tạo giọng đọc"),
        (1015, 585, 680, True, "6. Trả nhãn mệnh giá, độ tin cậy, bản đồ nhiệt và âm thanh"),
        (585, 185, 780, True, "7. Hiển thị kết quả tương phản cao và phát giọng đọc tiếng Việt"),
    ]
    for x1, x2, y, dashed, label in msgs:
        if x1 == x2:
            d.line((x1, y - 15, x1 + 85, y - 15), fill=(0, 0, 0), width=3)
            d.line((x1 + 85, y - 15, x1 + 85, y + 25), fill=(0, 0, 0), width=3)
            draw_arrow(d, x1 + 85, y + 25, x1 + 4, y + 25, width=3)
            d.text((x1 + 100, y - 14), label, font=fnt(size=22), fill=(0, 0, 0))
        else:
            draw_arrow(d, x1, y, x2, y, dashed=dashed, width=3)
            lx = min(x1, x2) + 18
            d.rectangle((lx - 4, y - 36, lx + d.textbbox((0, 0), label, font=fnt(size=22))[2] + 6, y - 6), fill="white")
            d.text((lx, y - 35), label, font=fnt(size=22), fill=(0, 0, 0))

    im.save(os.path.join(OUT_DIR, "uml_seq_web.png"), format="PNG")


def build_seq_android():
    W, H = 1650, 860
    im = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(im)

    cols = [
        (170, ["Người khiếm thị", "(Android)"]),
        (550, ["Màn hình chính", "(Jetpack Compose)"]),
        (940, ["Bộ thu hình ảnh", "(CameraX)"]),
        (1295, ["Bộ phân loại", "(LiteRT 2,83 MB)"]),
        (1545, ["Phản hồi", "(Đọc và Rung)"]),
    ]
    for cx, labels in cols:
        w_half = 140 if cx < 1450 else 95
        box = (cx - w_half, 35, cx + w_half, 125)
        d.rectangle(box, outline=(0, 0, 0), width=3, fill=(248, 248, 248))
        draw_centered(d, box, labels, fnt(bold=True, size=21))
        for y in range(125, 815, 18):
            d.line((cx, y, cx, min(y + 10, 815)), fill=(80, 80, 80), width=2)

    msgs = [
        (170, 550, 200, False, "1. Đưa tờ tiền trước ống kính hoặc chạm màn hình"),
        (550, 940, 295, False, "2. Trích xuất khung hình và xoay đúng chiều cảm biến"),
        (940, 1295, 390, False, "3. Co giãn ảnh 224x224 và chạy suy luận ngoại tuyến 4 luồng"),
        (1295, 550, 490, True, "4. Trả mệnh giá dự đoán, độ tin cậy và thời gian xử lý"),
        (550, 1545, 595, False, "5. Kích hoạt giọng đọc tiếng Việt ngoại tuyến và nhịp rung"),
        (1545, 170, 705, True, "6. Hiển thị cỡ chữ lớn 36sp, phát âm thanh và rung theo mệnh giá"),
    ]
    for x1, x2, y, dashed, label in msgs:
        draw_arrow(d, x1, y, x2, y, dashed=dashed, width=3)
        lx = min(x1, x2) + 16
        tw = d.textbbox((0, 0), label, font=fnt(size=22))[2]
        d.rectangle((lx - 4, y - 36, lx + tw + 6, y - 6), fill="white")
        d.text((lx, y - 35), label, font=fnt(size=22), fill=(0, 0, 0))

    im.save(os.path.join(OUT_DIR, "uml_seq_android.png"), format="PNG")


def draw_uml_class(d, box, title, attrs, methods):
    x1, y1, x2, y2 = box
    d.rectangle(box, outline=(0, 0, 0), width=3, fill="white")
    d.rectangle((x1, y1, x2, y1 + 52), outline=(0, 0, 0), width=3, fill=(244, 244, 244))
    draw_centered(d, (x1, y1, x2, y1 + 52), [title], fnt(bold=True, size=23))
    cy = y1 + 62
    for a in attrs:
        d.text((x1 + 14, cy), a, font=fnt(size=20), fill=(0, 0, 0))
        cy += 30
    cy += 6
    d.line((x1, cy, x2, cy), fill=(0, 0, 0), width=2)
    cy += 10
    for m in methods:
        d.text((x1 + 14, cy), m, font=fnt(size=20), fill=(0, 0, 0))
        cy += 30


def build_class_diagram():
    W, H = 1620, 920
    im = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(im)

    draw_uml_class(d, (40, 40, 520, 312), "HomeController (Web C#)",
                   ["- _ai: AiServiceClient"],
                   ["+ Index(): Trang chủ", "+ Model(): Đánh giá mô hình", "+ AiStatus(): Trạng thái AI", "+ Speak(): Giọng đọc tiếng Việt"])

    draw_uml_class(d, (570, 40, 1060, 312), "RecognizeController (Web C#)",
                   ["- _service: RecognitionService", "- _ai: AiServiceClient"],
                   ["+ Index(): Nhận diện từ ảnh", "+ Webcam(): Quét máy quay", "+ Mobile(): Ứng dụng iPhone", "+ Frame(): Phân tích khung hình"])

    draw_uml_class(d, (300, 372, 790, 602), "AiServiceClient & Launcher (C#)",
                   ["- _http: HttpClient", "- _proc: Tiến trình dịch vụ AI"],
                   ["+ PredictAsync(): Gọi suy luận", "+ GetHealthAsync(): Kiểm tra AI", "+ StartAsync(): Tự bật cổng 8001"])

    draw_uml_class(d, (210, 662, 880, 895), "CurrencyRecognizer (Dịch vụ Python)",
                   ["- interpreter: Bộ suy luận LiteRT 4 đầu ra", "- gap_prototypes, dense_prototypes: Tâm cụm"],
                   ["+ load(): Nạp mô hình và tâm cụm hai tầng", "+ predict(): Đa góc nhìn, lọc vật thể lạ, bản đồ nhiệt"])

    draw_uml_class(d, (1135, 40, 1585, 312), "MainActivity (Android Kotlin)",
                   ["- classifier: CurrencyClassifier", "- feedback: FeedbackHelper"],
                   ["+ onCreate(): Khởi tạo giao diện", "+ CurrencyAppScreen(): Màn hình quét"])

    draw_uml_class(d, (1135, 372, 1585, 602), "CurrencyClassifier (Kotlin)",
                   ["- interpreter: LiteRT 2,83 MB", "- labels: 10 nhãn phân loại"],
                   ["+ classify(bitmap): Suy luận ngoại tuyến", "+ close(): Giải phóng bộ nhớ"])

    draw_uml_class(d, (1135, 662, 1585, 895), "FeedbackHelper (Kotlin)",
                   ["- tts: Bộ đọc tiếng Việt Android", "- vibrator: Bộ rung xúc giác"],
                   ["+ speak(): Phát âm mệnh giá", "+ vibrateForDenomination(): Rung 9 mã"])

    draw_arrow(d, 280, 312, 470, 372, width=3)
    draw_arrow(d, 815, 312, 620, 372, width=3)
    draw_arrow(d, 545, 602, 545, 662, dashed=True, width=3)
    draw_arrow(d, 1360, 312, 1360, 372, width=3)
    d.line((1135, 220, 1098, 220, 1098, 775), fill=(0, 0, 0), width=3)
    draw_arrow(d, 1098, 775, 1135, 775, width=3)

    im.save(os.path.join(OUT_DIR, "uml_class.png"), format="PNG")


if __name__ == "__main__":
    build_usecase()
    build_seq_web()
    build_seq_android()
    build_class_diagram()
    print("GENERATED 4 VIETNAMESE UML PNG DIAGRAMS IN:", OUT_DIR)
