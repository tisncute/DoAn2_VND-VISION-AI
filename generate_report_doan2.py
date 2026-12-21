# -*- coding: utf-8 -*-
"""
Script tạo Báo Cáo ĐỒ ÁN CƠ SỞ 02 (Bản hoàn thiện đầy đủ: Web ASP.NET Core 8 MVC +
Dual-Layer OOD Detection + iPhone PWA + App Android Offline TFLite).
Tuân thủ cấu trúc chuẩn mẫu Đồ án 1 của sinh viên Lê Dương Huỳnh Tín (ĐH Nam Cần Thơ - Khoa CNTT).
"""
import io
import os
from PIL import Image as PILImage
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

ROOT = r"D:\DoAn2_NhanDienTien"
IMG_DIR = os.path.join(ROOT, "WebApp", "wwwroot", "images", "model")
REPORT_DIR = os.path.join(ROOT, "FileBaiBaoCao") if os.path.isdir(os.path.join(ROOT, "FileBaiBaoCao")) else ROOT
OUT_DOCX = os.path.join(REPORT_DIR, "LeDuongHuynhTin_222908_DH23TIN09_DoAn2_NhanDienTienAI.docx")


# ================= XML & FORMAT HELPERS =================
def set_cell_bg(cell, hex_color):
    cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>'))


def set_cell_margins(cell, top=80, bottom=80, left=110, right=110):
    cell._tc.get_or_add_tcPr().append(parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/><w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/><w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tcMar>'
    ))


def set_table_borders(table, color="94A3B8", sz="4"):
    table._tbl.tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'</w:tblBorders>'
    ))


def set_run_font(run, size=13, bold=False, italic=False, color=None, name="Times New Roman"):
    run.font.name = name
    rFonts = run._element.rPr.rFonts
    for k in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(k), name)
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    if color:
        run.font.color.rgb = color


def add_page_number(section, fmt="decimal", start=None):
    if start is not None:
        pgNumType = OxmlElement("w:pgNumType")
        pgNumType.set(qn("w:fmt"), fmt)
        pgNumType.set(qn("w:start"), str(start))
        section._sectPr.append(pgNumType)
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run()
    set_run_font(run, size=12)
    for tag, attrs, text in [
        ("w:fldChar", {qn("w:fldCharType"): "begin"}, None),
        ("w:instrText", {qn("xml:space"): "preserve"}, "PAGE"),
        ("w:fldChar", {qn("w:fldCharType"): "separate"}, None),
        ("w:fldChar", {qn("w:fldCharType"): "end"}, None),
    ]:
        el = OxmlElement(tag)
        for k, v in attrs.items():
            el.set(k, v)
        if text:
            el.text = text
        run._r.append(el)


def config_a4(sec):
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.0)
    sec.bottom_margin = Cm(2.0)
    sec.left_margin = Cm(3.5)
    sec.right_margin = Cm(2.0)


def add_chapter(doc, chap_num, title, page_break=True):
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(10)
    p.paragraph_format.line_spacing = 1.25
    p.paragraph_format.keep_with_next = True
    if chap_num:
        set_run_font(p.add_run(f"CHƯƠNG {chap_num}\n"), size=15, bold=True, color=RGBColor(0, 51, 128))
    set_run_font(p.add_run(title.upper()), size=15, bold=True, color=RGBColor(0, 51, 128))
    return p


def add_h2(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.2
    p.paragraph_format.keep_with_next = True
    set_run_font(p.add_run(text), size=13, bold=True, color=RGBColor(15, 23, 42))
    return p


def add_h3(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.2
    p.paragraph_format.keep_with_next = True
    set_run_font(p.add_run(text), size=13, bold=True, italic=True, color=RGBColor(30, 58, 138))
    return p


def add_para(doc, text, bold_prefix=None, space_after=6, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_indent=0.8):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.line_spacing = 1.25
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    if first_line_indent and align == WD_ALIGN_PARAGRAPH.JUSTIFY:
        p.paragraph_format.first_line_indent = Cm(first_line_indent)
    if bold_prefix:
        set_run_font(p.add_run(bold_prefix), size=13, bold=True)
    set_run_font(p.add_run(text), size=13)
    return p


def add_bullet(doc, bold_prefix, text):
    p = doc.add_paragraph(style="List Bullet")
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.2
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(4)
    if bold_prefix:
        set_run_font(p.add_run(bold_prefix), size=13, bold=True)
    set_run_font(p.add_run(text), size=13)
    return p


def add_caption(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(8)
    p.paragraph_format.line_spacing = 1.15
    set_run_font(p.add_run(text), size=12, italic=True, bold=True, color=RGBColor(51, 65, 85))


def add_diagram_box(doc, title, text_art):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Cm(15.5)
    set_table_borders(tbl, color="CBD5E1", sz="6")
    cell = tbl.rows[0].cells[0]
    cell.width = Cm(15.5)
    set_cell_bg(cell, "F8FAFC")
    set_cell_margins(cell, top=90, bottom=90, left=120, right=120)
    p = cell.paragraphs[0]
    p.paragraph_format.line_spacing = 1.08
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    set_run_font(p.add_run(text_art.strip("\n")), size=8.8, color=RGBColor(15, 23, 42), name="Consolas")
    add_caption(doc, title)


def add_image(doc, filename, caption, width_cm=14.5):
    full = os.path.join(IMG_DIR, filename)
    if not os.path.isfile(full):
        return
    buf = io.BytesIO()
    with PILImage.open(full) as im:
        im.convert("RGB").save(buf, format="PNG")
    buf.seek(0)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(2)
    p.add_run().add_picture(buf, width=Cm(width_cm))
    add_caption(doc, caption)


def add_table(doc, headers, rows, widths_cm, header_bg="1E3A8A"):
    tbl = doc.add_table(rows=1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl, color="CBD5E1", sz="4")
    hdr = tbl.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = ""
        p = hdr[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = 1.15
        set_run_font(p.add_run(h), size=12, bold=True, color=RGBColor(255, 255, 255))
        set_cell_bg(hdr[i], header_bg)
        set_cell_margins(hdr[i], 70, 70, 90, 90)
        hdr[i].width = Cm(widths_cm[i])
        hdr[i].vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    for idx, rdata in enumerate(rows):
        row = tbl.add_row()
        bg = "FFFFFF" if idx % 2 == 0 else "F8FAFC"
        for i, val in enumerate(rdata):
            c = row.cells[i]
            c.text = ""
            p = c.paragraphs[0]
            p.paragraph_format.line_spacing = 1.15
            txt = str(val)
            is_pass = txt in ("Đạt", "PASS")
            set_run_font(p.add_run(txt), size=11.5, bold=(i == 0 or is_pass),
                         color=RGBColor(22, 163, 74) if is_pass else RGBColor(15, 23, 42))
            set_cell_bg(c, bg)
            set_cell_margins(c, 65, 65, 90, 90)
            c.width = Cm(widths_cm[i])
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)
    return tbl


def build_cover(doc, include_advisor=False):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Cm(15.5)
    set_table_borders(tbl, color="000000", sz="18")
    cell = tbl.rows[0].cells[0]
    cell.width = Cm(15.5)
    set_cell_margins(cell, top=260, bottom=260, left=200, right=200)

    p1 = cell.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1.paragraph_format.line_spacing = 1.3
    set_run_font(p1.add_run("TRƯỜNG ĐẠI HỌC NAM CẦN THƠ\n"), size=14, bold=True)
    set_run_font(p1.add_run("KHOA CÔNG NGHỆ THÔNG TIN\n\n\n"), size=14, bold=True, color=RGBColor(0, 51, 128))

    p2 = cell.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p2.paragraph_format.line_spacing = 1.4
    set_run_font(p2.add_run("HỌ TÊN TÁC GIẢ:\n"), size=13, bold=True)
    set_run_font(p2.add_run("LÊ DƯƠNG HUỲNH TÍN\n"), size=15, bold=True, color=RGBColor(192, 0, 0))
    set_run_font(p2.add_run("MSSV: 222908    —    LỚP: DH23TIN09\n\n\n"), size=13, bold=True)

    p3 = cell.add_paragraph()
    p3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p3.paragraph_format.line_spacing = 1.4
    set_run_font(p3.add_run("TÊN ĐỀ TÀI:\n"), size=13, bold=True)
    set_run_font(p3.add_run("XÂY DỰNG HỆ THỐNG AI NHẬN DIỆN MỆNH GIÁ TIỀN VIỆT NAM\nHỖ TRỢ NGƯỜI KHIẾM THỊ\n\n"),
                 size=14.5, bold=True, color=RGBColor(0, 51, 128))
    set_run_font(p3.add_run("ĐỒ ÁN CƠ SỞ 02\n\n"), size=15, bold=True, color=RGBColor(192, 0, 0))
    set_run_font(p3.add_run("Ngành: Công Nghệ Thông Tin\nMã số ngành: 7480201\n\n"), size=13)

    if include_advisor:
        p4 = cell.add_paragraph()
        p4.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p4.paragraph_format.line_spacing = 1.35
        set_run_font(p4.add_run("CÁN BỘ HƯỚNG DẪN:\n"), size=13, bold=True)
        set_run_font(p4.add_run("TRẦN VĂN THIỆN\n\n\n"), size=14, bold=True)
    else:
        cell.add_paragraph().add_run("\n\n\n\n")

    p5 = cell.add_paragraph()
    p5.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_run_font(p5.add_run("Cần Thơ, Tháng 11/2026"), size=13, bold=True, italic=True)


def create_report():
    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    for k in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        normal._element.rPr.rFonts.set(qn(k), "Times New Roman")
    normal.font.size = Pt(13)

    # Bìa ngoài + Bìa phụ
    sec0 = doc.sections[0]
    config_a4(sec0)
    build_cover(doc, include_advisor=False)
    doc.add_page_break()
    build_cover(doc, include_advisor=True)

    # Phần mở đầu (La Mã)
    sec1 = doc.add_section()
    config_a4(sec1)
    add_page_number(sec1, fmt="lowerRoman", start=1)

    add_chapter(doc, None, "LỜI CẢM TẠ", page_break=False)
    add_para(doc, "Em xin chân thành cảm ơn quý Thầy Cô Khoa Công nghệ Thông tin, Trường Đại học Nam Cần Thơ đã tận tình giảng dạy và trang bị cho em những kiến thức nền tảng vững chắc về Phát triển Ứng dụng Web (ASP.NET Core MVC), Lập trình Di động (Android/Kotlin, iOS PWA) và Trí tuệ nhân tạo / Thị giác máy tính trong suốt quá trình học tập.")
    add_para(doc, "Em xin gửi lời cảm ơn sâu sắc đến Thầy hướng dẫn đã định hướng đề tài có tính ứng dụng thực tiễn cao cho cộng đồng người khiếm thị, giúp em hoàn thiện trọn vẹn sản phẩm từ mô hình học sâu MobileNetV2, cơ chế chống nhận diện nhầm vật thể lạ (Dual-Layer OOD Detection) cho đến các ứng dụng chạy thực tế trên máy tính, iPhone và điện thoại Android.")
    add_para(doc, "Em xin chân thành cảm ơn!", align=WD_ALIGN_PARAGRAPH.RIGHT, first_line_indent=0)
    add_para(doc, "Cần Thơ, ngày ... tháng 11 năm 2026\nSinh viên thực hiện\n\nLê Dương Huỳnh Tín", align=WD_ALIGN_PARAGRAPH.RIGHT, first_line_indent=0)

    add_chapter(doc, None, "NHẬN XÉT ĐÁNH GIÁ CỦA GIÁO VIÊN HƯỚNG DẪN")
    for _ in range(14):
        add_para(doc, "." * 102, space_after=8, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_indent=0)
    add_para(doc, "\nCần Thơ, ngày ... tháng ... năm 2026\nGiáo viên hướng dẫn\n(Ký và ghi rõ họ tên)", align=WD_ALIGN_PARAGRAPH.RIGHT, first_line_indent=0)

    add_chapter(doc, None, "MỤC LỤC")
    toc = [
        "LỜI CẢM TẠ",
        "NHẬN XÉT ĐÁNH GIÁ CỦA GIÁO VIÊN HƯỚNG DẪN",
        "DANH SÁCH CÁC BẢNG",
        "DANH SÁCH CÁC HÌNH",
        "DANH MỤC CÁC TỪ VIẾT TẮT",
        "CHƯƠNG 1: GIỚI THIỆU",
        "   1.1. Tên đề tài",
        "   1.2. Lý do chọn đề tài",
        "   1.3. Hướng tiếp cận và Ưu nhược điểm của đề tài",
        "CHƯƠNG 2: CƠ SỞ LÝ LUẬN VÀ PHƯƠNG PHÁP NGHIÊN CỨU",
        "   2.1. Cơ sở lý luận và ý nghĩa thực tiễn",
        "   2.2. Phương pháp nghiên cứu, Multi-View TTA & Lọc vật thể lạ (OOD Detection)",
        "   2.3. Các công nghệ sử dụng (ASP.NET Core 8, FastAPI, iOS PWA, Android TFLite)",
        "CHƯƠNG 3: GIỚI THIỆU TỔNG QUAN HỆ THỐNG AI NHẬN DIỆN MỆNH GIÁ TIỀN VIỆT NAM",
        "   3.1. Tổng quan kiến trúc Web (Minimalism & Swiss WCAG AA), iPhone PWA và Android Offline",
        "   3.2. Quy trình nghiệp vụ sử dụng thực tế",
        "CHƯƠNG 4: PHÂN TÍCH THIẾT KẾ UML",
        "   4.1. Biểu đồ Use Case và Đặc tả Use Case",
        "   4.2. Biểu đồ tuần tự (Sequence Diagram)",
        "   4.3. Biểu đồ lớp (Class Diagram) & Phân cấp chức năng",
        "CHƯƠNG 5: THIẾT KẾ MULTI-VIEW TTA, BỘ LỌC OOD 2 TẦNG & GIẢI PHÁP DI ĐỘNG",
        "   5.1. Multi-View Weighted TTA & Bộ lọc vật thể lạ 2 tầng (Dual-Layer OOD Gate)",
        "   5.2. Ứng dụng iPhone PWA (Web Audio API, xem trước ảnh tĩnh & Cloudflare HTTPS)",
        "   5.3. Ứng dụng Android Offline (TensorFlow Lite 2,83 MB, CameraX & Rung xúc giác)",
        "CHƯƠNG 6: ĐẶC TẢ GIAO DIỆN HỆ THỐNG & KẾT QUẢ MÔ HÌNH AI",
        "   6.1. So sánh Custom CNN, MobileNetV2 (+ Multi-View TTA), TFLite và hiệu quả lọc OOD",
        "   6.2. Giao diện Web Minimalism & Swiss Style (WCAG AA), App iPhone PWA và App Android Offline",
        "CHƯƠNG 7: THỬ NGHIỆM VÀ ĐÁNH GIÁ CHƯƠNG TRÌNH",
        "   7.1. Cài đặt trên Visual Studio Code & Cấu hình tên miền HTTPS https://vnd-vision.ai",
        "   7.2. Biên dịch APK Android, mở HTTPS cho iPhone & Triển khai Render.com",
        "   7.3. Kịch bản kiểm thử thực tế (Web, iPhone & Android)",
        "   7.4. Đánh giá tổng thể",
        "KẾT LUẬN",
        "TÀI LIỆU THAM KHẢO",
        "PHỤ LỤC: HƯỚNG DẪN CHẠY VS CODE, TÊN MIỀN VND-VISION.AI, IPHONE PWA & APK",
    ]
    for line in toc:
        p = doc.add_paragraph()
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2)
        set_run_font(p.add_run(line), size=12.5, bold=(not line.startswith("   ")))

    add_chapter(doc, None, "DANH SÁCH CÁC BẢNG")
    for b in [
        "Bảng 4.1: Danh sách các Use Case của hệ thống đa nền tảng (Web, iPhone, Android)",
        "Bảng 4.2: Đặc tả Use Case Nhận diện ảnh & Bản đồ nhiệt Grad-CAM (Web)",
        "Bảng 4.3: Đặc tả Use Case Quét Camera sau & Cài đặt App PWA trên iPhone",
        "Bảng 4.4: Đặc tả Use Case Quét Camera Offline, Đọc tiếng Việt & Rung trên Android",
        "Bảng 5.1: Kết quả kiểm chứng Multi-View TTA & Bộ lọc OOD 2 tầng (317 ảnh thật & 5 vật thể lạ)",
        "Bảng 5.2: Đối chiếu chuyển đổi mô hình Keras (.keras) sang TensorFlow Lite (.tflite)",
        "Bảng 5.3: Quy ước bảng mã rung xúc giác cho 9 mệnh giá tiền Việt Nam (Android)",
        "Bảng 6.1: So sánh hiệu năng Custom CNN, MobileNetV2 (+ Multi-View TTA) và MobileNetV2 TFLite",
        "Bảng 7.1: Kiểm thử hệ thống Web & App iPhone PWA (TTA + OOD 2 tầng)",
        "Bảng 7.2: Kiểm thử mô hình TFLite & Ứng dụng Android Offline",
    ]:
        add_bullet(doc, "", b)

    add_chapter(doc, None, "DANH SÁCH CÁC HÌNH")
    for h in [
        "Hình 4.1: Sơ đồ Use Case tổng quát hệ thống (Web, iPhone PWA & Android Offline)",
        "Hình 4.2: Biểu đồ tuần tự nhận diện trên Web & iPhone PWA kèm lọc OOD 2 tầng",
        "Hình 4.3: Biểu đồ tuần tự nhận diện Offline trên ứng dụng Android",
        "Hình 4.4: Biểu đồ lớp tổng quát của hệ thống đa nền tảng",
        "Hình 6.1: Sơ đồ kiến trúc đường ống xử lý AI (Pipeline Architecture)",
        "Hình 6.2: Đồ thị huấn luyện Accuracy và Loss (Custom CNN vs MobileNetV2)",
        "Hình 6.3: Ma trận nhầm lẫn (Confusion Matrix) của MobileNetV2 trên tập Test",
        "Hình 6.4: Minh họa kiểm thử các trường hợp khó (Edge Cases) với Grad-CAM",
        "Hình 6.5: Kết quả dự đoán của MobileNetV2 trên 10 lớp ảnh thật tập Test",
    ]:
        add_bullet(doc, "", h)

    add_chapter(doc, None, "DANH MỤC CÁC TỪ VIẾT TẮT")
    add_table(doc, ["Từ viết tắt", "Tiếng Anh đầy đủ", "Nghĩa tiếng Việt"], [
        ["AI", "Artificial Intelligence", "Trí tuệ nhân tạo"],
        ["CNN", "Convolutional Neural Network", "Mạng nơ-ron tích chập"],
        ["OOD", "Out-of-Distribution Detection", "Phát hiện dữ liệu/vật thể lạ ngoài tập huấn luyện"],
        ["TTA", "Test-Time Augmentation", "Tổng hợp dự đoán đa góc nhìn (cắt trung tâm + xoay) lúc suy luận"],
        ["PWA", "Progressive Web Application", "Ứng dụng Web cài đặt được lên màn hình chính iPhone/Android"],
        ["TFLite / LiteRT", "TensorFlow Lite / Lite Runtime", "Bộ máy suy luận AI gọn nhẹ chạy offline trên di động"],
        ["Grad-CAM", "Gradient-weighted Class Activation Mapping", "Kỹ thuật vẽ bản đồ nhiệt giải thích vùng AI chú ý"],
        ["TTS / gTTS", "Text-to-Speech / Google TTS", "Chuyển văn bản kết quả thành giọng đọc tiếng Việt"],
        ["APK", "Android Package Kit", "Tệp cài đặt ứng dụng dành cho điện thoại Android"],
    ], [2.8, 6.2, 6.5])

    # ================= MAIN BODY =================
    sec2 = doc.add_section()
    config_a4(sec2)
    add_page_number(sec2, fmt="decimal", start=1)

    # CHƯƠNG 1
    add_chapter(doc, 1, "GIỚI THIỆU", page_break=False)
    add_h2(doc, "1.1. Tên đề tài")
    add_para(doc, "XÂY DỰNG HỆ THỐNG AI NHẬN DIỆN MỆNH GIÁ TIỀN VIỆT NAM HỖ TRỢ NGƯỜI KHIẾM THỊ.",
             align=WD_ALIGN_PARAGRAPH.CENTER, first_line_indent=0)

    add_h2(doc, "1.2. Lý do chọn đề tài")
    add_para(doc, "Trong đời sống hằng ngày, việc phân biệt chính xác 9 mệnh giá tiền Việt Nam lưu hành (1.000 VNĐ – 500.000 VNĐ) là thách thức lớn với người khiếm thị và người cao tuổi, đặc biệt giữa các cặp tiền polymer có kích thước và tông màu gần giống nhau (như 20.000 VNĐ xanh dương và 500.000 VNĐ xanh lơ). Dù mô hình học sâu MobileNetV2 huấn luyện trên Google Colab đã đạt 92,79% trên tập kiểm thử độc lập, khi đưa vào sử dụng thực tế bằng camera vẫn nảy sinh ba bài toán cốt lõi: (1) cần đa nền tảng sử dụng thuận tiện cho máy tính, iPhone và điện thoại Android; (2) cần chặn hiện tượng Softmax tự tin thái quá khiến mô hình nhận nhầm vật thể đời thường (màn hình laptop, túi nilon, bàn phím, khuôn mặt người) thành tờ tiền; và (3) cần chống nhiễu bối cảnh nền màu (như bàn phím đèn LED xanh) hay tờ tiền đặt dọc/lộn ngược.")
    add_para(doc, "Vì vậy, Đồ án Cơ sở 02 xây dựng hoàn chỉnh hệ thống VNĐ Vision AI đa nền tảng trên Visual Studio Code với giao diện Minimalism & Swiss Style sáng rõ, tương phản cao đạt chuẩn trợ năng WCAG AA cho người thị lực yếu, tên miền HTTPS nội bộ https://vnd-vision.ai (chứng chỉ SSL tin cậy, bật Webcam trực tiếp), kết hợp kỹ thuật ROI-Aware Multi-View TTA & Prototype-Calibrated Logit Fusion (nâng độ chính xác thực tế lên 96,53%), Bộ lọc OOD 2 tầng hiệu chỉnh phân bố xác suất, hỗ trợ cài đặt App PWA toàn màn hình trên iPhone và đóng gói trọn vẹn tệp cài đặt Android Offline (.apk).")

    add_h2(doc, "1.3. Hướng tiếp cận và Ưu nhược điểm của đề tài")
    add_bullet(doc, "Hướng tiếp cận 3 nền tảng đồng bộ: ", "Web VNĐ Vision AI (ASP.NET Core 8 MVC + FastAPI + giao diện Minimalism & Swiss Style chuẩn trợ năng WCAG AA chạy HTTPS tại https://vnd-vision.ai); giao diện iPhone PWA toàn màn hình mở qua Cloudflare HTTPS Tunnel dùng Camera sau + Web Audio API + xem trước ảnh tĩnh; và App Android Native (Kotlin + CameraX + TensorFlow Lite 2,83 MB) chạy hoàn toàn ngoại tuyến.")
    add_bullet(doc, "Ưu điểm: ", "Hệ thống Web tinh gọn, bấm F5 trong VS Code tự bật cả WebApp lẫn AIService và mở thẳng https://vnd-vision.ai có chứng chỉ SSL bảo mật (bật Webcam trực tiếp, không hiện cảnh báo 'Không bảo mật'); kết hợp ROI-Aware Multi-View TTA + Prototype Fusion + Bộ lọc OOD 2 tầng giúp đạt 96,53% trên 317 ảnh tiền thật, chặn 100% vật thể lạ (5/5 mẫu kể cả khuôn mặt Webcam) với 0 lỗi chặn nhầm tiền thật; dùng được ngay trên iPhone (PWA) lẫn Android (APK Offline có mã rung 9 mệnh giá).")
    add_bullet(doc, "Nhược điểm: ", "Phiên bản iPhone PWA cần kết nối mạng tới máy chủ qua HTTPS (do iOS yêu cầu máy Mac/Xcode để biên dịch bản native .ipa offline); hệ thống tập trung nhận diện từng tờ tiền đơn lẻ trong khung canh.")

    # CHƯƠNG 2
    add_chapter(doc, 2, "CƠ SỞ LÝ LUẬN VÀ PHƯƠNG PHÁP NGHIÊN CỨU")
    add_h2(doc, "2.1. Cơ sở lý luận và ý nghĩa thực tiễn")
    add_para(doc, "Kiến trúc MobileNetV2 sử dụng khối Inverted Residual và Depthwise Separable Convolution giúp giảm đáng kể khối lượng tính toán nhưng vẫn trích xuất được biểu diễn đặc trưng sâu 1280 chiều giàu ngữ nghĩa. Kết hợp Transfer Learning (đóng băng backbone + tinh chỉnh 40 tầng cuối) trên dữ liệu ảnh thật tiền Việt Nam, mô hình đạt độ chính xác cao trên cả máy chủ lẫn thiết bị di động sau khi lượng tử hóa Dynamic-Range sang TensorFlow Lite (chỉ còn 2,83 MB).")

    add_h2(doc, "2.2. Phương pháp nghiên cứu, Multi-View TTA & Lọc vật thể lạ (OOD Detection)")
    add_bullet(doc, "Chuẩn hóa dữ liệu thực tế: ", "Kết hợp 2 tập dữ liệu ảnh thật Kaggle cùng 336 ảnh tự chụp (10 lớp), áp dụng chia nhóm chống rò rỉ dữ liệu và tăng cường ảnh (nghiêng, lộn ngược 180 độ, thay đổi độ sáng/tương phản).")
    add_bullet(doc, "Tăng cường suy luận đa góc nhìn nhận biết vùng cắt (ROI-Aware Multi-View TTA & Prototype Fusion): ", "Tách riêng chiến lược góc nhìn cho ảnh tải lên toàn cảnh (cắt trung tâm 72% & 60% loại nhiễu nền bàn phím LED xanh + xoay 90° nếu ảnh dọc) và khung quét Camera iPhone/Webcam (giữ trọn 4 góc con số mệnh giá, loại bỏ ngón tay mép dưới), đồng thời dung hợp Logit Softmax đã khử thiên lệch với độ tương đồng tâm cụm đa tỷ lệ, nâng độ chính xác thực tế trên 317 ảnh từ 92,2% lên 96,53% (306/317).")
    add_bullet(doc, "Giải quyết bài toán vật thể lạ (Dual-Layer OOD + Hiệu chỉnh xác suất): ", "Các mạng phân loại Softmax đóng chỉ học ranh giới giữa các lớp đã biết nên thường gán xác suất 85–100% cho vật thể hoàn toàn xa lạ (màn hình, túi nilon, bàn phím, khuôn mặt). Nghiên cứu đã xây dựng Bộ lọc OOD 2 tầng dựa trên Cosine Similarity tại gap_layer (1280-D) và dense_2 (256-D), đồng thời hiệu chỉnh lại thanh phân bố xác suất khi kích hoạt OOD để giao diện luôn đồng nhất với kết quả 'Không phải tiền'.")
    add_bullet(doc, "Tối ưu trải nghiệm thực tế trên iPhone & Android: ", "Kiểm thử trực tiếp trên thiết bị thật để khắc phục triệt để các giới hạn của iOS Safari (xung đột <audio> làm dừng <video> camera, yêu cầu HTTPS cho getUserMedia, xem trước ảnh chọn tĩnh, rung xúc giác trên Android).")

    add_h2(doc, "2.3. Các công nghệ sử dụng")
    add_h3(doc, "2.3.1. ASP.NET Core 8 MVC, Giao diện Minimalism & Swiss (WCAG AA) & Tên miền HTTPS nội bộ")
    add_para(doc, "WebApp VNĐ Vision AI chạy trên .NET 8 với kiến trúc MVC tinh gọn (HomeController, RecognizeController, AiServiceClient, RecognitionService), thiết kế hệ thống giao diện theo chuẩn Minimalism & Swiss Style (design-system/vnd-vision-ai/MASTER.md: nền sáng tương phản cao #F7F9FC/#FFFFFF, chủ đạo #1E40AF Royal Blue và #15803D Service Green đạt chuẩn WCAG AA >= 4.5:1 – 7.5:1, bộ phông chuyên trợ năng Lexend + Source Sans 3 + JetBrains Mono, skip-link, viền focus 3px và vùng chạm >= 44–48px). Cấu hình ForwardedHeaders chạy chuẩn sau Cloudflare HTTPS/Render proxy, dịch vụ nền AiServiceLauncher tự bật FastAPI cổng 8001 khi bấm F5; đồng thời script setup_domain.ps1 / setup_domain.bat tự tạo & tin cậy chứng chỉ SSL nội bộ (WebApp/certs/vnd-vision-ai.pfx), bật iphlpsvc chuyển tiếp cổng 443 -> 5051, 80 -> 5050 kèm cơ chế Kestrel dự phòng lắng nghe trực tiếp cổng 443/80 tại https://vnd-vision.ai.")
    add_h3(doc, "2.3.2. FastAPI + LiteRT 4-Đầu-Ra (Cloud 85 MB RAM) + ROI-Aware TTA + OOD 2 Tầng + Grad-CAM Giải Tích")
    add_para(doc, "Dịch vụ AI Python 3.12 sử dụng FastAPI cung cấp các endpoint /health, /predict, /tts. Để vận hành mượt mà cả trên máy cục bộ lẫn môi trường Cloud giới hạn 512 MB RAM (Render.com Free Tier), hệ thống xuất mô hình sang định dạng Float32 LiteRT 4 đầu ra (models/server_mobilenetv2_full.tflite — 9,71 MB: [out_relu, gap_layer, dense_2, predictions]) kết hợp công thức Grad-CAM giải tích chính xác tuyệt đối (sai lệch < 2,1×10^-7 so với tf.GradientTape), giúp giảm mức tiêu thụ RAM từ ~650 MB (tensorflow-cpu) xuống chỉ còn ~85 MB và tăng tốc độ suy luận CPU lên ~36–56 ms (vẫn hỗ trợ tự động dự phòng sang best_mobilenetv2_currency.keras).")
    add_h3(doc, "2.3.3. iPhone PWA & Trình duyệt nhúng Zalo (Web Audio API, Service Worker v2, Không trạng thái)")
    add_para(doc, "Tích hợp chuẩn PWA iOS (manifest.json, sw.js v2 chỉ định tuyến GET để không can thiệp luồng POST FormData trên WebKit, apple-touch-icon.png) cùng màn hình chuyên biệt /Recognize/Mobile tối ưu vùng an toàn Dynamic Island, chạy hoàn toàn không trạng thái (Stateless, không phụ thuộc cookie phiên AntiForgeryToken) nên hoạt động ổn định cả khi mở trực tiếp trong ứng dụng Zalo lẫn Safari PWA, sử dụng Web Audio API (AudioContext) phát tiếng Việt không làm gián đoạn Camera sau.")
    add_h3(doc, "2.3.4. Android Native Offline (Kotlin, Jetpack Compose, CameraX, LiteRT)")
    add_para(doc, "Dự án MobileApp sử dụng Kotlin, Jetpack Compose Material 3 Dark Mode, CameraX 1.4.2, Google LiteRT 1.2.0 (chạy currency_mobilenetv2.tflite offline 4 luồng CPU), Android TextToSpeech và VibrationEffect.")

    # CHƯƠNG 3
    add_chapter(doc, 3, "GIỚI THIỆU TỔNG QUAN HỆ THỐNG AI NHẬN DIỆN MỆNH GIÁ TIỀN VIỆT NAM")
    add_h2(doc, "3.1. Tổng quan kiến trúc Web (Minimalism & Swiss WCAG AA), iPhone PWA và Android Offline")
    add_bullet(doc, "1. Web Máy tính VNĐ Vision AI (4 trang tinh gọn): ", "Giao diện Minimalism & Swiss Style sáng rõ, tương phản cao chuẩn trợ năng WCAG AA chạy HTTPS tại https://vnd-vision.ai gồm: Trang chủ (Hero + 4 thẻ KPI + 4 chức năng + quy trình 3 bước + băng tải ứng dụng di động), Nhận diện ảnh (Upload + ROI-Aware TTA + Grad-CAM + giọng đọc), Webcam thời gian thực (bật trực tiếp trên HTTPS) và Mô hình AI (bảng đối sánh & 6 hình thực nghiệm).")
    add_bullet(doc, "2. App iPhone PWA (/Recognize/Mobile): ", "Cài ra màn hình chính iPhone từ Safari, mở toàn màn hình không thanh địa chỉ, cắt ảnh đúng khung nét đứt màu xanh, tự động quét hoặc chạm toàn màn hình, hỗ trợ xem trước ảnh chọn tĩnh, chống nhấp nháy 2 khung liên tiếp và phát giọng tiếng Việt qua Web Audio API.")
    add_bullet(doc, "3. App Android Offline (NhanDienTienAI.apk): ", "Chạy hoàn toàn không cần Internet với TFLite 2,83 MB, hỗ trợ chạm toàn màn hình để quét, đọc tiếng Việt offline, rung phân biệt 9 mệnh giá, chọn ảnh từ thư viện và đèn Flash.")

    add_h2(doc, "3.2. Quy trình nghiệp vụ sử dụng thực tế")
    add_bullet(doc, "Luồng Web & iPhone PWA: ", "Người dùng đưa tờ tiền vào khung xanh hoặc chọn ảnh -> WebApp chuyển sang FastAPI -> MobileNetV2 chạy Multi-View Weighted TTA trả [gap, dense, probs] -> Bộ lọc OOD 2 tầng kiểm tra 4 điều kiện -> nếu là vật thể lạ hiệu chỉnh xác suất và báo 'Không phải tiền', nếu là tiền thật báo mệnh giá + phát âm thanh tiếng Việt (gTTS qua Web Audio API trên iPhone).")
    add_bullet(doc, "Luồng Android Offline: ", "Người dùng mở ứng dụng Nhận Diện Tiền AI -> CameraX chụp/phân tích khung hình -> CurrencyClassifier chạy TFLite ngay trên điện thoại -> hiển thị chữ siêu lớn 36sp, đọc tiếng Việt và rung theo bảng mã mệnh giá.")

    # CHƯƠNG 4
    add_chapter(doc, 4, "PHÂN TÍCH THIẾT KẾ UML")
    add_h2(doc, "4.1. Biểu đồ Use Case và Đặc tả Use Case")
    add_caption(doc, "Bảng 4.1: Danh sách các Use Case của hệ thống đa nền tảng")
    add_table(doc, ["Mã UC", "Tên Use Case", "Nền tảng", "Mô tả chức năng"], [
        ["UC01", "Nhận diện ảnh & xem Grad-CAM", "Web", "Tải ảnh JPG/PNG/BMP/WEBP, lọc OOD, xem Top 5 xác suất, Grad-CAM, nghe đọc."],
        ["UC02", "Nhận diện Realtime qua Webcam", "Web", "Quét camera máy tính liên tục, lọc OOD + ổn định 2 khung, đọc tiếng Việt."],
        ["UC03", "Xem so sánh & đánh giá mô hình AI", "Web", "Xem bảng so sánh Custom CNN, MobileNetV2 Keras, TFLite và 6 hình thực nghiệm."],
        ["UC04", "Quét Camera sau & Cài App PWA", "iPhone", "Mở link HTTPS bằng Safari, cài ra màn hình chính, quét cắt khung + Web Audio."],
        ["UC05", "Quét Camera Offline & Chạm quét", "Android", "Chạy TFLite 2,83 MB không cần mạng, chạm toàn màn hình để quét ngay."],
        ["UC06", "Chọn ảnh từ thư viện điện thoại", "iPhone / Android", "Chọn ảnh tiền có sẵn trên điện thoại để nhận diện và nghe đọc."],
        ["UC07", "Phản hồi Giọng đọc, Rung & Đèn Flash", "Android", "Đọc tiếng Việt offline, rung theo mã 9 mệnh giá, bật/tắt Flash, thử Bảng mã rung."],
    ], [1.5, 4.2, 2.2, 7.6])

    uc_art = """
                      +-------------------------------------------------------------+
                      |     HỆ THỐNG AI NHẬN DIỆN TIỀN VNĐ (WEB - IPHONE - ANDROID) |
                      |                                                             |
                      |  [WEB MÁY TÍNH - ASP.NET Core 8 + FastAPI + OOD 2 Tầng]     |
                      |   (UC01: Nhận diện ảnh + Grad-CAM + Giọng đọc gTTS)         |
   +---------------+  |   (UC02: Nhận diện Realtime qua Webcam)                     |
   |  NGƯỜI DÙNG / |->|   (UC03: So sánh mô hình AI & Tải NhanDienTienAI.apk)       |
   |   KHIẾM THỊ   |  |                                                             |
   +---------------+  |  [IPHONE PWA - Safari Standalone + HTTPS Tunnel]            |
           |          |   (UC04: Quét Camera sau + Cắt khung + Web Audio API)       |
           +--------->|                                                             |
                      |  [ANDROID OFFLINE - Kotlin + CameraX + TFLite 2,83 MB]      |
                      |   (UC05: Quét Offline toàn màn hình + Chọn ảnh thư viện)    |
                      |   (UC07: Đọc tiếng Việt + Rung 9 mệnh giá + Đèn Flash)      |
                      +-------------------------------------------------------------+
"""
    add_diagram_box(doc, "Hình 4.1: Sơ đồ Use Case tổng quát hệ thống (Web, iPhone PWA & Android Offline)", uc_art)

    add_caption(doc, "Bảng 4.2: Đặc tả Use Case Nhận diện ảnh & Grad-CAM (UC01)")
    add_table(doc, ["Mục", "Nội dung đặc tả"], [
        ["Tác nhân", "Người dùng"],
        ["Luồng chính", "1. Mở /Recognize, chọn hoặc kéo thả ảnh tờ tiền (<= 10MB).\n2. WebApp kiểm tra định dạng và gửi sang FastAPI /predict.\n3. MobileNetV2 chạy 1 lượt trả [gap, dense, probs]; Bộ lọc OOD 2 tầng kiểm tra vật thể lạ.\n4. Sinh Grad-CAM (tầng out_relu) và giọng đọc gTTS.\n5. Hiển thị kết quả, ảnh gốc song song Grad-CAM, Top 5 xác suất và tự phát âm thanh."],
    ], [3.5, 12.0])

    add_caption(doc, "Bảng 4.3: Đặc tả Use Case Quét Camera sau & Cài App PWA trên iPhone (UC04)")
    add_table(doc, ["Mục", "Nội dung đặc tả"], [
        ["Tác nhân", "Người dùng iPhone (iOS Safari)"],
        ["Tiền điều kiện", "Máy chủ đang mở link HTTPS bằng script start_iphone_https.ps1 (Cloudflare Tunnel)."],
        ["Luồng chính", "1. Mở link https://...trycloudflare.com/Recognize/Mobile trên Safari iPhone.\n2. Tùy chọn: bấm Chia sẻ -> Thêm vào Màn hình chính để cài biểu tượng App 'VNĐ Vision AI'.\n3. Bấm 'BẮT ĐẦU QUÉT' để mở Camera sau và kích hoạt Web Audio API (AudioContext).\n4. Ứng dụng tự cắt ảnh bên trong khung nét đứt màu xanh, gửi quét mỗi 1,1 giây (lọc OOD 2 tầng + yêu cầu khớp 2 khung liên tiếp mới hiển thị/đọc) hoặc chạm bất kỳ đâu để quét tức thì."],
    ], [3.5, 12.0])

    add_caption(doc, "Bảng 4.4: Đặc tả Use Case Quét Offline, Đọc tiếng Việt & Rung trên Android (UC05–UC07)")
    add_table(doc, ["Mục", "Nội dung đặc tả"], [
        ["Tác nhân", "Người khiếm thị / Người dùng Android"],
        ["Tiền điều kiện", "Đã cài NhanDienTienAI.apk và cấp quyền Camera (không cần Internet)."],
        ["Luồng chính", "1. Mở ứng dụng, Camera sau hiển thị toàn màn hình kèm khung canh.\n2. Tự động quét mỗi 0,85 giây hoặc chạm toàn màn hình để quét ngay bằng TFLite (4 luồng CPU).\n3. Hiển thị mệnh giá 36sp, phát giọng đọc tiếng Việt offline và rung đúng mã nhịp mệnh giá.\n4. Hỗ trợ chọn ảnh từ thư viện, bật đèn Flash và chạm thử từng mệnh giá trong Bảng mã rung."],
    ], [3.5, 12.0])

    add_h2(doc, "4.2. Biểu đồ tuần tự (Sequence Diagram)")
    seq_web = """
  iPhone / Web         RecognizeController (C#)       FastAPI AIService              MobileNetV2 + TTA + OOD
       |                          |                           |                                |
       |-- POST /Recognize/Frame->|-- POST /predict --------->|-- feat_model(tta_batch) ------>|
       |   (ảnh cắt khung / chọn) |                           |<-- [gap 1280, dense 256, prob]-|
       |                          |                           |-- Kiểm tra điều kiện OOD 2 tầng|
       |                          |                           |   gap>=0.78 & dense>=0.60      |
       |                          |                           |   & margin>=0.06 & conf>=70%   |
       |                          |                           |-- Nếu OOD -> hiệu chỉnh prob   |
       |<-- JSON + Web Audio -----|<-- Result (ok/khong_tien)-|                                |
"""
    add_diagram_box(doc, "Hình 4.2: Biểu đồ tuần tự nhận diện trên Web & iPhone PWA kèm Bộ lọc OOD 2 tầng", seq_web)

    seq_mob = """
  Người dùng        MainActivity (Compose)       CameraX Analyzer       CurrencyClassifier (TFLite)   FeedbackHelper
      |                       |                         |                           |                       |
      |-- Đưa tiền / Chạm --->|-- manualTrigger / Auto->|-- toBitmap() + Rotate --->|                       |
      |                       |                         |                           |-- Resize 224x224      |
      |                       |                         |                           |-- interpreter.run()   |
      |                       |<-- RecognitionResult ---|<--------------------------|                       |
      |                       |-- Cập nhật Banner 36sp  |                           |                       |
      |                       |-- deliverFeedback() ------------------------------------------------------->|
      |<-- Giọng đọc + Rung --|                         |                           |   TTS + Vibration     |
"""
    add_diagram_box(doc, "Hình 4.3: Biểu đồ tuần tự nhận diện Offline trên ứng dụng Android", seq_mob)

    add_h2(doc, "4.3. Biểu đồ lớp tổng quát")
    cls_art = """
  [WEB & IPHONE PWA - ASP.NET Core 8 + Python]      [ANDROID OFFLINE - Kotlin + LiteRT]
  +------------------------------------------+      +-------------------------------------+
  | HomeController / RecognizeController     |      | MainActivity (Jetpack Compose)      |
  | + Index(), Model(), Webcam(), Mobile()   |      | + CurrencyAppScreen()               |
  | + Frame(), AiStatus(), Speak()           |      +------------------+------------------+
  +--------------------+---------------------+                         |
                       |                            +------------------v------------------+
  +--------------------v---------------------+      | CurrencyClassifier                  |
  | AiServiceClient / AiServiceLauncher      |      | - interpreter: LiteRT Interpreter   |
  | FastAPI: CurrencyRecognizer              |      | + classify(bitmap): Result          |
  | - gap_prototypes (10x1280)               |      +-------------------------------------+
  | - dense_prototypes (10x256)              |      | FeedbackHelper                      |
  | + predict() [OOD 2 tầng + Grad-CAM]      |      | + speak(), vibrateForDenomination() |
  +------------------------------------------+      +-------------------------------------+
"""
    add_diagram_box(doc, "Hình 4.4: Biểu đồ lớp tổng quát của hệ thống đa nền tảng", cls_art)

    # CHƯƠNG 5
    add_chapter(doc, 5, "THIẾT KẾ MULTI-VIEW TTA, BỘ LỌC OOD 2 TẦNG & GIẢI PHÁP DI ĐỘNG")
    add_h2(doc, "5.1. Multi-View Weighted TTA & Bộ lọc vật thể lạ 2 tầng (Dual-Layer OOD Gate)")
    add_para(doc, "Trong quá trình thử nghiệm thực tế bằng Camera iPhone và Webcam máy tính, xuất hiện hai thách thức ngoài đời thực: (1) mô hình Softmax thuần dễ nhận nhầm vật thể xa lạ như màn hình laptop (báo ảo 500.000đ ở 97–100%), túi nilon (20.000đ ở 95%), bàn phím + sổ xanh (50.000đ ở 90%) hay khuôn mặt người (50.000đ ở 84,9%); (2) khi tờ 500.000đ đặt dọc trên bàn phím LED màu xanh dương và cạnh sổ xanh, ảnh toàn khung bị nhiễu nền kéo nhầm sang tờ 20.000đ (86,1%).")
    add_para(doc, "Hệ thống giải quyết đồng thời cả hai vấn đề mà không cần huấn luyện lại mạng thông qua hai lớp cải tiến nối tiếp nhau trong AIService/currency_model.py:")
    add_bullet(doc, "Lớp 1 — ROI-Aware Multi-View TTA & Prototype-Calibrated Logit Fusion: ", "Với ảnh tải lên toàn cảnh (is_roi=False), hệ thống tạo batch 4–5 góc nhìn (toàn khung + cắt trung tâm 72% & 60% loại nhiễu nền bàn phím LED xanh + xoay 180° + xoay 90° nếu ảnh dọc). Với ảnh cắt từ khung nét đứt Camera iPhone/Webcam (is_roi=True, độ phân giải 640×400 ánh xạ chính xác theo getBoundingClientRect), hệ thống giữ nguyên 4 góc in số mệnh giá và bổ sung dải cắt loại bỏ ngón tay cầm ở mép dưới, đồng thời kết hợp Logit Softmax đã khử thiên lệch lớp 20.000đ với độ tương đồng tâm cụm đa tỷ lệ. Nhờ đó, độ chính xác trên 317 ảnh tiền thật tăng từ 92,2% lên 96,53% (306/317; riêng 1.000đ, 5.000đ và 20.000đ đạt 100%).")
    add_bullet(doc, "Lớp 2 — Dual-Layer Prototype OOD Gate + Hiệu chỉnh xác suất: ", "Tính sẵn 10 vector tâm cụm đa tỷ lệ chuẩn hóa L2 tại tầng gap_layer (1280-D) và dense_2 (256-D) lưu trong models/money_prototypes.npz. Một ảnh chỉ được công nhận là tiền thật khi thỏa đồng thời các điều kiện: (1) gap_sim >= 0.78; (2) dense_sim >= 0.60; (3) dense_sim(mệnh giá) >= dense_sim(không phải tiền) + 0.06 và dense_sim(không phải tiền) <= 0.48; (4) xác suất sau dung hợp >= 70,0%. Khi bị gắn cờ OOD, hệ thống hiệu chỉnh lại mảng xác suất để nhãn 'Không phải tiền' hiển thị #1 trên biểu đồ thanh Top 3 / Top 5.")

    add_caption(doc, "Bảng 5.1: Kết quả kiểm chứng ROI-Aware Multi-View TTA & Bộ lọc OOD 2 tầng (~170–200 ms/ảnh)")
    add_table(doc, ["Mẫu ảnh kiểm thử thực tế", "Kết quả hệ thống", "Độ tin cậy", "gap (1280-D)", "dense (256-D)"], [
        ["317 ảnh tiền thật (9 mệnh giá anh_cua_toi)", "Đúng 306/317 (96,53%), 0 lỗi OOD", ">= 70% – 100%", "0.817 – 0.935", "0.751 – 0.887"],
        ["Tờ 5.000đ mặt trước/sau qua Camera iPhone", "Đúng 5.000 VNĐ (19/19 = 100%)", "77,5% – 86,4%", "0.850 – 0.859", "0.751 – 0.811"],
        ["Tờ 500.000đ đặt dọc trên bàn phím LED xanh", "Đúng 500.000 VNĐ (ok)", "81,2% (TTA)", "0.928", "0.854"],
        ["Bàn phím laptop + chuột + bìa sổ xanh", "Chặn -> Không phải tiền", "OOD Rejected", "0.833", "0.561 (< 0.60)"],
        ["Màn hình laptop đang mở VS Code", "Chặn -> Không phải tiền", "OOD Rejected", "0.720", "0.594 (< 0.60)"],
        ["Túi nilon / Ly nước mặt bàn", "Chặn -> Không phải tiền", "OOD Rejected", "0.773", "0.553 (< 0.60)"],
        ["Khuôn mặt người trực tiếp qua Webcam", "Chặn -> Không phải tiền (#1)", "78,0% (đã hiệu chỉnh)", "0.704", "0.411 (< 0.60)"],
    ], [5.4, 3.6, 2.3, 2.1, 2.1])

    add_h2(doc, "5.2. Ứng dụng iPhone PWA (Web Audio API, xem trước ảnh tĩnh & Cloudflare HTTPS)")
    add_para(doc, "Để người dùng iPhone (iOS) trải nghiệm như một ứng dụng cài đặt thực thụ mà không cần máy Mac/Xcode, hệ thống xây dựng riêng giao diện /Recognize/Mobile đạt chuẩn Progressive Web App (manifest.json, sw.js, apple-touch-icon.png) kèm script start_iphone_https.ps1 tự tạo đường hầm HTTPS qua Cloudflare Tunnel. Bốn kỹ thuật tối ưu đặc thù cho iOS Safari và đa thiết bị đã được giải quyết hoàn chỉnh:")
    add_bullet(doc, "Chống đơ Camera khi phát giọng đọc: ", "Thay thế thẻ HTML <audio> (vốn khiến iOS Safari tự động tạm dừng luồng <video> camera) bằng Web Audio API (AudioContext.decodeAudioData) mở khóa một lần lúc bấm 'BẮT ĐẦU QUÉT', giúp camera chạy liên tục và giọng đọc tiếng Việt vang rõ.")
    add_bullet(doc, "Cắt đúng vùng khung canh (ROI Cropping) & Xem trước ảnh tĩnh: ", "Hàm captureGuideBlob() cắt chính xác khung chữ nhật nét đứt màu xanh (84% bề rộng, tỷ lệ 1.55:1) khi quét Camera; đồng thời khi bấm 'Chọn ảnh', phần tử #photoPreview tự động hiển thị ảnh gốc vừa chọn và ẩn khung nét đứt (khắc phục lỗi màn hình đen khi dùng trên laptop/iPhone chưa bật camera).")
    add_bullet(doc, "Chống nhấp nháy, không trạng thái (Stateless) & tương thích cả Zalo / Safari: ", "Áp dụng bộ lọc 2 khung liên tiếp trùng khớp cho cả thanh kết quả lẫn giọng đọc, AbortController timeout 18 giây, tự khôi phục camera qua visibilitychange, Service Worker v2 chỉ bắt gói GET và API nhận diện không phụ thuộc cookie phiên giúp ứng dụng hoạt động liền mạch kể cả khi mở link trong Zalo hay khi container Cloud thức dậy sau chu kỳ ngủ.")

    add_h2(doc, "5.3. Ứng dụng Android Offline (TensorFlow Lite 2,83 MB, CameraX & Rung xúc giác)")
    add_para(doc, "Phiên bản Android Native (MobileApp -> NhanDienTienAI.apk) chuyển đổi mô hình Keras 26,95 MB sang TensorFlow Lite bằng lượng tử hóa Dynamic-Range (Optimize.DEFAULT) còn 2,83 MB và nhúng dạng không nén (noCompress += \"tflite\") vào APK để chạy hoàn toàn ngoại tuyến.")

    add_caption(doc, "Bảng 5.2: Đối chiếu chuyển đổi mô hình Keras sang TensorFlow Lite trên 60 ảnh thật (6 ảnh/lớp)")
    add_table(doc, ["Tiêu chí so sánh", "Mô hình gốc (.keras)", "Mô hình Mobile (.tflite)", "Nhận xét"], [
        ["Dung lượng tệp", "26,95 MB", "2,83 MB", "Giảm 9,5 lần, tối ưu dung lượng APK"],
        ["Đầu vào Tensor", "[1, 224, 224, 3] float32", "[1, 224, 224, 3] float32", "Khớp 100% đường ống tiền xử lý"],
        ["Độ chính xác (60 ảnh thật)", "57 / 60 (95,0%)", "57 / 60 (95,0%)", "Không suy giảm độ chính xác"],
        ["Tỷ lệ đồng thuận nhãn", "Chuẩn đối chiếu", "60 / 60 (100%)", "Dự đoán khớp hoàn toàn 100%"],
    ], [4.0, 3.6, 3.6, 4.3])

    add_caption(doc, "Bảng 5.3: Quy ước bảng mã rung xúc giác phân biệt 9 mệnh giá VNĐ trên Android")
    add_table(doc, ["Mệnh giá", "Quy ước nhịp rung", "Mệnh giá", "Quy ước nhịp rung"], [
        ["1.000 VNĐ", "1 nhịp ngắn (110ms)", "50.000 VNĐ", "1 dài + 2 ngắn"],
        ["2.000 VNĐ", "2 nhịp ngắn", "100.000 VNĐ", "2 nhịp dài"],
        ["5.000 VNĐ", "3 nhịp ngắn", "200.000 VNĐ", "2 dài + 1 ngắn"],
        ["10.000 VNĐ", "1 nhịp dài (340ms)", "500.000 VNĐ", "3 nhịp dài"],
        ["20.000 VNĐ", "1 dài + 1 ngắn", "Chưa chắc chắn", "1 rung cảnh báo nhẹ (60ms)"],
    ], [3.3, 4.4, 3.3, 4.5])

    # CHƯƠNG 6
    add_chapter(doc, 6, "ĐẶC TẢ GIAO DIỆN HỆ THỐNG & KẾT QUẢ MÔ HÌNH AI")
    add_h2(doc, "6.1. So sánh Custom CNN, MobileNetV2 (+ Multi-View TTA) và MobileNetV2 TFLite")
    add_caption(doc, "Bảng 6.1: Tổng hợp đánh giá mô hình trên tập Test độc lập (499 ảnh), thực tế (317 ảnh) và bản nén di động")
    add_table(doc, ["Mô hình", "Accuracy (%)", "Macro F1 (%)", "Tốc độ / Kích thước", "Nền tảng triển khai"], [
        ["Custom CNN (4 Blocks)", "84,97%", "84,70%", "7,42 ms/ảnh (424.522 TS)", "Mô hình đối chứng"],
        ["MobileNetV2 (.keras / LiteRT 4-output 9,71 MB) + ROI-Aware TTA + OOD 2 tầng", "96,53% thực tế\n(92,79% Test gốc)", "92,91%", "~36–56 ms CPU / ~85 MB RAM", "Web, iPhone PWA & Render Cloud"],
        ["MobileNetV2 TFLite (.tflite)", "Khớp 100% (60/60)", "Bảo toàn", "2,83 MB (nhỏ hơn 9,5x)", "Android Offline APK"],
    ], [4.7, 2.4, 2.2, 3.6, 2.6])

    add_image(doc, "pipeline.jpg", "Hình 6.1: Sơ đồ kiến trúc đường ống xử lý AI (Pipeline Architecture)", 14.5)
    add_image(doc, "training_curves.png", "Hình 6.2: Đồ thị huấn luyện Accuracy và Loss (Custom CNN vs MobileNetV2)", 14.5)
    add_image(doc, "confusion_matrix.png", "Hình 6.3: Ma trận nhầm lẫn (Confusion Matrix) của MobileNetV2 trên tập Test", 12.0)
    add_image(doc, "edge_cases_gradcam.png", "Hình 6.4: Minh họa kiểm thử các trường hợp khó (Edge Cases) với Grad-CAM", 14.5)
    add_image(doc, "test_predictions.png", "Hình 6.5: Kết quả dự đoán của MobileNetV2 trên 10 lớp ảnh thật tập Test", 14.5)

    add_h2(doc, "6.2. Giao diện Web Minimalism & Swiss Style (WCAG AA), App iPhone PWA và App Android Offline")
    add_bullet(doc, "Web Máy tính VNĐ Vision AI (https://vnd-vision.ai): ", "Thiết kế theo chuẩn Minimalism & Swiss Style (nền sáng #F7F9FC/#FFFFFF, xanh chủ đạo #1E40AF Royal Blue và #15803D Service Green đạt tương phản WCAG AA >= 4.5:1 – 7.5:1, bộ phông trợ năng Lexend + Source Sans 3 + JetBrains Mono, skip-link, viền focus bàn phím 3px và vùng chạm >= 48px), chạy HTTPS nội bộ không hiện cảnh báo 'Không bảo mật'. Thanh điều hướng tinh gọn gồm Trang chủ (Hero + KPI + 3 bước sử dụng + tải nhanh NhanDienTienAI.apk), Nhận diện ảnh (Grad-CAM + Top 5 xác suất hiệu chỉnh OOD), Webcam thời gian thực, Mô hình AI và App iPhone.")
    add_bullet(doc, "App iPhone PWA (/Recognize/Mobile): ", "Màn hình tràn viền tối giản thích ứng tai thỏ/Dynamic Island, banner kết quả lớn đổi màu theo trạng thái, khung canh nét đứt màu xanh, khung xem trước ảnh đã chọn (#photoPreview), chấm xanh nhấp nháy kèm bộ đếm số khung đã quét và 6 nút lớn (Tự quét, Giọng đọc, Chọn ảnh, Quét ngay, Cài iPhone, Trang Web).")
    add_bullet(doc, "App Android Offline (NhanDienTienAI.apk): ", "Banner mệnh giá 36sp kèm gợi ý nhịp rung, chạm toàn màn hình camera để quét, 6 nút lớn (Tự quét, Giọng, Rung, Chọn ảnh, Đèn Flash, Mã rung).")

    # CHƯƠNG 7
    add_chapter(doc, 7, "THỬ NGHIỆM VÀ ĐÁNH GIÁ CHƯƠNG TRÌNH")
    add_h2(doc, "7.1. Cài đặt trên Visual Studio Code & Cấu hình tên miền HTTPS https://vnd-vision.ai")
    add_para(doc, "Toàn bộ dự án đặt tại D:\\DoAn2_NhanDienTien với cấu hình VS Code đầy đủ (.vscode/launch.json, tasks.json, settings.json). Sau khi chạy một lần script setup_domain.ps1 (ánh xạ vnd-vision.ai vào tệp hosts, tạo & tin cậy chứng chỉ SSL nội bộ WebApp/certs/vnd-vision-ai.pfx vào Windows Trusted Root, và chuyển tiếp cổng 443 -> 5051, 80 -> 5050 qua netsh portproxy), nhấn F5 trong VS Code sẽ tự khởi chạy đồng thời ASP.NET Core MVC (HTTPS 5051 + HTTP 5050), FastAPI AIService (cổng 8001) và tự mở trình duyệt thẳng vào https://vnd-vision.ai (cho phép bật Webcam trực tiếp và tự chuyển hướng mọi truy cập HTTP sang HTTPS).")

    add_h2(doc, "7.2. Biên dịch APK Android, mở HTTPS cho iPhone & Triển khai thực tế lên GitHub / Render.com")
    add_para(doc, "App Android được biên dịch thành công bằng Gradle + JDK 21 + Android SDK 35 tạo tệp D:\\DoAn2_NhanDienTien\\NhanDienTienAI.apk (36,8 MB). Toàn bộ mã nguồn và mô hình AI đã được quản lý phiên bản trên GitHub tại https://github.com/tisncute/DoAn2_VND-VISION-AI và triển khai trực tuyến 24/7 lên hạ tầng đám mây Render.com thông qua tệp Blueprint render.yaml tại địa chỉ chính thức https://vnd-vision-ai.onrender.com (bản iPhone trực tuyến: https://vnd-vision-ai.onrender.com/Recognize/Mobile; dịch vụ AI: https://vnd-vision-ai-engine.onrender.com/health). Đặc biệt, nhờ chuyển đổi lõi suy luận đám mây sang ai-edge-litert 4 đầu ra Float32 (server_mobilenetv2_full.tflite — 9,71 MB) kèm Grad-CAM giải tích, bộ nhớ RAM tiêu thụ trên container Linux giảm từ ~650 MB xuống ~85 MB, khắc phục triệt để lỗi tràn bộ nhớ 512 MB (HTTP 502 Bad Gateway) trên gói Cloud miễn phí.")

    add_h2(doc, "7.3. Kịch bản kiểm thử thực tế (Web, iPhone & Android)")
    add_caption(doc, "Bảng 7.1: Kiểm thử hệ thống Web & App iPhone PWA (TTA + OOD 2 tầng)")
    add_table(doc, ["ID", "Tên Test Case", "Thao tác kiểm thử", "Kết quả thực tế", "Đánh giá"], [
        ["TC01", "Tự khởi động & HTTPS vnd-vision.ai", "Chạy setup_domain.ps1 rồi nhấn F5 trong VS Code", "Tự bật AIService 8001 & mở thẳng https://vnd-vision.ai (SSL hợp lệ, bật được Webcam)", "Đạt"],
        ["TC02", "ROI-Aware TTA trên 317 ảnh thật", "Đánh giá toàn bộ 9 mệnh giá thật anh_cua_toi", "Đúng 306/317 (96,53%; 1k/5k/20k 100%), 0 lỗi OOD", "Đạt"],
        ["TC03", "Tờ 500k dọc nền xanh & 5k iPhone", "Chọn tờ 500k dọc trên LED xanh & quét 5k trên iPhone", "Nhận đúng 500.000đ (81,2%) & 5.000đ (77,5%–86,4%)", "Đạt"],
        ["TC04", "Chặn vật thể lạ & Khuôn mặt (OOD)", "Quay Laptop, túi nilon, bàn phím/sổ, ly nước, mặt Webcam", "Chặn 5/5 mẫu -> 'Không phải tiền', thanh xác suất #1 đồng bộ", "Đạt"],
        ["TC05", "Triển khai Cloud Render (85 MB RAM)", "Kiểm thử trực tiếp https://vnd-vision-ai.onrender.com trên iPhone (Safari & Zalo)", "HTTP 200 OK ổn định, LiteRT 4-output không bị lỗi tràn RAM 502", "Đạt"],
        ["TC06", "Cài PWA lên màn hình iPhone", "Mở link Render HTTPS bằng Safari -> Chia sẻ -> Thêm vào Màn hình chính", "Mở toàn màn hình không thanh địa chỉ, Camera không đơ khi đọc Web Audio", "Đạt"],
    ], [1.3, 3.3, 4.0, 5.3, 1.6])

    add_caption(doc, "Bảng 7.2: Kiểm thử mô hình TFLite & Ứng dụng Android Offline")
    add_table(doc, ["ID", "Tên Test Case", "Thao tác kiểm thử", "Kết quả thực tế", "Đánh giá"], [
        ["TC07", "Kiểm chứng lượng tử hóa TFLite", "Đối chiếu Keras vs TFLite trên 60 ảnh thật", "Khớp 60/60 (100%), dung lượng chỉ 2,83 MB", "Đạt"],
        ["TC08", "Đóng gói & kiểm tra APK", "Chạy gradlew assembleDebug & kiểm tra assets", "Build thành công NhanDienTienAI.apk, .tflite ở dạng không nén (STORED)", "Đạt"],
        ["TC09", "Quét Offline & Chạm màn hình", "Bật chế độ máy bay trên Android, chạm Camera", "Nhận diện nhanh offline, đọc tiếng Việt và rung đúng mệnh giá", "Đạt"],
        ["TC10", "Chọn ảnh thư viện & Đèn Flash", "Bấm 'Chọn ảnh' / 'Đèn Flash' / 'Mã rung'", "Tất cả thao tác hoạt động ổn định, thử rung từng mệnh giá chuẩn xác", "Đạt"],
    ], [1.3, 3.3, 4.0, 5.3, 1.6])

    add_h2(doc, "7.4. Đánh giá tổng thể")
    add_para(doc, "Hệ thống VNĐ Vision AI đã được kiểm thử thực tế xuyên suốt trên cả máy tính lẫn điện thoại iPhone và biên dịch hoàn chỉnh gói cài đặt Android Offline. Việc kết hợp ROI-Aware Multi-View TTA, Prototype-Calibrated Logit Fusion, Bộ lọc OOD 2 tầng (kèm hiệu chỉnh phân bố xác suất), Web Audio API và giao diện Minimalism & Swiss Style chuẩn trợ năng WCAG AA chạy HTTPS bảo mật tại https://vnd-vision.ai đã giải quyết trọn vẹn các sự cố thực tiễn, giúp sản phẩm đạt độ chính xác (96,53%), tính ổn định và khả năng tiếp cận cao, sẵn sàng trình diễn trước hội đồng.")

    # KẾT LUẬN
    add_chapter(doc, None, "KẾT LUẬN")

    add_h2(doc, "1. Kết quả đạt được")
    add_para(doc, "Sau quá trình nghiên cứu lý thuyết, thiết kế kiến trúc, cài đặt mã nguồn và kiểm thử thực tế trên nhiều thiết bị, Đồ án Cơ sở 02 với đề tài “Xây dựng hệ thống AI nhận diện mệnh giá tiền Việt Nam hỗ trợ người khiếm thị” (tên ứng dụng: VNĐ Vision AI) đã được xây dựng hoàn chỉnh. Khác với những mô hình chỉ dừng ở mức thử nghiệm trên sổ tay lập trình (Jupyter/Colab Notebook), đề tài đã giải quyết trọn vẹn bài toán từ huấn luyện học sâu, tối ưu suy luận thực tế cho đến triển khai đồng bộ trên cả ba nền tảng phổ biến gồm Web máy tính, Ứng dụng iPhone PWA và Ứng dụng Android chạy AI ngoại tuyến hoàn toàn.")
    add_para(doc, "Cụ thể, các kết quả nổi bật mà đề tài đã đạt được bao gồm:")
    add_bullet(doc, "Về lõi trí tuệ nhân tạo (MobileNetV2 + ROI-Aware TTA + Prototype Fusion + Dual-Layer OOD): ", "Kế thừa mô hình MobileNetV2 Transfer Learning đạt 92,79% độ chính xác (Macro F1: 92,91%) trên tập kiểm thử độc lập 499 ảnh, hệ thống đã được nâng cấp thêm kỹ thuật suy luận đa góc nhìn nhận biết vùng cắt (ROI-Aware Multi-View TTA) kết hợp dung hợp tâm cụm đa tỷ lệ (Prototype-Calibrated Logit Fusion). Cải tiến này vừa loại bỏ nhiễu nền màu (như tờ 500.000 VNĐ đặt dọc trên bàn phím LED xanh), vừa giữ trọn 4 góc con số mệnh giá khi quét Camera iPhone (nhận chính xác 100% tờ 5.000 VNĐ), nâng độ chính xác thực tế trên 317 ảnh tự chụp lên 96,53% (306/317) với 0 trường hợp tiền thật bị chặn nhầm. Đồng thời, Bộ lọc vật thể lạ 2 tầng (gap_layer 1280-D và dense_2 256-D kết hợp hiệu chỉnh phân bố xác suất) đã chặn sạch 5/5 tình huống vật thể lạ ngoài đời thực mà vẫn giữ tốc độ xử lý nhanh (~170–200 ms/ảnh trên CPU).")
    add_bullet(doc, "Về ứng dụng Web máy tính chuẩn trợ năng (ASP.NET Core 8 MVC + FastAPI): ", "Thiết kế hệ thống giao diện theo chuẩn Minimalism & Swiss Style sáng rõ, tương phản cao đạt chuẩn trợ năng WCAG AA cho người thị lực yếu (phông Lexend + Source Sans 3, màu #1E40AF / #15803D, skip-link, viền focus bàn phím 3px, vùng bấm >= 44–48px), bố cục tinh gọn 4 trang chính (Trang chủ, Nhận diện ảnh kèm Grad-CAM và giọng đọc gTTS, Webcam thời gian thực, Mô hình AI). Hệ thống tích hợp dịch vụ nền AiServiceLauncher tự bật FastAPI khi nhấn F5 trong Visual Studio Code, đồng thời hỗ trợ cấu hình tên miền HTTPS nội bộ https://vnd-vision.ai thông qua chứng chỉ SSL tin cậy (WebApp/certs/vnd-vision-ai.pfx), chuyển tiếp cổng 443 -> 5051 và cơ chế Kestrel dự phòng lắng nghe trực tiếp cổng 443/80, cho phép bật Webcam trực tiếp trên Chrome/Edge.")
    add_bullet(doc, "Về ứng dụng iPhone toàn màn hình (iOS Safari PWA): ", "Xây dựng trang chuyên biệt /Recognize/Mobile đạt chuẩn Progressive Web App (manifest.json, Service Worker, icon màn hình chính), kết nối bảo mật qua Cloudflare HTTPS Tunnel (start_iphone_https.ps1). Đề tài đã xử lý dứt điểm các rào cản đặc thù của iOS Safari thông qua Web Audio API (AudioContext) giúp phát tiếng Việt mà không làm đứng Camera sau, cắt chính xác vùng khung nét đứt màu xanh (ROI Cropping), bộ lọc ổn định 2 khung liên tiếp và khung xem trước ảnh tĩnh (#photoPreview) sắc nét.")
    add_bullet(doc, "Về ứng dụng Android chạy AI ngoại tuyến 100% (NhanDienTienAI.apk): ", "Lượng tử hóa thành công mô hình từ 26,95 MB (.keras) xuống chỉ còn 2,83 MB (.tflite — nhỏ hơn 9,5 lần) nhưng vẫn bảo toàn tỷ lệ đồng thuận nhãn 60/60 (100%). Ứng dụng Kotlin + Jetpack Compose + CameraX + LiteRT đã được biên dịch hoàn chỉnh thành tệp cài đặt NhanDienTienAI.apk, hoạt động hoàn toàn không cần kết nối Internet với chữ cỡ lớn 36sp, thao tác chạm toàn màn hình để quét, đọc tiếng Việt offline, đèn Flash và hệ thống mã rung xúc giác phân biệt rành mạch cả 9 mệnh giá tiền VNĐ.")
    add_bullet(doc, "Về khả năng đóng gói, tối ưu Cloud và triển khai trực tuyến 24/7: ", "Toàn bộ 10 kịch bản kiểm thử thực tế (TC01–TC10) xuyên suốt 3 nền tảng đều đạt kết quả Đạt. Mã nguồn được công bố trên GitHub (https://github.com/tisncute/DoAn2_VND-VISION-AI) và vận hành thực tế trên Render.com (https://vnd-vision-ai.onrender.com) với kiến trúc LiteRT 4 đầu ra Float32 kèm Grad-CAM giải tích chỉ tốn ~85 MB RAM, cho phép mọi thiết bị máy tính và iPhone truy cập trực tuyến 24/7 qua HTTPS cố định mà không cần bật máy chủ cục bộ.")

    add_h2(doc, "2. Ý nghĩa thực tiễn và bài học kinh nghiệm")
    add_para(doc, "Về mặt xã hội và ứng dụng thực tế, VNĐ Vision AI mang lại một công cụ trợ giúp thiết thực, hoàn toàn miễn phí và dễ tiếp cận cho người khiếm thị, người thị lực yếu cũng như người cao tuổi trong các giao dịch tiền mặt hằng ngày. Việc kết hợp song song phản hồi đa giác quan — thị giác tương phản cao, thính giác qua giọng đọc tiếng Việt rõ ràng và xúc giác qua bảng mã rung 9 mệnh giá trên điện thoại Android — giúp người dùng xác nhận mệnh giá tiền nhanh chóng, kín đáo và an toàn ngay cả ở môi trường ồn ào hoặc không có sóng mạng.")
    add_para(doc, "Về mặt chuyên môn kỹ thuật, quá trình thực hiện đồ án đã đem lại nhiều bài học kinh nghiệm quý giá về khoảng cách giữa mô hình nghiên cứu và sản phẩm vận hành ngoài đời thực. Một mô hình đạt độ chính xác cao trên tập dữ liệu kiểm thử vẫn có thể gặp thất bại nghiêm trọng trước vật thể lạ (Closed-Set Overconfidence), nhiễu màu bối cảnh xung quanh tờ tiền, chính sách bảo mật HTTPS/Camera của trình duyệt hay cơ chế quản lý luồng âm thanh/video khắt khe trên iOS Safari. Nhờ liên tục kiểm thử trực tiếp trên thiết bị thật và phân tích gốc rễ vấn đề, sinh viên đã rèn luyện được tư duy thiết kế hệ thống toàn diện (Full-Stack + AI Engineering + Mobile), biết cách kết hợp giải pháp học máy với kỹ thuật phần mềm để tạo ra sản phẩm hoàn thiện và đáng tin cậy.")

    add_h2(doc, "3. Hạn chế còn tồn tại")
    add_para(doc, "Bên cạnh những kết quả đạt được, hệ thống hiện tại vẫn còn một số giới hạn nhất định cần tiếp tục cải thiện trong các giai đoạn sau:")
    add_bullet(doc, "Phạm vi nhận diện từng tờ tiền đơn lẻ: ", "Do sử dụng kiến trúc phân loại ảnh (Image Classification), hệ thống hoạt động tối ưu nhất khi người dùng đưa từng tờ tiền đơn lẻ vào khung canh; chưa hỗ trợ đếm và cộng tổng đồng thời nhiều tờ tiền xếp chồng hoặc trải cùng lúc trong một khung hình.")
    add_bullet(doc, "Điều kiện ngoại cảnh khắc nghiệt: ", "Trong các tình huống tờ tiền bị gấp nát quá mức, bị che khuất phần lớn họa tiết đặc trưng, thiếu sáng trầm trọng hoặc bị lóa sáng gắt do bề mặt polymer phản quang mạnh, độ tin cậy có thể giảm xuống dưới ngưỡng 70% và yêu cầu người dùng điều chỉnh góc chụp lại.")
    add_bullet(doc, "Sự khác biệt tính năng giữa các nền tảng di động: ", "Ứng dụng iPhone PWA hiện vẫn cần kết nối mạng tới máy chủ qua HTTPS để chạy suy luận AI; trong khi đó, ứng dụng Android chạy hoàn toàn offline nhưng chưa tích hợp trực tiếp Bộ lọc OOD 2 tầng (1280-D + 256-D) vào bên trong tệp .tflite như phiên bản máy chủ.")

    add_h2(doc, "4. Hướng phát triển trong tương lai")
    add_para(doc, "Để nâng tầm VNĐ Vision AI thành một sản phẩm thương mại và cộng đồng hoàn chỉnh hơn nữa, đề tài định hướng các bước mở rộng tiếp theo như sau:")
    add_bullet(doc, "Phát hiện nhiều tờ tiền và cộng tổng tự động: ", "Tích hợp các mô hình phát hiện vật thể thời gian thực thế hệ mới (như YOLOv8/YOLO11 kết hợp phân loại mệnh giá) để khoanh vùng đồng thời nhiều tờ tiền trong khung hình, tự động tính tổng số tiền và đọc kết quả tổng hợp giúp người khiếm thị thuận tiện khi kiểm đếm tiền thối lại.")
    add_bullet(doc, "Nhúng Bộ lọc OOD 2 tầng vào TFLite và phát triển bản iOS Native Offline: ", "Xuất mô hình TensorFlow Lite đa đầu ra [gap_embedding, dense_embedding, probabilities] nhằm mang trọn vẹn sức mạnh lọc vật thể lạ OOD xuống ứng dụng Android Offline; đồng thời chuyển đổi sang định dạng CoreML để phát triển ứng dụng iOS Native bằng Swift chạy hoàn toàn không cần Internet khi có môi trường macOS/Xcode.")
    add_bullet(doc, "Mở rộng tập dữ liệu thực chiến và kiểm tra sơ bộ đặc điểm bảo an: ", "Thu thập bổ sung dữ liệu tiền cũ, nhăn, gập góc, chụp ngược sáng và nhiều loại nền phức tạp để tiếp tục tinh chỉnh mô hình; nghiên cứu bổ sung nhánh nhận diện các vùng bảo an cơ bản (cửa sổ trong suốt polymer, hình bóng chìm) hỗ trợ cảnh báo tiền nghi giả.")
    add_bullet(doc, "Tối ưu trợ năng toàn diện cho người khiếm thị: ", "Tích hợp điều khiển hoàn toàn bằng giọng nói tiếng Việt (Hands-free), tương thích sâu với trình đọc màn hình TalkBack (Android) và VoiceOver (iOS), cùng cơ chế tự động bật đèn Flash thông minh khi cảm biến ánh sáng phát hiện môi trường tối.")
    add_bullet(doc, "Triển khai đám mây quy mô lớn và học chủ động (Active Learning): ", "Đưa hệ thống lên hạ tầng đám mây (Render.com / Cloud Run) kèm tính năng cho phép người dùng tự nguyện gửi lại các ảnh khó nhận diện để đội ngũ phát triển gán nhãn và cải thiện mô hình định kỳ theo vòng đời MLOps.")

    # TÀI LIỆU THAM KHẢO
    add_chapter(doc, None, "TÀI LIỆU THAM KHẢO")
    for r in [
        "[1] Khoa Công nghệ Thông tin, Tài liệu Hướng dẫn Đồ án Cơ sở / Lập trình Web với ASP.NET Core. Cần Thơ: Trường Đại học Nam Cần Thơ, 2025.",
        "[2] Microsoft Learn, ASP.NET Core 8 MVC Official Documentation — https://learn.microsoft.com/aspnet/core/",
        "[3] M. Sandler et al., 'MobileNetV2: Inverted Residuals and Linear Bottlenecks', IEEE/CVF CVPR, 2018.",
        "[4] R. R. Selvaraju et al., 'Grad-CAM: Visual Explanations from Deep Networks via Gradient-based Localization', ICCV, 2017.",
        "[5] K. Lee et al., 'A Simple Unified Framework for Detecting Out-of-Distribution Samples and Adversarial Attacks', NeurIPS, 2018.",
        "[6] Google AI Edge LiteRT (TensorFlow Lite) & Android CameraX / Jetpack Compose — https://developer.android.com/",
        "[7] MDN Web Docs, Progressive Web Apps (PWA) & Web Audio API — https://developer.mozilla.org/",
        "[8] Kaggle Datasets: nguyentrongdai/vietnamese-currency & maitrc/vietnamese-currency-dataset.",
    ]:
        add_para(doc, r, space_after=5, first_line_indent=0)

    # PHỤ LỤC
    add_chapter(doc, None, "PHỤ LỤC: HƯỚNG DẪN CHẠY VS CODE, TÊN MIỀN VND-VISION.AI, IPHONE PWA & APK")
    add_h2(doc, "1. Cấu hình tên miền HTTPS https://vnd-vision.ai & Khởi chạy trên Visual Studio Code")
    add_bullet(doc, "Bước 1 (Thiết lập HTTPS cục bộ 1 lần): ", "Chạy tệp setup_domain.bat (hoặc mở PowerShell tại D:\\DoAn2_NhanDienTien chạy .\\setup_domain.ps1, chọn Yes ở hộp thoại UAC) để ánh xạ vnd-vision.ai, tạo & tin cậy chứng chỉ SSL nội bộ, bật dịch vụ iphlpsvc và chuyển tiếp cổng 443 -> 5051, 80 -> 5050.")
    add_bullet(doc, "Bước 2: ", "Mở Visual Studio Code -> File -> Open Folder -> chọn D:\\DoAn2_NhanDienTien; đảm bảo thư mục models/ có đủ 4 tệp server_mobilenetv2_full.tflite, best_mobilenetv2_currency.keras, money_prototypes.npz và currency_mobilenetv2.tflite.")
    add_bullet(doc, "Bước 3: ", "Nhấn F5 (WebApp tự bật AIService ngầm ở cổng 8001). Trình duyệt tự mở tại https://vnd-vision.ai — không còn cảnh báo 'Không bảo mật' và bật Webcam trực tiếp ngay trên tên miền này.")

    add_h2(doc, "2. Truy cập Web Demo trực tuyến 24/7 (Render.com) & Cài đặt App trên iPhone (iOS PWA)")
    add_bullet(doc, "Kho mã nguồn GitHub: ", "https://github.com/tisncute/DoAn2_VND-VISION-AI")
    add_bullet(doc, "Trang Web Demo trực tuyến (Máy tính & Webcam): ", "https://vnd-vision-ai.onrender.com")
    add_bullet(doc, "Cài đặt cố định trên iPhone (không cần bật laptop): ", "Mở https://vnd-vision-ai.onrender.com/Recognize/Mobile bằng Safari trên iPhone -> bấm biểu tượng Chia sẻ -> 'Thêm vào Màn hình chính' -> bấm 'Thêm', sau đó mở icon 'VNĐ Vision AI' và bấm 'BẮT ĐẦU QUÉT'. (Khi chạy mạng nội bộ không qua Cloud cũng có thể dùng .\\start_iphone_https.ps1).")

    add_h2(doc, "3. Cài đặt Ứng dụng Android Offline (NhanDienTienAI.apk)")
    add_bullet(doc, "Bước 1: ", "Chép tệp D:\\DoAn2_NhanDienTien\\NhanDienTienAI.apk vào điện thoại Android (8.0 trở lên) hoặc tải trực tiếp từ nút 'Tải APK Android' trên Trang chủ Web.")
    add_bullet(doc, "Bước 2: ", "Mở tệp APK, cho phép cài đặt và cấp quyền Camera. Ứng dụng hoạt động ngoại tuyến hoàn toàn.")

    doc.save(OUT_DOCX)
    print("SAVED_FINAL_REPORT:", OUT_DOCX)


if __name__ == "__main__":
    create_report()
