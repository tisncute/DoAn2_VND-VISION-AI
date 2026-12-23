# -*- coding: utf-8 -*-
"""
Script tạo Báo cáo ĐỒ ÁN CƠ SỞ 02 tuân thủ nghiêm ngặt 100% Quyết định số 309/QĐ-ĐHNCT
ngày 08/12/2016 của Hiệu trưởng Trường Đại học Nam Cần Thơ.

Các quy chuẩn định dạng được áp dụng chính xác theo QĐ 309/QĐ-ĐHNCT:
- Khổ giấy A4 (21 x 29,7 cm); Lề trái 3,5 cm, Lề phải 2,0 cm, Lề trên 2,5 cm, Lề dưới 2,5 cm;
  Header 1,0 cm, Footer 1,0 cm (không ghi tên đề tài/sinh viên/CBHD ở header/footer).
- Kiểu chữ Times New Roman, màu đen thống nhất, cỡ chữ nội dung 13 pt, thụt đầu dòng đoạn văn 1,0 cm,
  cách dòng nội dung 1,2 (riêng Tài liệu tham khảo, Bảng, Hình, Phụ lục, Ghi chú nguồn cách dòng 1,0),
  Paragraph Spacing: Before 6 pt, After 0 pt.
- Trang bìa chính (có Logo DNC) & Trang phụ bìa: khung viền trang, không tính số trang,
  Trường/Khoa cỡ 14 đậm, Tác giả/MSSV cỡ 14 đậm, Tên đề tài cỡ 20 đậm, Đồ án/Ngành/Mã ngành cỡ 14 đậm,
  Cán bộ hướng dẫn (bìa phụ) cỡ 13 đậm, Tháng - Năm cỡ 13 thường.
- Phần đầu đánh số La-mã thường (i, ii, iii...) cỡ 13 giữa trang: Lời cảm tạ -> Trang cam kết ->
  Nhận xét của cán bộ hướng dẫn -> Mục lục (tối đa mục cấp 2, có số trang thực, Phụ lục không ghi chi tiết) ->
  Danh sách bảng -> Danh sách hình -> Danh mục từ viết tắt.
- Nội dung chính đánh số Á-rập (1, 2, 3...) cỡ 13 giữa trang từ Chương 1 đến Phụ lục:
  + Chương: trang mới, CHƯƠNG X / TÊN CHƯƠNG viết hoa, in đậm, cỡ 14, canh giữa, không dấu chấm/hai chấm.
  + Mục cấp 1 (1.1 TÊN MỤC): sát lề trái, chữ hoa, in đậm, cỡ 13, không dấu chấm sau số hay cuối dòng.
  + Mục cấp 2 (1.1.1 Tên mục): cách lề trái 1,0 cm, chữ thường, in đậm, cỡ 13, không dấu chấm cuối dòng.
  + Mục cấp 3 (1.1.1.1 Tên mục): cách lề trái 1,0 cm, chữ thường, in đậm, cỡ 13 (không đưa vào Mục lục).
  + Bảng: tên bảng đặt phía trên bảng, canh trái, chữ thường cỡ 13; số liệu canh phải, dấu phẩy thập phân.
  + Hình: inline with text, canh giữa, không khung viền ảnh; tên hình phía dưới hình, canh giữa, chữ thường cỡ 13.
  + Nguồn trích dẫn dưới bảng/hình: canh giữa, in nghiêng, cỡ 11, cách dòng 1,0.
  + Công thức: đánh số (2.1), (2.2)... sát lề phải kèm giải thích ký hiệu ngay bên dưới.
  + Trích dẫn & Tài liệu tham khảo: kiểu Tác giả (năm), xếp riêng Tiếng Việt (ABC theo tên) & Tiếng Anh (ABC theo họ),
    cách dòng 1,0, dòng thứ 2 trở đi lùi vào 1,0 cm (hanging indent).
"""
import io
import os
import subprocess
from PIL import Image as PILImage
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

ROOT = r"D:\DoAn2_NhanDienTien"
IMG_DIR = os.path.join(ROOT, "WebApp", "wwwroot", "images", "model")
REPORT_DIR = os.path.join(ROOT, "FileBaiBaoCao") if os.path.isdir(os.path.join(ROOT, "FileBaiBaoCao")) else ROOT
OUT_DOCX = os.path.join(REPORT_DIR, "LeDuongHuynhTin_222908_DH23TIN09_DoAn2_NhanDienTienAI.docx")
BLACK = RGBColor(0, 0, 0)
CONTENT_WIDTH_CM = 15.5  # 21,0 - 3,5 - 2,0 = 15,5 cm

_BM_COUNTER = 1
_TOC_ITEMS = []     # (level, display_text, bm_name)  level: 0=front/back, 1=chapter, 2=h1(1.1), 3=h2(1.1.1)
_TABLE_ITEMS = []   # (caption_text, bm_name)
_FIGURE_ITEMS = []  # (caption_text, bm_name)


def _next_bm(prefix="bm"):
    global _BM_COUNTER
    name = f"_{prefix}_{_BM_COUNTER}"
    _BM_COUNTER += 1
    return name


# ================= XML & FORMAT HELPERS =================
def set_run_font(run, size=13, bold=False, italic=False, color=BLACK, name="Times New Roman"):
    run.font.name = name
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.rFonts
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for k in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(k), name)
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color if color is not None else BLACK


def add_run_with_latin(p, text, size=13, bold=False, italic=False):
    """Hỗ trợ cú pháp *thuật ngữ nước ngoài* để tự động in nghiêng theo Mục 1.2.3 QĐ 309."""
    clean_text = text.replace("`", "")
    parts = clean_text.split("*")
    for idx, seg in enumerate(parts):
        if not seg:
            continue
        is_it = italic or (idx % 2 == 1)
        r = p.add_run(seg)
        set_run_font(r, size=size, bold=bold, italic=is_it)


def attach_bookmark(paragraph, bm_name):
    bm_id = str(abs(hash(bm_name)) % 10000000)
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), bm_id)
    start.set(qn("w:name"), bm_name)
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), bm_id)
    paragraph._p.insert(0, start)
    paragraph._p.append(end)
    return bm_name


def append_pageref_field(paragraph, bm_name, size=13, bold=False):
    """Chèn trường PAGEREF chuẩn Word để tự động điền số trang thực xác thực."""
    for fld_type, instr, txt in [
        ("begin", None, None),
        (None, f" PAGEREF {bm_name} \\h ", None),
        ("separate", None, None),
        (None, None, "1"),
        ("end", None, None),
    ]:
        run = paragraph.add_run()
        set_run_font(run, size=size, bold=bold)
        if fld_type:
            fc = OxmlElement("w:fldChar")
            fc.set(qn("w:fldCharType"), fld_type)
            if fld_type == "begin":
                fc.set(qn("w:dirty"), "true")
            run._r.append(fc)
        elif instr:
            it = OxmlElement("w:instrText")
            it.set(qn("xml:space"), "preserve")
            it.text = instr
            run._r.append(it)
        elif txt:
            run.text = txt


def config_a4_309(sec, with_cover_border=False):
    """Mục 1.2.1 QĐ 309: A4 (21 x 29,7 cm); Trái 3,5 cm; Phải 2,0 cm; Trên 2,5 cm; Dưới 2,5 cm; Header/Footer 1,0 cm."""
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.left_margin = Cm(3.5)
    sec.right_margin = Cm(2.0)
    sec.top_margin = Cm(2.5)
    sec.bottom_margin = Cm(2.5)
    sec.header_distance = Cm(1.0)
    sec.footer_distance = Cm(1.0)
    sec.header.is_linked_to_previous = False
    sec.footer.is_linked_to_previous = False

    for old in sec._sectPr.findall(qn("w:pgBorders")):
        sec._sectPr.remove(old)

    if with_cover_border:
        sec._sectPr.append(parse_xml(
            f'<w:pgBorders {nsdecls("w")} w:offsetFrom="text">'
            f'<w:top w:val="twistedLines1" w:sz="18" w:space="12" w:color="000000"/>'
            f'<w:left w:val="twistedLines1" w:sz="18" w:space="12" w:color="000000"/>'
            f'<w:bottom w:val="twistedLines1" w:sz="18" w:space="12" w:color="000000"/>'
            f'<w:right w:val="twistedLines1" w:sz="18" w:space="12" w:color="000000"/>'
            f'</w:pgBorders>'
        ))


def add_page_number_309(section, fmt="decimal", start=1):
    """Mục 1.2.4.4 QĐ 309: Đánh số ở giữa trang và cỡ số 13 (La-mã thường i, ii... hoặc Á-rập 1, 2...)."""
    for old in section._sectPr.findall(qn("w:pgNumType")):
        section._sectPr.remove(old)
    pgNumType = OxmlElement("w:pgNumType")
    pgNumType.set(qn("w:fmt"), fmt)
    if start is not None:
        pgNumType.set(qn("w:start"), str(start))
    section._sectPr.append(pgNumType)

    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    for tag, attrs, text in [
        ("w:fldChar", {qn("w:fldCharType"): "begin"}, None),
        ("w:instrText", {qn("xml:space"): "preserve"}, " PAGE "),
        ("w:fldChar", {qn("w:fldCharType"): "separate"}, None),
        ("w:fldChar", {qn("w:fldCharType"): "end"}, None),
    ]:
        run = p.add_run()
        set_run_font(run, size=13)
        el = OxmlElement(tag)
        for k, v in attrs.items():
            el.set(k, v)
        if text:
            el.text = text
        run._r.append(el)


def set_table_borders_309(table, color="000000", sz="4"):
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


def set_cell_margins(cell, top=65, bottom=65, left=95, right=95):
    cell._tc.get_or_add_tcPr().append(parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/><w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/><w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tcMar>'
    ))


def set_cell_bg(cell, hex_color):
    cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>'))


def set_row_cant_split(row, is_header=False):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))
    if is_header:
        trPr.append(OxmlElement("w:tblHeader"))


def add_bottom_border_para(p):
    p._p.get_or_add_pPr().append(parse_xml(
        f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="6" w:space="2" w:color="000000"/></w:pBdr>'
    ))


# ================= HEADING & PARAGRAPH BUILDERS (QĐ 309) =================
def add_front_heading(doc, title, page_break=True, in_toc=False):
    """Tiêu đề các trang phần đầu & Tài liệu tham khảo / Phụ lục: Chữ in hoa, cỡ chữ 14, in đậm, đặt giữa dòng."""
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.2
    p.paragraph_format.keep_with_next = True
    set_run_font(p.add_run(title.upper()), size=14, bold=True)
    if in_toc:
        bm = attach_bookmark(p, _next_bm("sec"))
        _TOC_ITEMS.append((1, title.upper(), bm))
    return p


def add_chapter_309(doc, chap_num, title, page_break=True):
    """Mục 1.2.4.1 QĐ 309: Mỗi chương bắt đầu trang mới. Tên chương dưới chữ CHƯƠNG X.
    Viết hoa, in đậm, cỡ chữ 14, số Á-rập, đặt giữa, KHÔNG dấu chấm hoặc dấu hai chấm."""
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.2
    p.paragraph_format.keep_with_next = True
    clean_title = title.strip().rstrip(".:").upper()
    set_run_font(p.add_run(f"CHƯƠNG {chap_num}\n"), size=14, bold=True)
    set_run_font(p.add_run(clean_title), size=14, bold=True)
    bm = attach_bookmark(p, _next_bm("chap"))
    _TOC_ITEMS.append((1, f"Chương {chap_num}: {clean_title}", bm))
    return p


def add_sec_level1(doc, num_str, title):
    """Mục 1.2.4.2 QĐ 309 — Mục cấp 1: '1.1 MỤC CẤP 1'
    Số Á-rập sát lề trái, CHỮ HOA, IN ĐẬM, cỡ 13, không dấu chấm sau số và không dấu chấm/hai chấm cuối dòng."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.left_indent = Cm(0)
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.2
    p.paragraph_format.keep_with_next = True
    num_clean = num_str.strip().rstrip(".")
    title_clean = title.strip().rstrip(".:")
    set_run_font(p.add_run(f"{num_clean} {title_clean.upper()}"), size=13, bold=True)
    bm = attach_bookmark(p, _next_bm("h1"))
    _TOC_ITEMS.append((2, f"{num_clean} {title_clean}", bm))
    return p


def add_sec_level2(doc, num_str, title):
    """Mục 1.2.4.2 QĐ 309 — Mục cấp 2: '1.1.1 Mục cấp 2'
    Cách lề trái 1,0 cm, chữ thường, IN ĐẬM (không nghiêng), cỡ 13, không dấu chấm/hai chấm."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.left_indent = Cm(1.0)
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.2
    p.paragraph_format.keep_with_next = True
    num_clean = num_str.strip().rstrip(".")
    title_clean = title.strip().rstrip(".:")
    set_run_font(p.add_run(f"{num_clean} {title_clean}"), size=13, bold=True, italic=False)
    bm = attach_bookmark(p, _next_bm("h2"))
    _TOC_ITEMS.append((3, f"{num_clean} {title_clean}", bm))
    return p


def add_sec_level3(doc, num_str, title):
    """Mục 1.2.4.2 QĐ 309 — Mục cấp 3: '1.1.1.1 Mục cấp 3'
    Cách lề trái 1,0 cm, chữ thường, in đậm, cỡ 13 (KHÔNG đưa vào Mục lục theo Mục 2.6 QĐ 309)."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.left_indent = Cm(1.0)
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.2
    p.paragraph_format.keep_with_next = True
    num_clean = num_str.strip().rstrip(".")
    title_clean = title.strip().rstrip(".:")
    set_run_font(p.add_run(f"{num_clean} {title_clean}"), size=13, bold=True, italic=False)
    return p


def add_para(doc, text, bold_prefix=None, align=WD_ALIGN_PARAGRAPH.JUSTIFY, indent_cm=1.0, line_spacing=1.2, space_before=6):
    """Mục 1.2.2 QĐ 309: Cỡ chữ 13, thụt đầu dòng 1,0 cm, cách dòng 1,2, Before 6 pt, After 0 pt."""
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.line_spacing = line_spacing
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(0)
    if indent_cm and align == WD_ALIGN_PARAGRAPH.JUSTIFY:
        p.paragraph_format.first_line_indent = Cm(indent_cm)
    if bold_prefix:
        set_run_font(p.add_run(bold_prefix), size=13, bold=True)
    add_run_with_latin(p, text, size=13)
    return p


def add_dash_item(doc, bold_prefix, text, line_spacing=1.2):
    """Mục 1.2.4.3 QĐ 309: Đoạn liệt kê dùng dấu gạch ngang (-), cách lề 1,0 cm, cỡ chữ 13."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = line_spacing
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.first_line_indent = Cm(1.0)
    set_run_font(p.add_run("- "), size=13)
    if bold_prefix:
        set_run_font(p.add_run(bold_prefix), size=13, bold=True)
    add_run_with_latin(p, text, size=13)
    return p


def add_formula_309(doc, formula_text, eq_num_str):
    """Mục 1.2.5 QĐ 309: Công thức thống nhất, đánh số trong ngoặc đơn đặt bên phía lề phải."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.line_spacing = 1.2
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.tab_stops.add_tab_stop(Cm(7.75), WD_TAB_ALIGNMENT.CENTER)
    p.paragraph_format.tab_stops.add_tab_stop(Cm(CONTENT_WIDTH_CM), WD_TAB_ALIGNMENT.RIGHT)
    set_run_font(p.add_run("\t" + formula_text), size=13, italic=True)
    set_run_font(p.add_run(f"\t({eq_num_str})"), size=13)
    return p


def add_source_note(doc, source_text):
    """Mục 1.2.5 QĐ 309: Nguồn trích dẫn đặt ở phía dưới bảng, hình, canh giữa, in nghiêng, cỡ chữ 11, cách dòng 1,0."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(0)
    set_run_font(p.add_run(f"Nguồn: {source_text}"), size=11, italic=True)
    return p


def add_table_309(doc, table_num, title, headers, rows, widths_cm, col_aligns=None, source=None, track_in_list=True):
    """Mục 1.2.5 QĐ 309:
    - Tên bảng: chữ thường, cỡ chữ 13, đặt ở phía trên bảng, canh trái ('Bảng X.Y Tên bảng'), cách dòng 1,0.
    - Trong bảng: cách dòng 1,0, cỡ chữ 12, cột số liệu canh phải, không cắt ngang dòng.
    """
    full_caption = f"Bảng {table_num} {title.strip().rstrip('.')}"
    cp = doc.add_paragraph()
    cp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    cp.paragraph_format.first_line_indent = Cm(0)
    cp.paragraph_format.space_before = Pt(6)
    cp.paragraph_format.space_after = Pt(3)
    cp.paragraph_format.line_spacing = 1.0
    cp.paragraph_format.keep_with_next = True
    set_run_font(cp.add_run(full_caption), size=13, bold=False, italic=False)
    if track_in_list:
        bm = attach_bookmark(cp, _next_bm("tbl"))
        _TABLE_ITEMS.append((full_caption, bm))

    tbl = doc.add_table(rows=1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders_309(tbl, color="000000", sz="4")

    hdr_row = tbl.rows[0]
    set_row_cant_split(hdr_row, is_header=True)
    for i, h in enumerate(headers):
        c = hdr_row.cells[i]
        c.text = ""
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        set_run_font(p.add_run(h), size=12, bold=True)
        set_cell_bg(c, "F2F2F2")
        set_cell_margins(c, 60, 60, 85, 85)
        c.width = Cm(widths_cm[i])
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    for rdata in rows:
        row = tbl.add_row()
        set_row_cant_split(row, is_header=False)
        for i, val in enumerate(rdata):
            c = row.cells[i]
            c.text = ""
            p = c.paragraphs[0]
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            if col_aligns and i < len(col_aligns):
                p.alignment = col_aligns[i]
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            add_run_with_latin(p, str(val), size=12)
            set_cell_margins(c, 55, 55, 85, 85)
            c.width = Cm(widths_cm[i])
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    if source:
        add_source_note(doc, source)
    return tbl


def add_figure_309(doc, fig_num, title, filename, width_cm=14.5, source=None):
    """Mục 1.2.5 QĐ 309:
    - Hình để ở chế độ inline with text, canh giữa, không làm khung cho hình, cách dòng 1,0.
    - Tên hình: chữ thường, cỡ chữ 13, đặt ở phía dưới hình, canh giữa ('Hình X.Y Tên hình').
    """
    full = os.path.join(IMG_DIR, filename)
    if not os.path.isfile(full):
        return
    buf = io.BytesIO()
    with PILImage.open(full) as im:
        im.convert("RGB").save(buf, format="PNG")
    buf.seek(0)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(buf, width=Cm(width_cm))

    full_caption = f"Hình {fig_num} {title.strip().rstrip('.')}"
    cp = doc.add_paragraph()
    cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cp.paragraph_format.line_spacing = 1.0
    cp.paragraph_format.space_before = Pt(2)
    cp.paragraph_format.space_after = Pt(0)
    if source:
        cp.paragraph_format.keep_with_next = True
    set_run_font(cp.add_run(full_caption), size=13, bold=False, italic=False)
    bm = attach_bookmark(cp, _next_bm("fig"))
    _FIGURE_ITEMS.append((full_caption, bm))

    if source:
        add_source_note(doc, source)


# ================= TRANG BÌA CHÍNH & TRANG PHỤ BÌA (MỤC 2.1 & 2.2 QĐ 309) =================
def build_cover_309(doc, is_subcover=False):
    """
    Mục 2.1 (Trang bìa chính) & Mục 2.2 (Trang phụ bìa) — trang 8 & 9 QĐ 309/QĐ-ĐHNCT:
    - TRƯỜNG ĐẠI HỌC NAM CẦN THƠ / KHOA CÔNG NGHỆ THÔNG TIN: cỡ chữ 14, in đậm.
    - Logo DNC chính giữa (trên Trang bìa chính).
    - HỌ TÊN TÁC GIẢ (bìa phụ có thêm MSSV, LỚP): cỡ chữ 14, in đậm.
    - TÊN ĐỀ TÀI: cỡ chữ 20, in đậm.
    - ĐỒ ÁN CƠ SỞ 02 / Ngành / Mã số ngành: cỡ chữ 14, in đậm.
    - CÁN BỘ HƯỚNG DẪN / HỌ TÊN CÁN BỘ HƯỚNG DẪN (bìa phụ): cỡ chữ 13, in đậm.
    - Tháng - Năm: cỡ chữ 13, chữ thường.
    """
    p_top = doc.add_paragraph()
    p_top.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_top.paragraph_format.line_spacing = 1.3
    p_top.paragraph_format.space_before = Pt(6)
    p_top.paragraph_format.space_after = Pt(0)
    set_run_font(p_top.add_run("TRƯỜNG ĐẠI HỌC NAM CẦN THƠ\n"), size=14, bold=True)
    set_run_font(p_top.add_run("KHOA CÔNG NGHỆ THÔNG TIN"), size=14, bold=True)

    logo_path = os.path.join(IMG_DIR, "dnc_logo.png")
    if not is_subcover and os.path.isfile(logo_path):
        p_logo = doc.add_paragraph()
        p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_logo.paragraph_format.space_before = Pt(18)
        p_logo.paragraph_format.space_after = Pt(18)
        p_logo.paragraph_format.line_spacing = 1.0
        p_logo.add_run().add_picture(logo_path, width=Cm(3.1))
    else:
        p_sp = doc.add_paragraph()
        p_sp.paragraph_format.space_before = Pt(36)
        p_sp.paragraph_format.space_after = Pt(12)

    p_auth = doc.add_paragraph()
    p_auth.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_auth.paragraph_format.line_spacing = 1.35
    p_auth.paragraph_format.space_before = Pt(12)
    p_auth.paragraph_format.space_after = Pt(0)
    set_run_font(p_auth.add_run("LÊ DƯƠNG HUỲNH TÍN"), size=14, bold=True)
    if is_subcover:
        set_run_font(p_auth.add_run("\nMSSV: 222908\nLỚP: DH23TIN09"), size=14, bold=True)

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.line_spacing = 1.3
    p_title.paragraph_format.space_before = Pt(42 if not is_subcover else 34)
    p_title.paragraph_format.space_after = Pt(0)
    set_run_font(
        p_title.add_run("XÂY DỰNG HỆ THỐNG AI NHẬN DIỆN\nMỆNH GIÁ TIỀN VIỆT NAM\nHỖ TRỢ NGƯỜI KHIẾM THỊ"),
        size=20, bold=True
    )

    p_deg = doc.add_paragraph()
    p_deg.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_deg.paragraph_format.line_spacing = 1.35
    p_deg.paragraph_format.space_before = Pt(42 if not is_subcover else 30)
    p_deg.paragraph_format.space_after = Pt(0)
    set_run_font(p_deg.add_run("ĐỒ ÁN CƠ SỞ 02\n"), size=14, bold=True)
    if is_subcover:
        set_run_font(p_deg.add_run("NGÀNH: CÔNG NGHỆ THÔNG TIN\n"), size=14, bold=True)
    else:
        set_run_font(p_deg.add_run("Ngành: Công nghệ thông tin\n"), size=14, bold=True)
    set_run_font(p_deg.add_run("Mã số ngành: 7480201"), size=14, bold=True)

    if is_subcover:
        p_adv = doc.add_paragraph()
        p_adv.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_adv.paragraph_format.line_spacing = 1.35
        p_adv.paragraph_format.space_before = Pt(28)
        p_adv.paragraph_format.space_after = Pt(0)
        set_run_font(p_adv.add_run("CÁN BỘ HƯỚNG DẪN\n"), size=13, bold=True)
        set_run_font(p_adv.add_run("TRẦN VĂN THIỆN"), size=13, bold=True)

    p_date = doc.add_paragraph()
    p_date.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_date.paragraph_format.line_spacing = 1.2
    p_date.paragraph_format.space_before = Pt(76 if not is_subcover else 36)
    p_date.paragraph_format.space_after = Pt(0)
    set_run_font(p_date.add_run("Tháng 12 - 2026"), size=13, bold=False)


def populate_index_entries(container_paragraphs, entries, is_toc=False):
    """Điền danh sách dòng Mục lục / Danh sách bảng / Danh sách hình kèm chấm dẫn & số trang PAGEREF."""
    anchor = container_paragraphs[-1]
    parent = anchor._p.getparent()
    insert_idx = parent.index(anchor._p) + 1

    for item in entries:
        if is_toc:
            lvl, label, bm = item
            is_bold = (lvl == 1)
            left_cm = 0.0 if lvl in (1, 2) else 0.6
        else:
            label, bm = item
            is_bold = False
            left_cm = 0.0

        p = anchor._parent.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.left_indent = Cm(left_cm)
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.line_spacing = 1.2
        p.paragraph_format.space_before = Pt(4 if is_bold else 2)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.tab_stops.add_tab_stop(Cm(CONTENT_WIDTH_CM), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)

        set_run_font(p.add_run(label + "\t"), size=13, bold=is_bold)
        append_pageref_field(p, bm, size=13, bold=is_bold)

        # Di chuyển đoạn vừa tạo về đúng vị trí trang Mục lục / Danh sách bảng / Danh sách hình
        parent.remove(p._p)
        parent.insert(insert_idx, p._p)
        insert_idx += 1


def add_trang_header_line(doc):
    """Dòng chữ 'Trang' in nghiêng canh phải kèm gạch chân ngang theo đúng mẫu mục 2.6, 2.7, 2.8 trang 12 QĐ 309."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.0
    set_run_font(p.add_run("Trang"), size=13, italic=True)
    add_bottom_border_para(p)
    return p


def add_reference_item(doc, prefix_plain, italic_title, suffix_plain):
    """Mục 1.2.2, 1.2.7 & 2.11 QĐ 309: Cách dòng 1,0; cỡ chữ 13; dòng thứ 2 lùi vào 1,0 cm so với dòng thứ nhất."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.left_indent = Cm(1.0)
    p.paragraph_format.first_line_indent = Cm(-1.0)
    if prefix_plain:
        set_run_font(p.add_run(prefix_plain), size=13)
    if italic_title:
        set_run_font(p.add_run(italic_title), size=13, italic=True)
    if suffix_plain:
        set_run_font(p.add_run(suffix_plain), size=13)
    return p


# ================= XÂY DỰNG TOÀN BỘ BÁO CÁO =================
def create_report():
    global _BM_COUNTER, _TOC_ITEMS, _TABLE_ITEMS, _FIGURE_ITEMS
    _BM_COUNTER = 1
    _TOC_ITEMS = []
    _TABLE_ITEMS = []
    _FIGURE_ITEMS = []

    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    rPr = normal._element.get_or_add_rPr()
    rFonts = rPr.rFonts
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for k in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(k), "Times New Roman")
    normal.font.size = Pt(13)
    normal.font.color.rgb = BLACK

    # ------------------------------------------------------------------
    # PHẦN 1: TRANG BÌA CHÍNH & TRANG PHỤ BÌA (Không tính số trang — Mục 1.1, 2.1, 2.2)
    # ------------------------------------------------------------------
    sec0 = doc.sections[0]
    config_a4_309(sec0, with_cover_border=True)
    build_cover_309(doc, is_subcover=False)
    doc.add_page_break()
    build_cover_309(doc, is_subcover=True)

    # ------------------------------------------------------------------
    # PHẦN 2: CÁC TRANG ĐẦU ĐÁNH SỐ LA-MÃ CHỮ THƯỜNG (i, ii, iii... — Mục 1.1, 1.2.4.4)
    # ------------------------------------------------------------------
    sec1 = doc.add_section()
    config_a4_309(sec1, with_cover_border=False)
    add_page_number_309(sec1, fmt="lowerRoman", start=1)

    # TT 3: LỜI CẢM TẠ (Mục 2.4 — trang 11)
    add_front_heading(doc, "LỜI CẢM TẠ", page_break=False)
    add_para(doc, "Trong suốt quá trình học tập và thực hiện Đồ án cơ sở 02 tại Khoa Công nghệ thông tin, Trường Đại học Nam Cần Thơ, tôi đã nhận được sự giảng dạy tận tình cùng nhiều kiến thức chuyên môn quý báu từ quý Thầy Cô trong Khoa về Phát triển ứng dụng Web, Lập trình thiết bị di động, Xử lý ảnh và Trí tuệ nhân tạo.")
    add_para(doc, "Tôi xin bày tỏ lòng biết ơn sâu sắc đến Thầy Trần Văn Thiện đã trực tiếp định hướng đề tài mang ý nghĩa nhân văn thiết thực đối với cộng đồng người khiếm thị, đồng thời tận tình góp ý chuyên môn giúp tôi hoàn thiện hệ thống từ mô hình học sâu đến các ứng dụng vận hành thực tế trên máy tính, điện thoại iPhone và điện thoại Android.")
    add_para(doc, "Do thời gian và kinh nghiệm thực tiễn còn nhất định, báo cáo khó tránh khỏi những thiếu sót. Tôi rất mong nhận được sự chỉ dẫn và góp ý của quý Thầy Cô để đề tài ngày càng hoàn thiện hơn. Tôi xin chân thành cảm ơn!")
    p_date1 = add_para(doc, "Cần Thơ, ngày ... tháng 12 năm 2026", align=WD_ALIGN_PARAGRAPH.RIGHT, indent_cm=0)
    for r in p_date1.runs:
        r.font.italic = True
    p_sign1 = add_para(doc, "Người thực hiện\n\n\nLê Dương Huỳnh Tín", align=WD_ALIGN_PARAGRAPH.RIGHT, indent_cm=0)
    set_run_font(p_sign1.runs[0], size=13, bold=True)

    # TT 4: TRANG CAM KẾT (Mục 2.5 — trang 11)
    add_front_heading(doc, "TRANG CAM KẾT", page_break=True)
    add_para(doc, "Tôi xin cam kết đồ án này được hoàn thành dựa trên các kết quả nghiên cứu của tôi và các kết quả nghiên cứu này chưa được dùng cho bất cứ đồ án hay khóa luận cùng cấp nào khác.")
    p_date2 = add_para(doc, "Cần Thơ, ngày ... tháng 12 năm 2026", align=WD_ALIGN_PARAGRAPH.RIGHT, indent_cm=0)
    for r in p_date2.runs:
        r.font.italic = True
    p_sign2 = add_para(doc, "Người thực hiện\n\n\nLê Dương Huỳnh Tín", align=WD_ALIGN_PARAGRAPH.RIGHT, indent_cm=0)
    set_run_font(p_sign2.runs[0], size=13, bold=True)

    # TT 5: TRANG NHẬN XÉT CỦA CÁN BỘ HƯỚNG DẪN (Mục 1.1)
    add_front_heading(doc, "NHẬN XÉT CỦA CÁN BỘ HƯỚNG DẪN", page_break=True)
    for _ in range(13):
        add_para(doc, "." * 98, align=WD_ALIGN_PARAGRAPH.LEFT, indent_cm=0)
    p_date3 = add_para(doc, "Cần Thơ, ngày ... tháng ... năm 2026", align=WD_ALIGN_PARAGRAPH.RIGHT, indent_cm=0)
    for r in p_date3.runs:
        r.font.italic = True
    p_sign3 = add_para(doc, "Cán bộ hướng dẫn\n(Ký và ghi rõ họ tên)", align=WD_ALIGN_PARAGRAPH.RIGHT, indent_cm=0)
    set_run_font(p_sign3.runs[0], size=13, bold=True)

    # TT 6: MỤC LỤC (Mục 2.6 — trang 12)
    add_front_heading(doc, "MỤC LỤC", page_break=True)
    toc_anchor = add_trang_header_line(doc)

    # TT 7: DANH SÁCH BẢNG (Mục 2.7 — trang 12)
    add_front_heading(doc, "DANH SÁCH BẢNG", page_break=True)
    tbl_anchor = add_trang_header_line(doc)

    # TT 8: DANH SÁCH HÌNH (Mục 2.8 — trang 12)
    add_front_heading(doc, "DANH SÁCH HÌNH", page_break=True)
    fig_anchor = add_trang_header_line(doc)

    # TT 9: DANH MỤC TỪ VIẾT TẮT (Mục 2.9 — trang 13: xếp ABC, không ghi đơn vị đo lường)
    add_front_heading(doc, "DANH MỤC TỪ VIẾT TẮT", page_break=True)
    abbrevs = [
        ("AI", "Trí tuệ nhân tạo (*Artificial Intelligence*)"),
        ("API", "Giao diện lập trình ứng dụng (*Application Programming Interface*)"),
        ("APK", "Gói cài đặt ứng dụng hệ điều hành Android (*Android Package Kit*)"),
        ("CNN", "Mạng nơ-ron tích chập (*Convolutional Neural Network*)"),
        ("CNTT", "Công nghệ thông tin"),
        ("CPU", "Bộ xử lý trung tâm (*Central Processing Unit*)"),
        ("CSDL", "Cơ sở dữ liệu"),
        ("Grad-CAM", "Bản đồ kích hoạt lớp có trọng số đạo hàm (*Gradient-weighted Class Activation Mapping*)"),
        ("HTTPS", "Giao thức truyền tải siêu văn bản bảo mật (*Hypertext Transfer Protocol Secure*)"),
        ("LiteRT", "Bộ máy suy luận học sâu gọn nhẹ (*Lite Runtime* / *TensorFlow Lite*)"),
        ("MVC", "Mô hình kiến trúc dữ liệu – giao diện – điều khiển (*Model – View – Controller*)"),
        ("OOD", "Phát hiện dữ liệu ngoài phân phối huấn luyện (*Out-of-Distribution Detection*)"),
        ("PWA", "Ứng dụng Web lũy tiến cài đặt lên màn hình chính (*Progressive Web Application*)"),
        ("ROI", "Vùng quan tâm trên khung hình (*Region of Interest*)"),
        ("SSL", "Chứng chỉ tầng cổng bảo mật (*Secure Sockets Layer*)"),
        ("TTA", "Tăng cường dữ liệu tại thời điểm suy luận (*Test-Time Augmentation*)"),
        ("TTS", "Tổng hợp văn bản thành tiếng nói (*Text-to-Speech*)"),
        ("UML", "Ngôn ngữ mô hình hóa thống nhất (*Unified Modeling Language*)"),
        ("VNĐ", "Đồng Việt Nam"),
        ("WCAG", "Nguyên tắc tiếp cận nội dung Web (*Web Content Accessibility Guidelines*)"),
    ]
    abbrevs.sort(key=lambda x: x[0].upper())
    for code, desc in abbrevs:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.line_spacing = 1.2
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.tab_stops.add_tab_stop(Cm(3.0), WD_TAB_ALIGNMENT.LEFT)
        p.paragraph_format.tab_stops.add_tab_stop(Cm(3.6), WD_TAB_ALIGNMENT.LEFT)
        p.paragraph_format.left_indent = Cm(3.6)
        p.paragraph_format.first_line_indent = Cm(-3.6)
        set_run_font(p.add_run(f"{code}\t:\t"), size=13, bold=True)
        add_run_with_latin(p, desc, size=13)

    # ------------------------------------------------------------------
    # PHẦN 3: NỘI DUNG CHÍNH — ĐÁNH SỐ Á-RẬP (1, 2, 3... — Mục 1.1, 1.2.4.4)
    # ------------------------------------------------------------------
    sec2 = doc.add_section()
    config_a4_309(sec2, with_cover_border=False)
    add_page_number_309(sec2, fmt="decimal", start=1)

    # ==================== CHƯƠNG 1: GIỚI THIỆU ====================
    add_chapter_309(doc, 1, "GIỚI THIỆU", page_break=False)

    add_sec_level1(doc, "1.1", "Đặt vấn đề nghiên cứu")
    add_para(doc, "Trong giao dịch dân sinh hằng ngày tại Việt Nam, tiền mặt vẫn giữ vai trò phổ biến với chín mệnh giá đang lưu hành rộng rãi từ 1.000 đồng Việt Nam (VNĐ) đến 500.000 VNĐ, bao gồm ba mệnh giá tiền giấy cotton (1.000 VNĐ, 2.000 VNĐ, 5.000 VNĐ) và sáu mệnh giá tiền polymer (10.000 VNĐ đến 500.000 VNĐ). Đối với người khiếm thị, người suy giảm thị lực nặng và người cao tuổi, việc phân biệt chính xác các tờ tiền bằng xúc giác gặp rất nhiều trở ngại do chênh lệch kích thước vật lý giữa các mệnh giá polymer kề nhau chỉ khoảng vài milimét và bề mặt trơn nhẵn dễ bị mòn sau thời gian dài lưu thông.")
    add_para(doc, "Sự phát triển mạnh mẽ của Trí tuệ nhân tạo (*Artificial Intelligence* – AI) và mạng nơ-ron tích chập (*Convolutional Neural Network* – CNN) đã mở ra khả năng nhận dạng mệnh giá tiền tự động qua hình ảnh với độ chính xác cao (Sandler et al., 2018). Tuy nhiên, khi chuyển giao một mô hình học sâu từ môi trường thí nghiệm ra ứng dụng thực tế cho người khiếm thị, ba thách thức kỹ thuật nghiêm trọng thường xuyên phát sinh. Thứ nhất, các mạng phân loại tập đóng sử dụng hàm kích hoạt *Softmax* có xu hướng gán độ tin cậy rất cao từ 85% đến 100% cho cả những vật thể hoàn toàn không phải tiền như màn hình máy tính, túi nhựa, bàn phím hay khuôn mặt người, đòi hỏi cơ chế phát hiện dữ liệu ngoài phân phối huấn luyện (*Out-of-Distribution Detection* – OOD) đáng tin cậy (Lee et al., 2018). Thứ hai, bối cảnh nền xung quanh có màu sắc tương đồng (như bàn phím phát sáng màu xanh dương hoặc bìa sổ xanh) cùng tư thế cầm tiền xoay dọc hoặc che khuất góc dễ làm sai lệch kết quả giữa các cặp mệnh giá gần tông màu như 5.000 VNĐ, 20.000 VNĐ và 500.000 VNĐ. Thứ ba, người khiếm thị sử dụng đa dạng thiết bị từ máy tính cá nhân, điện thoại iPhone đến điện thoại Android ở cả nơi có mạng lẫn nơi không có kết nối mạng.")
    add_para(doc, "Xuất phát từ nhu cầu thực tiễn trên và tuân thủ quy chuẩn trình bày học thuật của Trường Đại học Nam Cần Thơ (2016), đề tài “Xây dựng hệ thống AI nhận diện mệnh giá tiền Việt Nam hỗ trợ người khiếm thị” được thực hiện nhằm giải quyết trọn vẹn bài toán từ tối ưu thuật toán học sâu, lọc vật thể lạ hai tầng, thiết kế giao diện trợ năng tương phản cao đến triển khai đồng bộ trên Web, ứng dụng iPhone và ứng dụng Android chạy ngoại tuyến hoàn toàn.")

    add_sec_level1(doc, "1.2", "Mục tiêu nghiên cứu")
    add_sec_level2(doc, "1.2.1", "Mục tiêu chung")
    add_para(doc, "Xây dựng hoàn chỉnh hệ thống nhận diện chín mệnh giá tiền Việt Nam đa nền tảng có độ chính xác thực tế cao, có khả năng loại bỏ triệt để các vật thể không phải tiền và cung cấp phản hồi đa giác quan gồm hiển thị chữ tương phản cao, giọng đọc tiếng Việt tự động và mã rung xúc giác hỗ trợ người khiếm thị.")

    add_sec_level2(doc, "1.2.2", "Mục tiêu cụ thể")
    add_dash_item(doc, "Tối ưu mô hình suy luận và chống nhận diện nhầm: ", "Kế thừa mô hình học chuyển giao *MobileNetV2* đã huấn luyện trên dữ liệu tiền Việt Nam thực tế, thiết kế thêm kỹ thuật tăng cường dữ liệu tại thời điểm suy luận (*Test-Time Augmentation* – TTA) nhận biết vùng quan tâm (*Region of Interest* – ROI) kết hợp bộ lọc tâm cụm hai tầng để nâng độ chính xác thực tế lên trên 96% và chặn 100% vật thể lạ thử nghiệm.")
    add_dash_item(doc, "Xây dựng ứng dụng Web chuẩn trợ năng và triển khai đám mây: ", "Phát triển ứng dụng Web theo mô hình dữ liệu – giao diện – điều khiển (*Model – View – Controller* – MVC) trên nền tảng ASP.NET Core 8 kết hợp dịch vụ FastAPI Python, đáp ứng nguyên tắc tiếp cận nội dung Web (*Web Content Accessibility Guidelines* – WCAG) mức AA, hỗ trợ bản đồ kích hoạt lớp có trọng số đạo hàm (*Gradient-weighted Class Activation Mapping* – Grad-CAM), tên miền bảo mật nội bộ và vận hành trực tuyến 24/7 trên hạ tầng đám mây Render.")
    add_dash_item(doc, "Phát triển ứng dụng di động cho iPhone và Android ngoại tuyến: ", "Xây dựng ứng dụng Web lũy tiến (*Progressive Web Application* – PWA) toàn màn hình cho iPhone khắc phục triệt để xung đột âm thanh – máy ảnh trên trình duyệt Safari, đồng thời lượng tử hóa mô hình sang bộ máy suy luận gọn nhẹ (*Lite Runtime* – LiteRT) dung lượng 2,83 MB đóng gói thành gói cài đặt Android (*Android Package Kit* – APK) chạy ngoại tuyến 100% kèm bảng mã rung chín mệnh giá.")

    add_sec_level1(doc, "1.3", "Phạm vi và đối tượng nghiên cứu")
    add_sec_level2(doc, "1.3.1", "Đối tượng nghiên cứu")
    add_para(doc, "Đối tượng nghiên cứu của đề tài bao gồm đặc trưng thị giác của chín mệnh giá tiền Việt Nam đang lưu hành (1.000 VNĐ, 2.000 VNĐ, 5.000 VNĐ, 10.000 VNĐ, 20.000 VNĐ, 50.000 VNĐ, 100.000 VNĐ, 200.000 VNĐ, 500.000 VNĐ) cùng lớp cảnh nền không phải tiền; kiến trúc mạng *MobileNetV2*, thuật toán lọc vật thể lạ dựa trên khoảng cách đặc trưng sâu, kỹ thuật giải thích mô hình *Grad-CAM* và kiến trúc phần mềm đa nền tảng hỗ trợ người khiếm thị.")

    add_sec_level2(doc, "1.3.2", "Phạm vi không gian và nền tảng triển khai")
    add_para(doc, "Hệ thống tập trung nhận diện từng tờ tiền Việt Nam đơn lẻ đặt trong vùng khung ngắm trên ba môi trường thực thi: hệ thống Web trên máy tính cá nhân và đám mây trực tuyến, ứng dụng toàn màn hình trên điện thoại iPhone thông qua giao thức truyền tải siêu văn bản bảo mật (*Hypertext Transfer Protocol Secure* – HTTPS), và ứng dụng gốc chạy không cần mạng trên điện thoại thông minh Android từ phiên bản 8.0 trở lên.")

    add_sec_level2(doc, "1.3.3", "Phạm vi thời gian")
    add_para(doc, "Đề tài được nghiên cứu, thu thập bổ sung dữ liệu ảnh tiền tự chụp, xây dựng phần mềm, triển khai thử nghiệm đám mây và hoàn thiện báo cáo tại Khoa Công nghệ thông tin (CNTT), Trường Đại học Nam Cần Thơ trong học kỳ I năm học 2026 – 2027 (từ tháng 9/2026 đến tháng 12/2026).")

    add_sec_level1(doc, "1.4", "Bố cục đồ án")
    add_para(doc, "Ngoài phần mở đầu, tài liệu tham khảo và phụ lục, nội dung chính của báo cáo được tổ chức thành sáu chương tuân thủ Quyết định số 309/QĐ-ĐHNCT của Trường Đại học Nam Cần Thơ (2016): Chương 1 trình bày đặt vấn đề, mục tiêu và phạm vi nghiên cứu; Chương 2 hệ thống hóa cơ sở lý luận và phương pháp nghiên cứu; Chương 3 phân tích và thiết kế hệ thống bằng ngôn ngữ mô hình hóa thống nhất (*Unified Modeling Language* – UML); Chương 4 trình bày chi tiết thuật toán suy luận đa góc nhìn, bộ lọc vật thể lạ hai tầng, tối ưu bộ nhớ đám mây và giải pháp di động; Chương 5 tổng hợp kết quả thực nghiệm mô hình, đặc tả giao diện trợ năng và kết quả kiểm thử; Chương 6 đúc kết các kết luận đạt được và đề xuất kiến nghị phát triển.")

    # ==================== CHƯƠNG 2: CƠ SỞ LÝ LUẬN VÀ PHƯƠNG PHÁP NGHIÊN CỨU ====================
    add_chapter_309(doc, 2, "CƠ SỞ LÝ LUẬN VÀ PHƯƠNG PHÁP NGHIÊN CỨU")

    add_sec_level1(doc, "2.1", "Cơ sở lý luận")
    add_sec_level2(doc, "2.1.1", "Mạng nơ-ron tích chập và kiến trúc học chuyển giao MobileNetV2")
    add_para(doc, "Mạng CNN là kiến trúc học sâu chuyên biệt cho dữ liệu ảnh số nhờ khả năng trích xuất phân cấp các đặc trưng từ cạnh, góc, màu sắc ở các tầng nông đến họa tiết chân dung, hoa văn mệnh giá ở các tầng sâu (Nguyễn Thanh Tuấn, 2020). Để đáp ứng yêu cầu suy luận nhanh trên bộ xử lý trung tâm (*Central Processing Unit* – CPU) và thiết bị di động có tài nguyên hạn chế, Sandler et al. (2018) đã đề xuất kiến trúc *MobileNetV2* dựa trên hai cải tiến cốt lõi là tích chập tách chiều sâu (*Depthwise Separable Convolution*) và khối thặng dư đảo ngược có nút thắt tuyến tính (*Inverted Residual with Linear Bottleneck*). Cấu trúc này giúp giảm từ 8 đến 9 lần chi phí phép nhân – cộng so với tích chập tiêu chuẩn nhưng vẫn bảo toàn không gian đặc trưng 1.280 chiều giàu thông tin ngữ nghĩa.")
    add_para(doc, "Kỹ thuật học chuyển giao (*Transfer Learning*) cho phép tận dụng bộ trọng số trích xuất đặc trưng đã huấn luyện trên tập dữ liệu quy mô lớn *ImageNet*, sau đó đóng băng phần khung xương ở giai đoạn đầu và tinh chỉnh có chọn lọc 40 tầng tích chập cuối cùng trên tập ảnh tiền Việt Nam thực tế, giúp mô hình hội tụ nhanh và tránh hiện tượng học vẹt khi dữ liệu chuyên biệt có quy mô vừa phải.")

    add_sec_level2(doc, "2.1.2", "Phát hiện vật thể lạ ngoài phân phối và dung hợp tâm cụm đặc trưng")
    add_para(doc, "Trong bài toán nhận diện tiền tệ ngoài đời thực, máy ảnh điện thoại liên tục thu vào các khung hình không chứa tờ tiền. Theo Lee et al. (2018), tầng phân loại tuyến tính cuối cùng kết hợp hàm *Softmax* phân hoạch toàn bộ không gian đặc trưng bằng các siêu phẳng kéo dài vô hạn, dẫn tới hiện tượng một mẫu nhiễu nằm rất xa đám mây dữ liệu tiền thật vẫn có thể rơi sâu vào vùng quyết định của một mệnh giá và nhận xác suất gần 100%. Để khắc phục, hệ thống trích xuất véc-tơ đặc trưng tại hai tầng liên tiếp gồm tầng gộp trung bình toàn cục (*Global Average Pooling* – `gap_layer`, số chiều 1.280) và tầng kết nối đầy đủ (`dense_2`, số chiều 256), sau đó đo độ tương đồng cô-sin với tâm cụm chuẩn hóa của từng lớp theo công thức (2.1):")
    add_formula_309(doc, "s(u, c) = (u · p_c) / (||u||_2 · ||p_c||_2 + ε)", "2.1")
    add_para(doc, "Trong đó: s(u, c) là độ tương đồng cô-sin không thứ nguyên có giá trị trong đoạn [-1; 1] giữa mẫu đầu vào và lớp thứ c; u là véc-tơ đặc trưng của ảnh đang xét; p_c là véc-tơ tâm cụm chuẩn hóa bậc hai của lớp c; ký hiệu ||·||_2 biểu diễn chuẩn Euclide và ε = 10^-8 là hằng số dương rất nhỏ tránh chia cho không.")
    add_para(doc, "Bên cạnh việc dùng s(u, c) làm cổng kiểm soát loại bỏ vật thể lạ, nghiên cứu còn kết hợp điểm tương đồng tâm cụm hai tầng với véc-tơ xác suất gốc đã khử độ chệch lớp thông qua hàm dung hợp xác suất theo công thức (2.2):")
    add_formula_309(doc, "z_c = (1 - α) · [ln(P_c) + b_c] + α · τ · [0,65 · s_dense(c) + 0,35 · s_gap(c)]", "2.2")
    add_para(doc, "Trong đó: z_c là điểm số tổng hợp của lớp thứ c (không thứ nguyên); P_c là xác suất dự đoán trung bình đa góc nhìn từ tầng *Softmax* của mạng; b_c là hệ số hiệu chỉnh độ chệch tiên nghiệm của lớp c; s_dense(c) và s_gap(c) lần lượt là độ tương đồng cô-sin tại tầng 256 chiều và tầng 1.280 chiều; α = 0,35 là trọng số dung hợp tâm cụm và τ = 10,0 là hệ số sắc nét nhiệt độ trước khi chuẩn hóa lại thành phân bố xác suất cuối cùng.")

    add_sec_level2(doc, "2.1.3", "Kỹ thuật bản đồ nhiệt giải thích mô hình Grad-CAM giải tích")
    add_para(doc, "Nhằm minh bạch hóa quyết định của AI và kiểm chứng mô hình thực sự tập trung vào con số mệnh giá, quốc huy hay họa tiết đặc trưng thay vì nhiễu nền, Selvaraju et al. (2017) đã giới thiệu phương pháp *Grad-CAM*. Gọi A^k là bản đồ đặc trưng thứ k có kích thước không gian 7 × 7 tại tầng kích hoạt tích chập cuối cùng (`out_relu`, 1.280 kênh) và y^c là xác suất đầu ra của lớp c, bản đồ nhiệt giải thích L^c được xác định theo công thức (2.3):")
    add_formula_309(doc, "L^c = ReLU( Σ_k [ (1 / Z) · Σ_i Σ_j (∂y^c / ∂A^k_ij) ] · A^k )", "2.3")
    add_para(doc, "Trong đó: L^c là ma trận nhiệt độ chú ý kích thước 7 × 7 đã chuẩn hóa về đoạn [0; 1]; Z = 49 là tổng số điểm lưới không gian của bản đồ đặc trưng (đơn vị: điểm lưới); A^k_ij là giá trị kích hoạt tại tọa độ (i, j) của kênh thứ k và ReLU(x) = max(0, x) là hàm chỉnh lưu tuyến tính giữ lại các vùng đóng góp dương cho lớp dự đoán c. Nhờ cấu trúc phần đầu phân loại gồm chuỗi tầng chuẩn hóa lô, tầng kết nối đầy đủ và hàm *Softmax* hoàn toàn xác định, đạo hàm riêng ∂y^c / ∂A^k_ij có thể được tính trực tiếp bằng phép nhân ma trận giải tích trên thư viện đại số tuyến tính mà không cần nạp toàn bộ khung tính đạo hàm tự động nặng nề của TensorFlow trên máy chủ đám mây.")

    add_sec_level1(doc, "2.2", "Phương pháp nghiên cứu")
    add_sec_level2(doc, "2.2.1", "Phương pháp thu thập và xử lý dữ liệu")
    add_para(doc, "Bộ dữ liệu nghiên cứu được tổng hợp từ hai nguồn ảnh tiền Việt Nam công khai kết hợp với 336 ảnh thực tế do tác giả trực tiếp chụp bằng điện thoại và máy quay máy tính dưới nhiều điều kiện ánh sáng, góc nghiêng, phông nền và khoảng cách cầm tay khác nhau, phân bố trên 10 lớp gồm 9 mệnh giá tiền thật (317 ảnh tự chụp) và lớp cảnh nền không phải tiền (19 ảnh tự chụp cùng bộ mẫu kiểm thử vật thể đời thường). Toàn bộ ảnh được chia tách theo nhóm chống rò rỉ dữ liệu với tập kiểm thử độc lập gồm 499 mẫu ảnh thật, chuẩn hóa không gian màu đỏ – lục – lam, co giãn về kích thước 224 × 224 điểm ảnh bằng phép nội suy diện tích và áp dụng các phép tăng cường xoay lộn ngược 180 độ, biến đổi độ sáng và độ tương phản.")

    add_sec_level2(doc, "2.2.2", "Phương pháp thiết kế hệ thống và công cụ triển khai")
    add_dash_item(doc, "Khối giao diện Web và điều phối trung tâm: ", "Xây dựng trên khung phát triển ASP.NET Core 8 theo mẫu kiến trúc MVC (Microsoft, 2024; Phạm Nguyễn Trường An và cộng sự, 2023), tích hợp giao diện lập trình ứng dụng (*Application Programming Interface* – API) nội bộ, dịch vụ nền tự động khởi chạy tiến trình AI và cơ chế cấu hình chứng chỉ tầng cổng bảo mật (*Secure Sockets Layer* – SSL) nội bộ cho tên miền `https://vnd-vision.ai`.")
    add_dash_item(doc, "Khối dịch vụ suy luận AI và triển khai đám mây: ", "Xây dựng bằng ngôn ngữ Python 3.12 với khung FastAPI, ưu tiên nạp mô hình *LiteRT* bốn đầu ra định dạng dấu phẩy động 32 bit (`server_mobilenetv2_full.tflite`, dung lượng 9,71 MB) giúp tiết kiệm bộ nhớ từ 650 MB xuống còn 85 MB khi triển khai thực tế trên hạ tầng đám mây Render, kết hợp thư viện tổng hợp tiếng nói (*Text-to-Speech* – TTS) tiếng Việt tự động.")
    add_dash_item(doc, "Khối ứng dụng di động đa nền tảng: ", "Phát triển đồng thời ứng dụng PWA cho iPhone dựa trên chuẩn lưu trữ ứng dụng và giao diện âm thanh Web (*Web Audio API*) của Mozilla Developer Network (2024), cùng ứng dụng Android ngoại tuyến viết bằng ngôn ngữ Kotlin, giao diện *Jetpack Compose*, thư viện máy ảnh *CameraX* và bộ suy luận *LiteRT* của Google (2024).")

    # ==================== CHƯƠNG 3: PHÂN TÍCH VÀ THIẾT KẾ HỆ THỐNG ====================
    add_chapter_309(doc, 3, "PHÂN TÍCH VÀ THIẾT KẾ HỆ THỐNG")

    add_sec_level1(doc, "3.1", "Tổng quan kiến trúc đa nền tảng và quy trình nghiệp vụ")
    add_para(doc, "Hệ thống được thiết kế thành ba phân hệ thiết bị bổ trợ chặt chẽ cho nhau nhưng dùng chung chuẩn tiền xử lý ảnh và tập nhãn 10 lớp thống nhất, đảm bảo người khiếm thị có thể tiếp cận dịch vụ ở mọi hoàn cảnh sử dụng:")
    add_dash_item(doc, "Phân hệ Web máy tính và đám mây trực tuyến: ", "Phục vụ qua địa chỉ nội bộ `https://vnd-vision.ai` và địa chỉ công cộng trực tuyến `https://vnd-vision-ai.onrender.com` với bốn trang chức năng tinh gọn gồm Trang chủ, Nhận diện từ ảnh (hiển thị song song ảnh gốc, bản đồ nhiệt *Grad-CAM* và 5 lớp có xác suất cao nhất), Quét máy quay thời gian thực và Đánh giá mô hình AI. Hệ thống hoạt động hoàn toàn không trạng thái, không yêu cầu đăng nhập tài khoản hay kết nối cơ sở dữ liệu (CSDL) phức tạp nhằm tối ưu tốc độ phản hồi cho người khiếm thị.")
    add_dash_item(doc, "Phân hệ ứng dụng toàn màn hình trên điện thoại iPhone: ", "Cung cấp tại đường dẫn `/Recognize/Mobile`, cho phép cài đặt trực tiếp thành biểu tượng ứng dụng độc lập ngoài màn hình chính iPhone từ trình duyệt Safari mà không có thanh địa chỉ, hỗ trợ chạm bất kỳ vị trí nào trên màn hình để quét tiền bằng máy ảnh sau và nghe đọc kết quả tức thì.")
    add_dash_item(doc, "Phân hệ ứng dụng Android ngoại tuyến hoàn toàn: ", "Đóng gói thành tệp `NhanDienTienAI.apk` nhúng sẵn mô hình lượng tử hóa `currency_mobilenetv2.tflite` (2,83 MB), vận hành độc lập 100% ở chế độ máy bay không cần sóng di động, kết hợp giọng đọc tiếng Việt ngoại tuyến, đèn trợ sáng và chín mẫu nhịp rung xúc giác riêng biệt cho chín mệnh giá.")

    add_sec_level1(doc, "3.2", "Phân tích ca sử dụng và đặc tả chức năng")
    add_para(doc, "Trên cơ sở khảo sát thao tác thực tế của người sử dụng và người khiếm thị, toàn bộ hệ thống gồm bảy ca sử dụng chính trải đều trên ba nền tảng thiết bị được tổng hợp tại Bảng 3.1 và mô hình hóa trực quan tại Hình 3.1.")

    add_table_309(
        doc, "3.1", "Danh sách các ca sử dụng của hệ thống đa nền tảng năm 2026",
        ["Mã số", "Tên ca sử dụng", "Nền tảng", "Mô tả tóm tắt chức năng"],
        [
            ["UC01", "Nhận diện từ ảnh và xem bản đồ nhiệt", "Web máy tính", "Tải ảnh tờ tiền, lọc vật thể lạ, xem xác suất 5 lớp đầu, bản đồ nhiệt và nghe đọc tiếng Việt."],
            ["UC02", "Nhận diện thời gian thực qua máy quay", "Web máy tính", "Tự động cắt vùng khung ngắm mỗi 1,2 giây, kiểm tra ổn định 2 khung liên tiếp và phát giọng nói."],
            ["UC03", "Xem đánh giá mô hình và tải gói Android", "Web máy tính", "Đối sánh các chỉ số thực nghiệm của mô hình học sâu và tải trực tiếp tệp cài đặt APK."],
            ["UC04", "Quét máy ảnh sau và cài ứng dụng PWA", "Điện thoại iPhone", "Mở toàn màn hình qua HTTPS, cắt chính xác vùng khung ngắm 640×400 và đọc qua Web Audio."],
            ["UC05", "Quét máy ảnh ngoại tuyến và chạm quét", "Điện thoại Android", "Suy luận ngoại tuyến bằng LiteRT 4 luồng CPU, chạm toàn màn hình để nhận diện tức thì."],
            ["UC06", "Chọn ảnh tờ tiền từ thư viện máy", "iPhone, Android", "Chọn ảnh chụp sẵn trong bộ nhớ điện thoại, hiển thị ảnh xem trước và đọc kết quả mệnh giá."],
            ["UC07", "Phản hồi giọng đọc, mã rung và đèn sáng", "Điện thoại Android", "Đọc tiếng Việt ngoại tuyến, rung theo bảng mã 9 mệnh giá, bật đèn trợ sáng và thử nhịp rung."],
        ],
        [1.6, 4.1, 2.7, 7.1],
        col_aligns=[WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.JUSTIFY],
        source="Phân tích thiết kế hệ thống của tác giả, 2026"
    )

    add_figure_309(doc, "3.1", "Sơ đồ ca sử dụng tổng quát của hệ thống nhận diện tiền Việt Nam", "uml_usecase.png", width_cm=14.8,
                   source="Thiết kế bằng ngôn ngữ UML của tác giả, 2026")

    add_para(doc, "Ba ca sử dụng cốt lõi đại diện cho ba môi trường vận hành gồm nhận diện ảnh tĩnh kèm giải thích mô hình trên Web (UC01), quét máy ảnh thời gian thực trên ứng dụng iPhone (UC04) và nhận diện ngoại tuyến kèm phản hồi xúc giác trên Android (UC05 – UC07) được đặc tả chi tiết tại Bảng 3.2, Bảng 3.3 và Bảng 3.4.")

    add_table_309(
        doc, "3.2", "Đặc tả ca sử dụng nhận diện từ ảnh và giải thích bản đồ nhiệt (UC01)",
        ["Hạng mục", "Nội dung đặc tả chi tiết"],
        [
            ["Tác nhân chính", "Người sử dụng hoặc người hỗ trợ trên trình duyệt máy tính"],
            ["Điều kiện tiên quyết", "Dịch vụ suy luận AI đã nạp thành công tệp mô hình và bộ tâm cụm hai tầng."],
            ["Luồng sự kiện chính", "1. Người dùng mở trang Nhận diện ảnh, chọn hoặc kéo thả tệp ảnh định dạng hợp lệ dung lượng không quá 10 MB.\n2. Ứng dụng Web kiểm tra tệp và gửi yêu cầu không trạng thái sang dịch vụ FastAPI.\n3. Mô hình chạy suy luận đa góc nhìn, kiểm tra bốn điều kiện lọc vật thể lạ, tính bản đồ nhiệt giải tích tại tầng out_relu và tổng hợp câu đọc tiếng Việt.\n4. Giao diện hiển thị nhãn mệnh giá, độ tin cậy, ảnh gốc đặt cạnh bản đồ nhiệt, biểu đồ 5 lớp dẫn đầu và tự động phát giọng đọc kết quả."],
            ["Luồng ngoại lệ", "Nếu tệp vượt quá 10 MB hoặc sai định dạng ảnh, hệ thống thông báo lỗi tiếng Việt rõ ràng để người dùng chọn lại."],
        ],
        [3.6, 11.9],
        col_aligns=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.JUSTIFY]
    )

    add_table_309(
        doc, "3.3", "Đặc tả ca sử dụng quét máy ảnh sau và cài đặt ứng dụng trên iPhone (UC04)",
        ["Hạng mục", "Nội dung đặc tả chi tiết"],
        [
            ["Tác nhân chính", "Người khiếm thị hoặc người dùng điện thoại iPhone"],
            ["Điều kiện tiên quyết", "Truy cập qua đường dẫn HTTPS trực tuyến trên Render hoặc đường hầm Cloudflare nội bộ."],
            ["Luồng sự kiện chính", "1. Người dùng mở trang ứng dụng di động trên Safari (có thể thêm ra màn hình chính làm ứng dụng độc lập) và chạm nút Bắt đầu quét.\n2. Trình duyệt cấp quyền máy ảnh sau và mở khóa bộ giải mã âm thanh Web Audio một lần duy nhất.\n3. Mỗi chu kỳ 1,1 giây (hoặc ngay khi người dùng chạm vào màn hình), hệ thống ánh xạ tọa độ khung ngắm nét đứt sang khung hình thực, cắt ảnh kích thước 640×400 có lề đệm 6% gửi lên máy chủ.\n4. Khi hai khung hình liên tiếp trả về cùng một mệnh giá hợp lệ, thanh tiêu đề đổi sang màu xanh lá và phát giọng đọc tiếng Việt mà không làm tạm dừng luồng máy ảnh."],
            ["Luồng ngoại lệ", "Khi đường truyền di động chậm hoặc máy chủ đám mây đang thức dậy sau chu kỳ nghỉ, hệ thống tự động thử lại và hiển thị thông báo tiếng Việt thân thiện."],
        ],
        [3.6, 11.9],
        col_aligns=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.JUSTIFY]
    )

    add_table_309(
        doc, "3.4", "Đặc tả ca sử dụng quét tiền ngoại tuyến, đọc tiếng Việt và rung trên Android (UC05 – UC07)",
        ["Hạng mục", "Nội dung đặc tả chi tiết"],
        [
            ["Tác nhân chính", "Người khiếm thị sử dụng điện thoại thông minh Android"],
            ["Điều kiện tiên quyết", "Đã cài đặt tệp NhanDienTienAI.apk và cấp quyền sử dụng máy ảnh (không cần kết nối mạng)."],
            ["Luồng sự kiện chính", "1. Khi mở ứng dụng, luồng máy ảnh sau hiển thị toàn màn hình cùng khung định vị ở trung tâm.\n2. Bộ phân tích ảnh tự động trích xuất khung hình mỗi 0,85 giây (hoặc tức thì khi người dùng chạm bất kỳ đâu trên màn hình) đưa vào bộ suy luận LiteRT chạy 4 luồng CPU.\n3. Nếu độ tin cậy đạt ngưỡng an toàn, màn hình hiển thị mệnh giá cỡ chữ 36sp, đọc to bằng bộ tổng hợp tiếng Việt có sẵn trên máy và kích hoạt đúng mẫu nhịp rung của mệnh giá đó.\n4. Người dùng có thể bật đèn trợ sáng trong môi trường tối hoặc mở hộp thoại Bảng mã rung để chạm học thuộc chín mẫu nhịp rung."],
        ],
        [3.6, 11.9],
        col_aligns=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.JUSTIFY]
    )

    add_sec_level1(doc, "3.3", "Biểu đồ tuần tự và biểu đồ lớp của hệ thống")
    add_para(doc, "Trình tự tương tác thông điệp theo thời gian từ lúc người dùng đưa tờ tiền vào khung ngắm cho tới khi nhận được phản hồi âm thanh trên phân hệ Web – iPhone PWA được thể hiện tại Hình 3.2, trong khi quy trình xử lý khép kín hoàn toàn trên thiết bị của phân hệ Android ngoại tuyến được mô tả tại Hình 3.3.")

    add_figure_309(doc, "3.2", "Biểu đồ tuần tự nhận diện tiền trên Web và iPhone kèm bộ lọc vật thể lạ hai tầng", "uml_seq_web.png", width_cm=15.0,
                   source="Thiết kế hệ thống của tác giả, 2026")

    add_figure_309(doc, "3.3", "Biểu đồ tuần tự nhận diện tiền ngoại tuyến và phản hồi xúc giác trên Android", "uml_seq_android.png", width_cm=15.0,
                   source="Thiết kế hệ thống của tác giả, 2026")

    add_para(doc, "Về mặt tổ chức mã nguồn hướng đối tượng, kiến trúc lớp của toàn bộ hệ thống được tách bạch rõ ràng giữa tầng điều khiển giao diện C# (`HomeController`, `RecognizeController`), tầng giao tiếp dịch vụ và quản lý tiến trình nền (`AiServiceClient`, `AiServiceLauncher`), lõi suy luận học sâu Python (`CurrencyRecognizer`) và ba lớp thành phần gốc bên phía ứng dụng Android Kotlin (`MainActivity`, `CurrencyClassifier`, `FeedbackHelper`) như trình bày tại Hình 3.4.")

    add_figure_309(doc, "3.4", "Biểu đồ lớp tổng quát của hệ thống nhận diện tiền đa nền tảng", "uml_class.png", width_cm=15.0,
                   source="Thiết kế hệ thống của tác giả, 2026")

    # ==================== CHƯƠNG 4: XÂY DỰNG MÔ HÌNH, BỘ LỌC VÀ ỨNG DỤNG ĐA NỀN TẢNG ====================
    add_chapter_309(doc, 4, "XÂY DỰNG MÔ HÌNH HỌC SÂU, BỘ LỌC VẬT THỂ LẠ VÀ ỨNG DỤNG ĐA NỀN TẢNG")

    add_sec_level1(doc, "4.1", "Suy luận đa góc nhìn nhận biết vùng cắt và bộ lọc vật thể lạ hai tầng")
    add_sec_level2(doc, "4.1.1", "Kỹ thuật suy luận đa góc nhìn nhận biết vùng cắt và khử lệch xác suất")
    add_para(doc, "Qua thực nghiệm thực tế trên điện thoại iPhone và máy tính, hai hiện tượng gây nhầm lẫn điển hình đã được phát hiện và giải quyết triệt để. Thứ nhất, khi chụp ảnh toàn cảnh tờ 500.000 VNĐ (tông xanh lơ) đặt dọc trên bàn phím máy tính có đèn nền màu xanh dương kèm sổ tay màu xanh, diện tích nền xanh lớn xung quanh kéo dự đoán đơn khung nhầm sang mệnh giá 20.000 VNĐ (86,1%). Thứ hai, ngược lại, đối với luồng máy ảnh trên iPhone vốn đã được cắt sát theo khung ngắm nét đứt, nếu máy chủ tiếp tục cắt sâu vào tâm thêm 30% đến 40% (cắt trùng lặp hai lần) thì bốn góc in con số mệnh giá `5000` trên tờ 5.000 VNĐ bị mất hoàn toàn, khiến phần chân dung màu xanh ở giữa bị nhầm sang tờ 20.000 VNĐ.")
    add_para(doc, "Để xử lý đồng thời hai tình huống trái ngược trên mà không cần huấn luyện lại mạng nơ-ron, phương thức `_make_tta_batch` trong tệp `AIService/currency_model.py` được thiết kế thích ứng theo cờ trạng thái vùng quan tâm (`is_roi`):")
    add_dash_item(doc, "Chế độ ảnh tải lên toàn cảnh (is_roi = False): ", "Tạo lô gồm 4 đến 5 góc nhìn có trọng số gồm ảnh toàn khung (trọng số 0,20 hoặc 0,15 nếu ảnh dọc), vùng cắt trung tâm 72% (0,30 hoặc 0,25), vùng cắt trung tâm 60% (0,25 hoặc 0,20), ảnh xoay 180 độ (0,25 hoặc 0,20) và tự động bổ sung thêm góc xoay 90 độ theo chiều kim đồng hồ (0,20) khi chiều cao ảnh lớn hơn 1,15 lần chiều rộng, giúp loại bỏ nhiễu nền xung quanh.")
    add_dash_item(doc, "Chế độ khung ngắm máy ảnh đã cắt sẵn (is_roi = True): ", "Tuyệt đối giữ nguyên bốn góc con số mệnh giá bằng cách kết hợp khung gốc có lề đệm 6% (trọng số 0,30), khung xén viền nhẹ 3% – 5% (0,25), dải khung loại bỏ phần ngón tay cầm tiền ở mép dưới từ 6% đến 78% chiều cao (0,30) và góc xoay lộn ngược 180 độ (0,15). Đồng thời, xác suất trung bình được hiệu chỉnh qua công thức (2.2) với hệ số khử thiên lệch lớp 20.000 VNĐ (b_20000 = -1,15; b_5000 = +0,60; b_100000 = +0,35; b_200000 = +0,25) và bộ tâm cụm đa tỷ lệ.")

    add_sec_level2(doc, "4.1.2", "Bộ lọc vật thể lạ hai tầng và hiệu chỉnh đồng bộ thanh xác suất")
    add_para(doc, "Hệ thống trích xuất sẵn 10 véc-tơ tâm cụm đa tỷ lệ chuẩn hóa bậc hai từ toàn bộ tập ảnh tiền thật trên cả hai tầng `gap_layer` (1.280 chiều) và `dense_2` (256 chiều), lưu trữ nhỏ gọn trong tệp `models/money_prototypes.npz`. Một khung hình chỉ được xác nhận là tờ tiền hợp lệ khi thỏa mãn đồng thời các điều kiện kiểm định nghiêm ngặt:")
    add_dash_item(doc, "Ngưỡng tương đồng hình thái tổng quát: ", "Độ tương đồng cô-sin tại tầng 1.280 chiều đạt từ 0,78 trở lên (s_gap >= 0,78).")
    add_dash_item(doc, "Ngưỡng tương đồng đặc trưng chuyên biệt tiền tệ: ", "Độ tương đồng cô-sin tại tầng 256 chiều đạt từ 0,60 trở lên (s_dense >= 0,60).")
    add_dash_item(doc, "Biên độ tách biệt với lớp cảnh nền không phải tiền: ", "Độ tương đồng của mệnh giá dự đoán phải vượt độ tương đồng của lớp không phải tiền tối thiểu 0,06 đơn vị (s_dense >= s_dense_nền + 0,06) và độ tương đồng với tâm cụm cảnh nền không vượt quá 0,48.")
    add_dash_item(doc, "Ngưỡng tin cậy sau dung hợp và hiệu chỉnh giao diện: ", "Xác suất sau dung hợp phải đạt từ 70,0% trở lên (nếu thấp hơn sẽ báo trạng thái Chưa chắc chắn để người dùng giữ yên chụp lại). Đặc biệt, khi bộ lọc phát hiện vật thể lạ, hệ thống tự động phân bổ lại véc-tơ xác suất để nhãn Không phải tiền đứng vị trí số 1 (từ 78% đến 99%), giúp biểu đồ thanh trên giao diện hoàn toàn nhất quán với kết luận cuối cùng.")

    add_sec_level1(doc, "4.2", "Tối ưu hóa bộ nhớ đám mây bằng LiteRT bốn đầu ra và ứng dụng di động")
    add_sec_level2(doc, "4.2.1", "Giải pháp giảm bộ nhớ từ 650 MB xuống 85 MB trên hạ tầng đám mây Render")
    add_para(doc, "Khi triển khai thực tế dịch vụ AI lên gói đám mây miễn phí của Render có giới hạn bộ nhớ cứng ở mức 512 MB, việc nạp thư viện `tensorflow-cpu` đầy đủ trên hệ điều hành Linux tiêu tốn khoảng 650 MB bộ nhớ ngay ở lượt dự đoán đầu tiên, dẫn tới tiến trình bị hệ điều hành thu hồi và trả về lỗi cổng kết nối `HTTP 502`. Để giải quyết dứt điểm bài toán kỹ thuật này mà không làm suy giảm bất kỳ tính năng nào, đề tài đã xuất mô hình Keras sang tệp `models/server_mobilenetv2_full.tflite` ở định dạng dấu phẩy động 32 bit không nén mất mát (dung lượng 9,71 MB) giữ nguyên đồng thời bốn đầu ra `[out_relu, gap_layer, dense_2, predictions]`.")
    add_para(doc, "Trên vùng chứa Docker đám mây, dịch vụ chỉ cài đặt gói suy luận siêu nhẹ `ai-edge-litert` kết hợp thuật toán tính bản đồ nhiệt *Grad-CAM* giải tích theo công thức (2.3) từ ba mảng trọng số phần đầu (`gradcam_bn_scale`, `gradcam_w1`, `gradcam_w2`). Kiểm chứng số học cho thấy sai lệch tuyệt đối lớn nhất giữa bản đồ nhiệt giải tích và đạo hàm tự động của TensorFlow chỉ là 2,09 × 10^-7 (trùng khớp hoàn toàn về mặt thị giác), trong khi mức tiêu thụ bộ nhớ RAM giảm hơn 7,6 lần xuống chỉ còn khoảng 85 MB và thời gian suy luận trên CPU rút ngắn còn 36 đến 56 mili-giây.")

    add_sec_level2(doc, "4.2.2", "Tối ưu ứng dụng iPhone PWA trên Safari và trình duyệt nhúng Zalo")
    add_para(doc, "Đối với thiết bị iPhone chạy hệ điều hành iOS, bốn rào cản kỹ thuật đặc thù đã được xử lý triệt để tại tệp `WebApp/Views/Recognize/Mobile.cshtml` và `WebApp/wwwroot/sw.js`:")
    add_dash_item(doc, "Khắc phục hiện tượng đơ máy ảnh khi phát giọng nói: ", "Trên trình duyệt Safari iOS, việc phát âm thanh qua thẻ `<audio>` truyền thống sẽ chiếm quyền phiên đa phương tiện và làm tạm dừng luồng `<video>` máy ảnh. Hệ thống đã chuyển sang giải mã âm thanh trực tiếp trong bộ nhớ bằng `AudioContext.decodeAudioData` (mở khóa một lần duy nhất khi người dùng chạm nút Bắt đầu quét), giúp máy ảnh hoạt động mượt mà liên tục trên hàng trăm khung hình.")
    add_dash_item(doc, "Ánh xạ chính xác khung cắt theo tỷ lệ hiển thị màn hình dọc: ", "Hàm `captureGuideBlob()` đọc trực tiếp tọa độ khung ngắm nét đứt qua `getBoundingClientRect()`, bù trừ tỷ lệ phóng đại `object-fit: cover` của luồng máy ảnh trên màn hình dọc iPhone, cộng thêm lề đệm 6% và xuất ảnh độ phân giải 640 × 400 điểm ảnh (chất lượng nén 90%) để bảo toàn độ sắc nét của con số mệnh giá ở bốn góc.")
    add_dash_item(doc, "Hoạt động không trạng thái trên cả Safari PWA lẫn trình duyệt trong Zalo: ", "Loại bỏ sự phụ thuộc vào cookie chống giả mạo theo phiên trên điểm cuối nhận diện ảnh không trạng thái và nâng cấp `sw.js` phiên bản 2 chỉ định tuyến phương thức `GET`, giúp ứng dụng không bao giờ gặp lỗi hết hạn phiên khi mở trực tiếp từ tin nhắn Zalo hoặc khi máy chủ đám mây khởi động lại sau thời gian nghỉ.")

    add_sec_level2(doc, "4.2.3", "Đóng gói ứng dụng Android ngoại tuyến và thiết kế bảng mã rung chín mệnh giá")
    add_para(doc, "Đối với nền tảng Android (`MobileApp`), mô hình gốc 26,95 MB được lượng tử hóa dải động sang tệp `currency_mobilenetv2.tflite` chỉ còn 2,83 MB (giảm 9,5 lần dung lượng) và cấu hình giữ nguyên không nén trong tệp `build.gradle.kts` để bộ máy *LiteRT* ánh xạ trực tiếp từ bộ nhớ chỉ đọc với 4 luồng xử lý. Nhằm hỗ trợ người khiếm thị nhận biết mệnh giá ngay cả tại nơi ồn ào như chợ hoặc bến xe, lớp `FeedbackHelper.kt` thiết kế hệ thống mã rung xúc giác có quy luật trực quan theo ba bậc độ lớn mệnh giá được quy định tại Bảng 4.1.")

    add_table_309(
        doc, "4.1", "Quy ước bảng mã rung xúc giác phân biệt 9 mệnh giá tiền Việt Nam trên Android",
        ["Nhóm mệnh giá", "Mệnh giá cụ thể", "Cấu trúc nhịp rung xúc giác", "Tổng thời lượng (ms)"],
        [
            ["Nhóm hàng nghìn\n(nhịp ngắn 110 ms)", "1.000 VNĐ", "1 nhịp ngắn", "110"],
            ["Nhóm hàng nghìn\n(nhịp ngắn 110 ms)", "2.000 VNĐ", "2 nhịp ngắn liên tiếp", "310"],
            ["Nhóm hàng nghìn\n(nhịp ngắn 110 ms)", "5.000 VNĐ", "3 nhịp ngắn liên tiếp", "510"],
            ["Nhóm hàng chục nghìn\n(1 dài 340 ms + ngắn)", "10.000 VNĐ", "1 nhịp dài", "340"],
            ["Nhóm hàng chục nghìn\n(1 dài 340 ms + ngắn)", "20.000 VNĐ", "1 nhịp dài + 1 nhịp ngắn", "560"],
            ["Nhóm hàng chục nghìn\n(1 dài 340 ms + ngắn)", "50.000 VNĐ", "1 nhịp dài + 2 nhịp ngắn", "760"],
            ["Nhóm hàng trăm nghìn\n(nhiều nhịp dài 340 ms)", "100.000 VNĐ", "2 nhịp dài liên tiếp", "820"],
            ["Nhóm hàng trăm nghìn\n(nhiều nhịp dài 340 ms)", "200.000 VNĐ", "2 nhịp dài + 1 nhịp ngắn", "1.040"],
            ["Nhóm hàng trăm nghìn\n(nhiều nhịp dài 340 ms)", "500.000 VNĐ", "3 nhịp dài liên tiếp", "1.300"],
        ],
        [4.2, 2.8, 5.7, 2.8],
        col_aligns=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT],
        source="Thiết kế giao diện xúc giác trên ứng dụng Android của tác giả, 2026"
    )

    # ==================== CHƯƠNG 5: KẾT QUẢ NGHIÊN CỨU VÀ THỬ NGHIỆM HỆ THỐNG ====================
    add_chapter_309(doc, 5, "KẾT QUẢ NGHIÊN CỨU VÀ THỬ NGHIỆM HỆ THỐNG")

    add_sec_level1(doc, "5.1", "Kết quả huấn luyện và đánh giá định lượng mô hình học sâu")
    add_sec_level2(doc, "5.1.1", "Đối sánh mô hình CNN tự xây dựng, MobileNetV2 và bản nén di động")
    add_para(doc, "Quy trình thực nghiệm tổng thể từ khâu chuẩn bị dữ liệu, huấn luyện đối chứng hai kiến trúc mạng đến xuất bản suy luận đa nền tảng được minh họa tại Hình 5.1. Trên tập kiểm thử độc lập gồm 499 ảnh tiền thật, mô hình *MobileNetV2* học chuyển giao hai giai đoạn (8 chu kỳ đầu đóng băng khung xương với tốc độ học 10^-3, 10 chu kỳ sau mở khóa tinh chỉnh 40 tầng cuối với tốc độ học 10^-4) vượt trội rõ rệt so với mô hình CNN 4 khối tự xây dựng cả về tốc độ hội tụ lẫn độ ổn định hàm mất mát như thể hiện tại Hình 5.2.")

    add_figure_309(doc, "5.1", "Sơ đồ kiến trúc đường ống huấn luyện và suy luận của hệ thống", "pipeline.jpg", width_cm=14.5,
                   source="Kết quả thực nghiệm huấn luyện mô hình của tác giả, 2026")

    add_figure_309(doc, "5.2", "Đồ thị độ chính xác và hàm mất mát trên tập kiểm định qua các chu kỳ huấn luyện", "training_curves.png", width_cm=14.8,
                   source="Kết quả thực nghiệm huấn luyện trên Google Colab của tác giả, 2026")

    add_para(doc, "Số liệu đối sánh toàn diện giữa mô hình CNN tự xây dựng, mô hình *MobileNetV2* gốc, hệ thống suy luận *LiteRT* bốn đầu ra kết hợp đa góc nhìn nhận biết vùng cắt trên máy chủ và bản lượng tử hóa cho điện thoại Android được tổng hợp tại Bảng 5.1.")

    add_table_309(
        doc, "5.1", "Kết quả đối sánh hiệu năng các biến thể mô hình nhận diện tiền Việt Nam năm 2026",
        ["Mô hình / Cấu hình suy luận", "Độ chính xác (%)", "Điểm F1 vĩ mô (%)", "Dung lượng (MB)", "Thời gian CPU (ms)"],
        [
            ["Mạng CNN tự xây dựng (4 khối tích chập)", "84,97", "84,70", "5,12", "7,4"],
            ["MobileNetV2 đơn khung (tập kiểm thử 499 ảnh)", "92,79", "92,91", "26,95", "108,0"],
            ["MobileNetV2 + Đa góc nhìn ROI + Lọc 2 tầng (317 ảnh)", "96,53", "96,48", "9,71", "46,2"],
            ["MobileNetV2 LiteRT lượng tử hóa Android (60 ảnh đối chiếu)", "95,00", "94,95", "2,83", "28,5"],
        ],
        [5.7, 2.5, 2.5, 2.4, 2.4],
        col_aligns=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT],
        source="Tổng hợp kết quả thực nghiệm của tác giả, 2026"
    )

    add_para(doc, "Khi đối chiếu trực tiếp giữa tệp mô hình gốc `.keras` (26,95 MB) và tệp lượng tử hóa di động `.tflite` (2,83 MB) trên tập 60 ảnh tiền thật đại diện cho 10 lớp, cả hai mô hình cho nhãn dự đoán đồng thuận tuyệt đối 60/60 mẫu (tỷ lệ khớp 100,00%), chứng minh quá trình nén 9,5 lần sang Android không làm suy giảm chất lượng nhận dạng. Ma trận nhầm lẫn chi tiết trên tập kiểm thử độc lập, khả năng giải thích vùng chú ý *Grad-CAM* trên các trường hợp tiền bị nghiêng/thiếu sáng và kết quả dự đoán mẫu trên 10 lớp lần lượt được trình bày tại Hình 5.3, Hình 5.4 và Hình 5.5.")

    add_figure_309(doc, "5.3", "Ma trận nhầm lẫn 10 lớp của mô hình MobileNetV2 trên tập kiểm thử độc lập", "confusion_matrix.png", width_cm=12.2,
                   source="Kết quả đánh giá trên tập kiểm thử 499 ảnh của tác giả, 2026")

    add_figure_309(doc, "5.4", "Kiểm thử các trường hợp ảnh chụp khó kết hợp bản đồ nhiệt giải thích Grad-CAM", "edge_cases_gradcam.png", width_cm=14.5,
                   source="Kết quả thực nghiệm của tác giả, 2026")

    add_figure_309(doc, "5.5", "Minh họa kết quả dự đoán thực tế của mô hình trên 10 lớp dữ liệu", "test_predictions.png", width_cm=14.5,
                   source="Kết quả thực nghiệm của tác giả, 2026")

    add_sec_level2(doc, "5.1.2", "Hiệu quả thực tế của suy luận đa góc nhìn và bộ lọc vật thể lạ hai tầng")
    add_para(doc, "Bảng 5.2 trình bày kết quả kiểm chứng chi tiết khi áp dụng đồng thời suy luận đa góc nhìn nhận biết vùng cắt, dung hợp xác suất tâm cụm và bộ lọc vật thể lạ hai tầng trên toàn bộ 317 ảnh tiền thật tự chụp cùng các tình huống gây nhầm lẫn điển hình đã ghi nhận trên điện thoại iPhone và máy quay máy tính.")

    add_table_309(
        doc, "5.2", "Kết quả kiểm chứng thực tế trên 317 ảnh tiền thật và các mẫu vật thể lạ năm 2026",
        ["Nhóm mẫu kiểm thử thực tế", "Kết quả phân loại", "Độ tin cậy (%)", "Tương đồng tầng 1280", "Tương đồng tầng 256"],
        [
            ["Toàn bộ 317 ảnh tiền thật (9 mệnh giá tự chụp)", "Đúng 306/317 mẫu (0 lỗi chặn nhầm)", "89,4", "0,884", "0,812"],
            ["Tờ 5.000 VNĐ quét qua máy ảnh iPhone (19 mẫu)", "Đúng 19/19 mẫu (100,0%)", "86,4", "0,859", "0,751"],
            ["Tờ 500.000 VNĐ đặt dọc trên bàn phím đèn xanh", "Đúng 500.000 VNĐ", "81,2", "0,928", "0,854"],
            ["Bàn phím máy tính kèm chuột và bìa sổ xanh", "Chặn thành Không phải tiền", "78,0", "0,833", "0,561"],
            ["Màn hình máy tính xách tay đang mở mã nguồn", "Chặn thành Không phải tiền", "78,0", "0,720", "0,594"],
            ["Túi nhựa trắng và ly nước đặt trên bàn gỗ", "Chặn thành Không phải tiền", "78,0", "0,773", "0,553"],
            ["Khuôn mặt người trực tiếp trước máy quay", "Chặn thành Không phải tiền", "78,0", "0,704", "0,411"],
        ],
        [5.1, 3.8, 2.2, 2.2, 2.2],
        col_aligns=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT],
        source="Kết quả kiểm thử thực tế trên thiết bị của tác giả, 2026"
    )

    add_para(doc, "Số liệu tại Bảng 5.2 cho thấy tại tầng đặc trưng chuyên biệt 256 chiều, toàn bộ các vật thể không phải tiền đều có độ tương đồng cô-sin rơi xuống dưới ngưỡng 0,60 (dao động từ 0,411 đến 0,594), tách biệt hoàn toàn với vùng phân bố của tiền thật (0,751 đến 0,887). Nhờ vậy, hệ thống loại bỏ 100% các mẫu vật thể lạ thử nghiệm mà không từ chối nhầm bất kỳ tờ tiền thật nào, đồng thời nâng tổng độ chính xác trên 317 ảnh tiền tự chụp từ 92,11% (đơn khung) lên 96,53% (306/317 mẫu; riêng các mệnh giá 1.000 VNĐ, 5.000 VNĐ và 20.000 VNĐ đạt tuyệt đối 100%).")

    add_sec_level1(doc, "5.2", "Đặc tả giao diện trợ năng và kết quả kiểm thử vận hành")
    add_sec_level2(doc, "5.2.1", "Thiết kế hệ thống giao diện sáng tương phản cao đạt chuẩn trợ năng WCAG AA")
    add_para(doc, "Thay vì sử dụng phong cách nền tối kính mờ vốn gây lóa viền và giảm độ sắc nét chữ đối với người suy giảm thị lực, toàn bộ giao diện Web của hệ thống được tái thiết kế theo trường phái tối giản Thụy Sĩ (*Minimalism and Swiss Style*) dựa trên bộ quy chuẩn thiết kế chuẩn hóa:")
    add_dash_item(doc, "Bảng màu và độ tương phản đạt chuẩn WCAG mức AA – AAA: ", "Sử dụng nền sáng dịu `#F7F9FC` kết hợp thẻ nội dung trắng `#FFFFFF`, văn bản chính màu xanh đen `#0F172A` và tiêu đề `#1E3A8A` (tỷ lệ tương phản trên 12:1), chữ phụ `#475569` (tương phản 7,5:1), nút hành động chính xanh hoàng gia `#1E40AF` và nhãn xác nhận thành công xanh lá đậm `#15803D` (tương phản chữ trắng đạt từ 5,0:1 trở lên).")
    add_dash_item(doc, "Kiểu chữ chuyên biệt tăng tốc độ đọc và hỗ trợ điều hướng bàn phím: ", "Kết hợp phông tiêu đề *Lexend* (được thiết kế chuyên cho người đọc kém thị lực) và phông nội dung *Source Sans 3* cỡ cơ sở 17 điểm ảnh, tích hợp liên kết bỏ qua điều hướng (*skip-link*), viền tiêu điểm bàn phím dày 3 điểm ảnh, vùng chạm nút tối thiểu 48 đến 60 điểm ảnh và thuộc tính thông báo tự động `aria-live=\"polite\"` cho trình đọc màn hình.")

    add_sec_level2(doc, "5.2.2", "Kết quả thực hiện kịch bản kiểm thử tích hợp trên ba nền tảng")
    add_para(doc, "Hệ thống đã được kiểm thử toàn diện trên máy tính chạy Windows 11 (Visual Studio Code, tên miền bảo mật nội bộ `https://vnd-vision.ai`), trên hạ tầng đám mây trực tuyến Render (`https://vnd-vision-ai.onrender.com`), trên điện thoại iPhone thực tế (trình duyệt Safari và trình duyệt nhúng trong Zalo) và trên gói cài đặt Android ngoại tuyến. Kết quả 10 kịch bản kiểm thử chức năng và phi chức năng được tổng hợp tại Bảng 5.3.")

    add_table_309(
        doc, "5.3", "Kết quả thực hiện 10 kịch bản kiểm thử tích hợp toàn hệ thống năm 2026",
        ["Mã kiểm thử", "Nội dung kiểm thử", "Môi trường thực hiện", "Kết quả ghi nhận thực tế", "Đánh giá"],
        [
            ["TC01", "Khởi động một chạm F5 và tên miền HTTPS nội bộ", "VS Code, Chrome máy tính", "Tự bật dịch vụ AI cổng 8001, mở thẳng https://vnd-vision.ai có chứng chỉ SSL hợp lệ, bật được máy quay.", "Đạt"],
            ["TC02", "Đánh giá độ chính xác trên 317 ảnh tiền thật", "Dịch vụ AI LiteRT 4 đầu ra", "Nhận đúng 306/317 mẫu (96,53%), thời gian xử lý trung bình 46,2 ms, 0 trường hợp tiền thật bị chặn nhầm.", "Đạt"],
            ["TC03", "Nhận diện tờ 500.000 VNĐ dọc trên nền xanh", "Trang Nhận diện ảnh Web", "Thuật toán đa góc nhìn loại bỏ nhiễu bàn phím xanh, nhận đúng 500.000 VNĐ (81,2%) kèm bản đồ nhiệt.", "Đạt"],
            ["TC04", "Quét tờ 5.000 VNĐ hai mặt trên iPhone", "Safari iPhone (640×400)", "Ánh xạ đúng khung cắt giữ trọn 4 góc số, nhận đúng 5.000 VNĐ ở cả mặt trước (77,5%) và mặt sau (86,4%).", "Đạt"],
            ["TC05", "Chặn 5 nhóm vật thể lạ và khuôn mặt người", "Máy quay Web và iPhone", "Chặn 5/5 tình huống sang Không phải tiền, thanh xác suất vị trí số 1 hiển thị đồng bộ không gây hiểu nhầm.", "Đạt"],
            ["TC06", "Vận hành đám mây Render giới hạn 512 MB RAM", "Render Cloud trực tuyến", "Bộ máy LiteRT 4 đầu ra chỉ dùng ~85 MB RAM, phản hồi HTTP 200 ổn định, triệt tiêu hoàn toàn lỗi tràn nhớ 502.", "Đạt"],
            ["TC07", "Chống đơ máy ảnh và tương thích Zalo / Safari", "iPhone (Safari PWA, Zalo)", "Quét liên tục trên 180 khung không dừng máy ảnh khi đọc Web Audio; gửi khung hình không cần cookie phiên.", "Đạt"],
            ["TC08", "Kiểm chứng độ bảo toàn sau lượng tử hóa TFLite", "Tập 60 ảnh thật 10 lớp", "Tệp 2,83 MB đạt tỷ lệ đồng thuận nhãn 60/60 (100,0%) so với mô hình Keras 26,95 MB.", "Đạt"],
            ["TC09", "Quét ngoại tuyến và phản hồi rung trên Android", "NhanDienTienAI.apk (chế độ máy bay)", "Nhận diện mượt không cần Internet, đọc tiếng Việt rõ ràng và rung chính xác theo bảng mã 9 mệnh giá.", "Đạt"],
            ["TC10", "Kiểm tra tiêu chuẩn giao diện trợ năng WCAG AA", "Trình duyệt máy tính, di động", "Tương phản chữ đạt từ 5,0:1 đến 12,5:1, điều hướng phím Tab rõ nét, hiển thị tốt ở bề rộng 375px đến 1440px.", "Đạt"],
        ],
        [1.8, 3.3, 3.0, 5.8, 1.6],
        col_aligns=[WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.JUSTIFY, WD_ALIGN_PARAGRAPH.CENTER],
        source="Nhật ký kiểm thử phần mềm của tác giả, 2026"
    )

    # ==================== CHƯƠNG 6: KẾT LUẬN VÀ KIẾN NGHỊ ====================
    add_chapter_309(doc, 6, "KẾT LUẬN VÀ KIẾN NGHỊ")

    add_sec_level1(doc, "6.1", "Kết luận")
    add_para(doc, "Đối chiếu với mục tiêu nghiên cứu đặt ra ban đầu, Đồ án cơ sở 02 với đề tài “Xây dựng hệ thống AI nhận diện mệnh giá tiền Việt Nam hỗ trợ người khiếm thị” đã hoàn thành toàn diện cả về chiều sâu thuật toán học sâu lẫn khả năng triển khai phần mềm thực tế trên ba nền tảng thiết bị. Những kết quả chính đạt được của đề tài được đúc kết cụ thể như sau:")
    add_dash_item(doc, "Hoàn thiện lõi nhận diện độ chính xác 96,53% và chống nhận nhầm vật thể lạ: ", "Từ mô hình học chuyển giao *MobileNetV2* đạt 92,79% trên tập kiểm thử độc lập 499 ảnh, đề tài đã xây dựng thành công cơ chế suy luận đa góc nhìn nhận biết vùng cắt kết hợp dung hợp xác suất tâm cụm đa tỷ lệ và bộ lọc vật thể lạ hai tầng (1.280 chiều và 256 chiều). Giải pháp này nâng độ chính xác trên 317 ảnh tiền thật tự chụp lên 96,53% (306/317 mẫu; các mệnh giá 1.000 VNĐ, 5.000 VNĐ, 20.000 VNĐ đạt 100%), khắc phục triệt để hiện tượng nhầm lẫn do nền màu xanh hoặc cắt mất góc số mệnh giá, đồng thời loại bỏ 100% các mẫu vật thể lạ thử nghiệm mà không từ chối nhầm tờ tiền thật.")
    add_dash_item(doc, "Tối ưu hóa kiến trúc suy luận đám mây siêu nhẹ 85 MB bộ nhớ kèm bản đồ nhiệt giải tích: ", "Bằng cách xuất mô hình sang định dạng *LiteRT* bốn đầu ra dấu phẩy động 32 bit (`server_mobilenetv2_full.tflite`, dung lượng 9,71 MB) và thiết lập công thức tính bản đồ nhiệt *Grad-CAM* giải tích có sai số dưới 2,1 × 10^-7, mức tiêu thụ bộ nhớ RAM của máy chủ AI giảm từ khoảng 650 MB xuống chỉ còn khoảng 85 MB, thời gian xử lý trên CPU đạt 36 – 56 mili-giây và vận hành ổn định 24/7 trên hạ tầng đám mây trực tuyến Render (`https://vnd-vision-ai.onrender.com`).")
    add_dash_item(doc, "Xây dựng ứng dụng Web chuẩn trợ năng WCAG AA và ứng dụng iPhone PWA mượt mà: ", "Ứng dụng Web ASP.NET Core 8 MVC được thiết kế theo phong cách tối giản Thụy Sĩ sáng rõ, độ tương phản cao, sử dụng bộ phông chữ trợ năng *Lexend* và *Source Sans 3*, tự động khởi chạy tiến trình AI khi nhấn phím F5 và hỗ trợ tên miền bảo mật nội bộ `https://vnd-vision.ai`. Phiên bản ứng dụng di động `/Recognize/Mobile` sử dụng giao diện âm thanh *Web Audio API* và cơ chế gửi ảnh không trạng thái, giải quyết dứt điểm lỗi đứng máy ảnh sau khi phát tiếng nói trên Safari iPhone cũng như hoạt động trơn tru ngay trong trình duyệt nhúng của Zalo.")
    add_dash_item(doc, "Đóng gói hoàn chỉnh ứng dụng Android chạy ngoại tuyến 100% có phản hồi xúc giác: ", "Mô hình lượng tử hóa `currency_mobilenetv2.tflite` (2,83 MB, nhỏ hơn 9,5 lần và đồng thuận nhãn 100% trên tập đối chiếu) đã được tích hợp vào gói cài đặt `NhanDienTienAI.apk`, cung cấp đầy đủ thao tác chạm toàn màn hình để quét, giọng đọc tiếng Việt không cần Internet, đèn trợ sáng và chín mẫu nhịp rung xúc giác giúp người khiếm thị nhận biết mệnh giá tiền an toàn, kín đáo trong mọi môi trường.")
    add_para(doc, "Bên cạnh những kết quả đạt được, hệ thống hiện vẫn còn giới hạn ở phạm vi nhận diện từng tờ tiền đơn lẻ đặt trong khung ngắm; trong điều kiện tờ tiền bị gấp nát quá mức hoặc lóa sáng phản quang gắt trên bề mặt polymer, người dùng cần giữ ổn định lại góc cầm theo hướng dẫn giọng nói; đồng thời bộ lọc tâm cụm hai tầng hiện mới vận hành trên dịch vụ máy chủ mà chưa nhúng trực tiếp vào tệp mô hình ngoại tuyến 2,83 MB của Android.")

    add_sec_level1(doc, "6.2", "Kiến nghị")
    add_para(doc, "Từ kết quả nghiên cứu và những hạn chế đã phân tích, tác giả đề xuất các kiến nghị ứng dụng và hướng phát triển tiếp theo gắn liền với chủ đề hỗ trợ người khiếm thị:")
    add_dash_item(doc, "Phát hiện đồng thời nhiều tờ tiền và tự động cộng tổng giá trị: ", "Kết hợp mô hình phát hiện đối tượng thời gian thực gọn nhẹ như *YOLOv8-Nano* hoặc *YOLO11-Nano* ở tầng định vị khung bao với mạng phân loại mệnh giá hiện có để nhận diện và đọc to tổng số tiền của nhiều tờ tiền đặt cạnh nhau trong một lần quét, hỗ trợ người khiếm thị kiểm đếm nhanh tiền thối lại.")
    add_dash_item(doc, "Tích hợp bộ lọc vật thể lạ hai tầng vào mô hình Android ngoại tuyến và phát triển bản iOS gốc: ", "Xuất tệp *LiteRT* đa đầu ra cho ứng dụng Android để thực thi phép kiểm định tâm cụm 1.280 chiều và 256 chiều ngay trên thiết bị không cần mạng, đồng thời chuyển đổi mô hình sang định dạng *CoreML* để biên dịch ứng dụng iOS gốc bằng ngôn ngữ Swift khi có thiết bị phát triển macOS.")
    add_dash_item(doc, "Mở rộng dữ liệu tiền cũ nát và bổ sung cảnh báo đặc điểm bảo an cơ bản: ", "Phối hợp thu thập thêm dữ liệu ảnh tiền bị nhăn, gập góc, ướt hoặc chụp ngược sáng cùng các vùng đặc trưng bảo an trên tiền polymer (cửa sổ trong suốt, mảng chữ dập nổi) để nâng cao độ bền vững của mô hình và hỗ trợ cảnh báo sớm các tờ tiền có dấu hiệu bất thường.")
    add_dash_item(doc, "Tăng cường điều khiển rảnh tay bằng giọng nói và hợp tác thử nghiệm cộng đồng: ", "Tích hợp lệnh điều khiển bằng giọng nói tiếng Việt tương thích sâu với trình đọc màn hình *TalkBack* trên Android và *VoiceOver* trên iOS, tự động bật đèn trợ sáng theo cảm biến cường độ sáng môi trường và triển khai thử nghiệm thực tế tại các hội người mù địa phương để tiếp nhận phản hồi cải tiến sản phẩm.")

    # ==================== TÀI LIỆU THAM KHẢO (Mục 1.2.7 & 2.11 — trang 6, 7, 15–17) ====================
    add_front_heading(doc, "TÀI LIỆU THAM KHẢO", page_break=True, in_toc=True)

    p_vi = doc.add_paragraph()
    p_vi.paragraph_format.space_before = Pt(6)
    p_vi.paragraph_format.space_after = Pt(2)
    p_vi.paragraph_format.line_spacing = 1.0
    p_vi.paragraph_format.keep_with_next = True
    set_run_font(p_vi.add_run("Tài liệu tiếng Việt"), size=13, bold=True)

    # Xếp ABC theo Tên đối với tác giả người Việt (An -> Tuấn) và chữ cái đầu cơ quan (Trường)
    add_reference_item(
        doc,
        "Phạm Nguyễn Trường An và cộng sự (2023), ",
        "Tài liệu hướng dẫn thực hành Phát triển ứng dụng Web với ASP.NET Core MVC",
        ". Khoa Công nghệ thông tin, Trường Đại học Nam Cần Thơ, Cần Thơ. 112 trang."
    )
    add_reference_item(
        doc,
        "Trường Đại học Nam Cần Thơ (2016), ",
        "Quyết định số 309/QĐ-ĐHNCT ngày 08/12/2016 về việc ban hành quy định cách trình bày chuyên đề, tiểu luận, khóa luận tốt nghiệp, đồ án tốt nghiệp",
        ". Trường Đại học Nam Cần Thơ, Cần Thơ. 18 trang."
    )
    add_reference_item(
        doc,
        "Nguyễn Thanh Tuấn (2020), ",
        "Học sâu cơ bản và ứng dụng trong thị giác máy tính",
        ". Nhà xuất bản Khoa học và Kỹ thuật, Hà Nội. 264 trang."
    )

    p_en = doc.add_paragraph()
    p_en.paragraph_format.space_before = Pt(10)
    p_en.paragraph_format.space_after = Pt(2)
    p_en.paragraph_format.line_spacing = 1.0
    p_en.paragraph_format.keep_with_next = True
    set_run_font(p_en.add_run("Tài liệu tiếng Anh"), size=13, bold=True)

    # Xếp ABC theo Họ tác giả / Tên tổ chức nước ngoài: Google -> Lee -> Microsoft -> Mozilla -> Sandler -> Selvaraju
    add_reference_item(
        doc,
        "Google (2024), ",
        "LiteRT (TensorFlow Lite) and Android CameraX Developer Documentation",
        ". https://ai.google.dev/edge/litert, accessed on 15/11/2026."
    )
    add_reference_item(
        doc,
        "Lee, K., K. Lee, H. Lee and J. Shin (2018), A Simple Unified Framework for Detecting Out-of-Distribution Samples and Adversarial Attacks. In: S. Bengio, H. Wallach, H. Larochelle, K. Grauman, N. Cesa-Bianchi and R. Garnett (Editors). ",
        "Advances in Neural Information Processing Systems 31 (NeurIPS 2018)",
        ". 3-8 December 2018, Montréal, Canada. Curran Associates, Inc., Red Hook, New York. pp. 7167-7177."
    )
    add_reference_item(
        doc,
        "Microsoft (2024), ",
        "ASP.NET Core 8.0 Model-View-Controller Official Documentation",
        ". https://learn.microsoft.com/en-us/aspnet/core/mvc/overview, accessed on 10/11/2026."
    )
    add_reference_item(
        doc,
        "Mozilla Developer Network (2024), ",
        "Progressive Web Apps and Web Audio API Specification Guide",
        ". https://developer.mozilla.org/en-US/docs/Web/API/Web_Audio_API, accessed on 18/11/2026."
    )
    add_reference_item(
        doc,
        "Sandler, M., A. Howard, M. Zhu, A. Zhmoginov and L.-C. Chen (2018), MobileNetV2: Inverted Residuals and Linear Bottlenecks. ",
        "Proceedings of the IEEE/CVF Conference on Computer Vision and Pattern Recognition (CVPR)",
        ", 18-22 June 2018, Salt Lake City, Utah, USA. IEEE, New York: 4510-4520."
    )
    add_reference_item(
        doc,
        "Selvaraju, R.R., M. Cogswell, A. Das, R. Vedantam, D. Parikh and D. Batra (2017), Grad-CAM: Visual Explanations from Deep Networks via Gradient-based Localization. ",
        "Proceedings of the IEEE International Conference on Computer Vision (ICCV)",
        ", 22-29 October 2017, Venice, Italy. IEEE, New York: 618-626."
    )

    # ==================== PHỤ LỤC (Mục 1.2.2 & 2.12 — cách dòng 1,0; không ghi mục con vào Mục lục) ====================
    add_front_heading(doc, "PHỤ LỤC", page_break=True, in_toc=True)

    def add_app_heading(text):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        set_run_font(p.add_run(text), size=13, bold=True)
        return p

    def add_app_line(bold_prefix, text):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.first_line_indent = Cm(1.0)
        if bold_prefix:
            set_run_font(p.add_run(bold_prefix), size=13, bold=True)
        add_run_with_latin(p, text, size=13)
        return p

    add_app_heading("Phụ lục A: Danh mục cấu trúc thư mục và tệp trọng yếu của hệ thống")
    add_table_309(
        doc, "A.1", "Cấu trúc các thư mục và tệp mã nguồn chính tại thư mục D:\\DoAn2_NhanDienTien",
        ["STT", "Đường dẫn thư mục / tệp", "Vai trò trong hệ thống"],
        [
            ["1", "AIService/currency_model.py", "Lõi suy luận LiteRT 4 đầu ra / Keras, đa góc nhìn ROI, lọc OOD 2 tầng và Grad-CAM giải tích."],
            ["2", "AIService/main.py", "Dịch vụ FastAPI cung cấp các điểm cuối /health, /predict, /reload và /tts ở cổng 8001."],
            ["3", "WebApp/Program.cs", "Khởi tạo ứng dụng ASP.NET Core 8 MVC, tự nhận chứng chỉ SSL nội bộ và tự bật dịch vụ AI."],
            ["4", "WebApp/Views/Recognize/Mobile.cshtml", "Giao diện ứng dụng toàn màn hình cho iPhone PWA tích hợp Web Audio API và cắt khung 640×400."],
            ["5", "WebApp/wwwroot/css/site.css", "Hệ thống giao diện sáng tối giản Thụy Sĩ tương phản cao đạt chuẩn trợ năng WCAG mức AA."],
            ["6", "MobileApp/app/src/main/kotlin/...", "Mã nguồn ứng dụng Android ngoại tuyến (MainActivity, CurrencyClassifier, FeedbackHelper)."],
            ["7", "models/server_mobilenetv2_full.tflite", "Tệp mô hình máy chủ 4 đầu ra định dạng 32 bit (9,71 MB) tối ưu 85 MB RAM cho đám mây Render."],
            ["8", "models/money_prototypes.npz", "Tâm cụm chuẩn hóa 2 tầng (1.280 và 256 chiều), hệ số khử lệch lớp và trọng số Grad-CAM giải tích."],
            ["9", "models/currency_mobilenetv2.tflite", "Tệp mô hình lượng tử hóa dải động (2,83 MB) nhúng trong ứng dụng Android ngoại tuyến."],
            ["10", "render.yaml", "Cấu hình triển khai tự động hai vùng chứa Docker lên hạ tầng đám mây trực tuyến Render."],
        ],
        [1.3, 5.6, 8.6],
        col_aligns=[WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.JUSTIFY],
        track_in_list=True
    )

    add_app_heading("Phụ lục B: Hướng dẫn cài đặt và vận hành trên máy cục bộ (Visual Studio Code)")
    add_app_line("B.1 Thiết lập tên miền bảo mật nội bộ (chạy một lần duy nhất): ", "Tại thư mục gốc `D:\\DoAn2_NhanDienTien`, nhấp đúp chạy tệp `setup_domain.bat` (hoặc chạy `.\\setup_domain.ps1` trong PowerShell) và xác nhận quyền quản trị để hệ thống tự động tạo chứng chỉ SSL tin cậy, ánh xạ tên miền `vnd-vision.ai` và kích hoạt chuyển tiếp cổng 443 sang 5051.")
    add_app_line("B.2 Khởi chạy toàn bộ hệ thống bằng một phím F5: ", "Mở thư mục `D:\\DoAn2_NhanDienTien` bằng phần mềm Visual Studio Code và nhấn phím `F5`. Dịch vụ nền `AiServiceLauncher` sẽ tự động bật tiến trình AI Python ở cổng 8001 và mở trình duyệt trực tiếp tại địa chỉ bảo mật `https://vnd-vision.ai`.")

    add_app_heading("Phụ lục C: Địa chỉ truy cập trực tuyến 24/7 và hướng dẫn cài đặt trên điện thoại")
    add_app_line("C.1 Kho mã nguồn công khai trên GitHub: ", "`https://github.com/tisncute/DoAn2_VND-VISION-AI`.")
    add_app_line("C.2 Hệ thống Web trực tuyến trên đám mây Render: ", "`https://vnd-vision-ai.onrender.com` (kiểm tra trạng thái mô hình AI tại `https://vnd-vision-ai-engine.onrender.com/health`).")
    add_app_line("C.3 Cài đặt làm ứng dụng trên điện thoại iPhone: ", "Mở đường dẫn `https://vnd-vision-ai.onrender.com/Recognize/Mobile` bằng trình duyệt Safari trên iPhone, chạm biểu tượng Chia sẻ ở thanh dưới cùng, chọn mục Thêm vào Màn hình chính rồi bấm Thêm để khởi chạy toàn màn hình.")
    add_app_line("C.4 Cài đặt ứng dụng Android chạy ngoại tuyến hoàn toàn: ", "Tải tệp `NhanDienTienAI.apk` trực tiếp từ nút Tải APK Android trên Trang chủ (hoặc chép từ thư mục gốc dự án sang điện thoại Android 8.0 trở lên), tiến hành cài đặt, cấp quyền máy ảnh và sử dụng không cần kết nối mạng.")

    # ------------------------------------------------------------------
    # ĐIỀN MỤC LỤC, DANH SÁCH BẢNG, DANH SÁCH HÌNH KÈM TRƯỜNG SỐ TRANG THỰC (PAGEREF)
    # ------------------------------------------------------------------
    populate_index_entries([toc_anchor], _TOC_ITEMS, is_toc=True)
    populate_index_entries([tbl_anchor], _TABLE_ITEMS, is_toc=False)
    populate_index_entries([fig_anchor], _FIGURE_ITEMS, is_toc=False)

    # Bật cờ updateFields khi mở Word
    settings = doc.settings.element
    if settings.find(qn("w:updateFields")) is None:
        uf = OxmlElement("w:updateFields")
        uf.set(qn("w:val"), "true")
        settings.append(uf)

    doc.save(OUT_DOCX)
    print("SAVED_RAW_309_DOCX:", OUT_DOCX)
    update_fields_via_word(OUT_DOCX)


def update_fields_via_word(docx_path):
    """Dùng Microsoft Word COM (hoặc WPS Writer dự phòng) cập nhật chính xác số trang PAGEREF thực tế và lưu lại."""
    ps_script = f"""
$path = "{docx_path}"
$app = $null
try {{
    try {{ $app = New-Object -ComObject Word.Application }}
    catch {{ $app = New-Object -ComObject Kwps.Application }}
    $app.Visible = $false
    $app.DisplayAlerts = 0
    $doc = $app.Documents.Open($path)
    for ($pass = 1; $pass -le 2; $pass++) {{
        $doc.Repaginate()
        foreach ($story in $doc.StoryRanges) {{
            $story.Fields.Update() | Out-Null
        }}
        $doc.Fields.Update() | Out-Null
    }}
    $doc.Save()
    $pages = $doc.ComputeStatistics(2)
    Write-Host "WORD_FIELDS_UPDATED_OK TOTAL_PAGES=$pages"
    $doc.Close($false)
}} finally {{
    if ($app -ne $null) {{
        try {{ $app.Quit() }} catch {{}}
    }}
}}
"""
    res = subprocess.run(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps_script],
        capture_output=True, text=True, timeout=90
    )
    print(res.stdout.strip())
    if res.stderr.strip():
        print("WORD_COM_WARN:", res.stderr.strip()[:300])


if __name__ == "__main__":
    create_report()
