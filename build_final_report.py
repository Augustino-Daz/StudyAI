"""Trình tạo Báo cáo Bài tập lớn Học phần Tương tác Người Máy hoàn chỉnh (.docx)
theo đúng cấu trúc báo cáo mẫu Đại học Quy Nhơn, tích hợp ảnh Figma (Bản mẫu 2 & Bản chi tiết),
kết quả khảo sát thực tế (n=20) và kết quả thực nghiệm StudyAI (50 RAG, 16 Quiz, 14 Flashcards).
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import List, Optional, Tuple

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Inches, Pt, RGBColor

from generate_report_charts import parse_survey

BASE_DIR = Path(__file__).resolve().parent
FIGMA_DIR = BASE_DIR / "report_assets" / "figma"
CHARTS_DIR = BASE_DIR / "report_assets" / "charts"
EXP_JSON = BASE_DIR / "data" / "experiment_results.json"
OUT_DOCX = BASE_DIR / "Bao_cao_BTL_Tuong_Tac_Nguoi_May_StudyAI.docx"

NAVY = RGBColor(0x1E, 0x1B, 0x4B)
INDIGO = RGBColor(0x43, 0x38, 0xCA)
DARK = RGBColor(0x0F, 0x17, 0x2A)
MUTED = RGBColor(0x47, 0x55, 0x69)


def _set_cell_shading(cell, fill_hex: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def _set_table_borders(table, color: str = "CBD5E1") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def _add_hyperlink(paragraph, url: str, display_text: Optional[str] = None) -> None:
    """Chèn siêu liên kết (hyperlink) có thể bấm trực tiếp trong Microsoft Word."""
    part = paragraph.part
    r_id = part.relate_to(url, RELATIONSHIP_TYPE.HYPERLINK, is_external=True)

    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)

    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")

    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Times New Roman")
    rFonts.set(qn("w:hAnsi"), "Times New Roman")
    rFonts.set(qn("w:cs"), "Times New Roman")
    rPr.append(rFonts)

    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "25")  # 12.5pt
    rPr.append(sz)

    color = OxmlElement("w:color")
    color.set(qn("w:val"), "1D4ED8")
    rPr.append(color)

    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)

    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = display_text or url
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def _add_ref_item(doc: Document, number: int, citation: str, links: List[Tuple[str, str]]) -> None:
    """Thêm một mục tài liệu tham khảo kèm đường link bấm trực tiếp được."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.25
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.left_indent = Cm(0.6)
    p.paragraph_format.first_line_indent = Cm(-0.6)

    r_num = p.add_run(f"[{number}] ")
    r_num.font.name = "Times New Roman"
    r_num.font.size = Pt(12.5)
    r_num.bold = True

    r_txt = p.add_run(citation)
    r_txt.font.name = "Times New Roman"
    r_txt.font.size = Pt(12.5)

    for idx, (label, url) in enumerate(links):
        sep = " — " if idx == 0 else "; "
        r_sep = p.add_run(sep)
        r_sep.font.name = "Times New Roman"
        r_sep.font.size = Pt(12.5)
        if label:
            r_lbl = p.add_run(f"{label}: ")
            r_lbl.font.name = "Times New Roman"
            r_lbl.font.size = Pt(12.5)
        _add_hyperlink(p, url, url)


def _add_page_number_field(paragraph) -> None:
    run = paragraph.add_run()
    fldChar1 = OxmlElement("w:fldChar")
    fldChar1.set(qn("w:fldCharType"), "begin")
    instrText = OxmlElement("w:instrText")
    instrText.set(qn("xml:space"), "preserve")
    instrText.text = "PAGE"
    fldChar2 = OxmlElement("w:fldChar")
    fldChar2.set(qn("w:fldCharType"), "separate")
    fldChar3 = OxmlElement("w:fldChar")
    fldChar3.set(qn("w:fldCharType"), "end")
    r = run._r
    r.append(fldChar1)
    r.append(instrText)
    r.append(fldChar2)
    r.append(fldChar3)
    run.font.name = "Times New Roman"
    run.font.size = Pt(11)
    run.font.color.rgb = MUTED


def _configure_document() -> Document:
    doc = Document()

    # Chuẩn A4 & căn lề theo quy định báo cáo đại học (trái 3cm, phải 2cm, trên/dưới 2.2cm)
    for sec in doc.sections:
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.top_margin = Cm(2.2)
        sec.bottom_margin = Cm(2.2)
        sec.left_margin = Cm(2.8)
        sec.right_margin = Cm(2.0)
        sec.different_first_page_header_footer = True

        # Header các trang nội dung
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hdr.add_run("TƯƠNG TÁC NGƯỜI MÁY  |  NGÔ BÁ ĐẠT — STUDYAI (DÒ BÀI AI)")
        hr.font.name = "Times New Roman"
        hr.font.size = Pt(9.5)
        hr.font.italic = True
        hr.font.color.rgb = MUTED

        # Footer số trang tự động
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _add_page_number_field(ftr)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(13)
    normal.font.color.rgb = DARK
    normal.paragraph_format.line_spacing = 1.3
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    return doc


def _add_h1(doc: Document, text: str, page_break: bool = False) -> None:
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(15)
    r.bold = True
    r.font.color.rgb = NAVY


def _add_h2(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(13.5)
    r.bold = True
    r.font.color.rgb = INDIGO


def _add_h3(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(13)
    r.bold = True
    r.font.color.rgb = DARK


def _add_para(doc: Document, text: str, bold_prefix: str = "", italic: bool = False) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.3
    p.paragraph_format.space_after = Pt(5)
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.font.name = "Times New Roman"
        rb.font.size = Pt(13)
        rb.bold = True
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(13)
    r.italic = italic


def _add_bullet(doc: Document, text: str, bold_prefix: str = "") -> None:
    p = doc.add_paragraph(style="List Bullet")
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.25
    p.paragraph_format.space_after = Pt(3)
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.font.name = "Times New Roman"
        rb.font.size = Pt(12.5)
        rb.bold = True
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(12.5)


def _add_table(doc: Document, headers: List[str], rows: List[List[str]], col_widths_cm: Optional[List[float]] = None) -> None:
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(tbl)

    for c_i, h in enumerate(headers):
        cell = tbl.rows[0].cells[c_i]
        _set_cell_shading(cell, "EEF2FF")
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(h)
        r.font.name = "Times New Roman"
        r.font.size = Pt(11.5)
        r.bold = True
        r.font.color.rgb = NAVY

    for r_i, row_vals in enumerate(rows, start=1):
        bg = "FFFFFF" if r_i % 2 == 1 else "F8FAFC"
        for c_i, val in enumerate(row_vals):
            cell = tbl.rows[r_i].cells[c_i]
            _set_cell_shading(cell, bg)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(2.5)
            p.paragraph_format.space_after = Pt(2.5)
            r = p.add_run(str(val))
            r.font.name = "Times New Roman"
            r.font.size = Pt(11)
            r.font.color.rgb = DARK

    if col_widths_cm:
        for row in tbl.rows:
            for c_i, w_cm in enumerate(col_widths_cm):
                row.cells[c_i].width = Cm(w_cm)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)


def _add_image_with_caption(doc: Document, img_path: Optional[Path], caption: str, width_inches: float = 6.1) -> None:
    if img_path and img_path.exists():
        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.paragraph_format.space_before = Pt(4)
        p_img.paragraph_format.space_after = Pt(3)
        p_img.paragraph_format.keep_with_next = True
        p_img.add_run().add_picture(str(img_path), width=Inches(width_inches))
    else:
        # Khung giữ chỗ gọn gàng cho 3 ảnh chưa xuất do giới hạn Figma Starter plan
        tbl = doc.add_table(rows=1, cols=1)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        _set_table_borders(tbl, color="818CF8")
        cell = tbl.rows[0].cells[0]
        _set_cell_shading(cell, "F5F3FF")
        p_box = cell.paragraphs[0]
        p_box.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_box.paragraph_format.space_before = Pt(18)
        p_box.paragraph_format.space_after = Pt(18)
        r = p_box.add_run(f"[Vị trí chèn ảnh chụp màn hình từ Figma: {caption}]")
        r.font.name = "Times New Roman"
        r.font.size = Pt(11.5)
        r.italic = True
        r.font.color.rgb = INDIGO

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(2)
    p_cap.paragraph_format.space_after = Pt(8)
    rc = p_cap.add_run(caption)
    rc.font.name = "Times New Roman"
    rc.font.size = Pt(11.5)
    rc.italic = True
    rc.font.color.rgb = MUTED


def _add_cover_page(doc: Document) -> None:
    def center_line(text: str, size: float, bold: bool = False, color=DARK, space_after: float = 6):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(space_after)
        r = p.add_run(text)
        r.font.name = "Times New Roman"
        r.font.size = Pt(size)
        r.bold = bold
        r.font.color.rgb = color

    center_line("TRƯỜNG ĐẠI HỌC QUY NHƠN", 14, True, NAVY, 3)
    center_line("KHOA CÔNG NGHỆ THÔNG TIN", 14, True, NAVY, 4)
    center_line("──────── ❖ ────────", 12, False, INDIGO, 26)

    center_line("BÁO CÁO BÀI TẬP LỚN", 20, True, NAVY, 8)
    center_line("HỌC PHẦN: TƯƠNG TÁC NGƯỜI MÁY", 15, True, INDIGO, 20)

    # Khung tiêu đề đề tài nổi bật
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(tbl, color="4F46E5")
    cell = tbl.rows[0].cells[0]
    _set_cell_shading(cell, "EEF2FF")
    p_t = cell.paragraphs[0]
    p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_t.paragraph_format.space_before = Pt(12)
    p_t.paragraph_format.space_after = Pt(12)
    rt = p_t.add_run(
        "CHỦ ĐỀ: XÂY DỰNG GIAO DIỆN TƯƠNG TÁC VÀ HỆ THỐNG HỘI THOẠI THÔNG MINH\n"
        "HỖ TRỢ HỌC TẬP BẰNG LLM VÀ RAG (STUDYAI / DÒ BÀI AI)"
    )
    rt.font.name = "Times New Roman"
    rt.font.size = Pt(14.5)
    rt.bold = True
    rt.font.color.rgb = NAVY

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(28)

    info_rows = [
        ("Giảng viên hướng dẫn:", "TS. LÊ QUANG HÙNG"),
        ("Lớp học phần:", "[Điền mã lớp học phần]"),
        ("Sinh viên thực hiện:", "NGÔ BÁ ĐẠT"),
        ("Mã sinh viên:", "[Điền mã sinh viên]"),
        ("Chuyên ngành:", "[Công nghệ thông tin / Trí tuệ nhân tạo]"),
    ]
    info_tbl = doc.add_table(rows=len(info_rows), cols=2)
    info_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    for idx, (k, v) in enumerate(info_rows):
        c0, c1 = info_tbl.rows[idx].cells
        c0.width = Cm(6.0)
        c1.width = Cm(8.5)
        p0 = c0.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.LEFT
        r0 = p0.add_run(k)
        r0.font.name = "Times New Roman"
        r0.font.size = Pt(13)
        r0.bold = True
        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.LEFT
        r1 = p1.add_run(v)
        r1.font.name = "Times New Roman"
        r1.font.size = Pt(13)
        r1.bold = idx in (0, 2)

    sp2 = doc.add_paragraph()
    sp2.paragraph_format.space_after = Pt(55)
    center_line("Bình Định, Tháng 11 năm 2026", 13, True, DARK, 0)


def _add_acknowledgement_and_toc(doc: Document) -> None:
    _add_h1(doc, "LỜI CẢM ƠN", page_break=True)
    _add_para(
        doc,
        "Em xin bày tỏ lòng biết ơn chân thành và sâu sắc nhất tới Thầy – Tiến sĩ Lê Quang Hùng, "
        "người đã tận tình giảng dạy, truyền đạt những kiến thức nền tảng và kinh nghiệm thực tiễn quý báu "
        "trong suốt học phần Tương tác Người Máy.",
    )
    _add_para(
        doc,
        "Thông qua các bài giảng và hướng dẫn chi tiết của Thầy, em không chỉ nắm vững các nguyên lý thiết kế "
        "giao diện lấy người dùng làm trung tâm (UCD), quy trình phác thảo, đánh giá tính khả dụng mà còn biết cách "
        "kết hợp các công nghệ Trí tuệ nhân tạo hiện đại như Mô hình ngôn ngữ lớn (LLM) và Retrieval-Augmented Generation (RAG) "
        "để xây dựng hệ thống hội thoại hỗ trợ học tập StudyAI (Dò Bài AI) thiết thực cho sinh viên.",
    )
    _add_para(
        doc,
        "Em cũng xin gửi lời cảm ơn tới các anh chị, bạn bè và 20 người tham gia khảo sát đã dành thời gian trải nghiệm "
        "bản thiết kế Figma, đóng góp nhiều nhận xét khách quan giúp em hoàn thiện sản phẩm tốt hơn. Do thời gian và "
        "kinh nghiệm còn hạn chế, báo cáo khó tránh khỏi thiếu sót; em rất mong nhận được ý kiến nhận xét của Thầy để tiếp tục hoàn thiện.",
    )
    p_sig = doc.add_paragraph()
    p_sig.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_sig.paragraph_format.space_before = Pt(12)
    rs = p_sig.add_run("Trân trọng,\nNgô Bá Đạt")
    rs.font.name = "Times New Roman"
    rs.font.size = Pt(13)
    rs.bold = True

    _add_h1(doc, "MỤC LỤC NỘI DUNG", page_break=True)
    toc_items = [
        ("I. Giới thiệu đề tài hệ thống hội thoại hỗ trợ học tập StudyAI (Dò Bài AI)", "Lý do chọn đề tài, định nghĩa bài toán, mục đích – nhiệm vụ, đối tượng – phạm vi, đề tài tham khảo"),
        ("II. Khảo sát các hệ thống hỗ trợ học tập trong nước", "Azota, Onluyen.vn, SHub Classroom (mô tả, ưu/nhược điểm, bảng so sánh)"),
        ("III. Khảo sát các hệ thống hỗ trợ học tập ở nước ngoài", "Google NotebookLM, Quizlet, ChatPDF (nguồn gốc, ưu/nhược điểm, bài học thiết kế)"),
        ("IV. Khảo sát nhu cầu người dùng", "Phân nhóm 2 lớp người dùng (Sinh viên tự học & Giảng viên/Trợ giảng) kèm 5 hồ sơ Persona"),
        ("V. Bản phác thảo lần 1 (Bản mẫu 2 trên Figma)", "Tổng quan và phân tích 12 màn hình giao diện kèm ảnh chụp trực tiếp từ Figma"),
        ("VI. Bản phác thảo lần 2 — Bản phác thảo chi tiết (Figma)", "Cơ sở lý luận, cải tiến HCI và đặc tả 10 màn hình hoàn thiện"),
        ("VII. Khảo sát ý kiến người dùng về bản thiết kế", "Phân tích dữ liệu khảo sát thực tế (n = 20), biểu đồ 9 tiêu chí UI/UX, nhận xét và đánh giá"),
        ("VIII. Chatbot — Hệ thống hội thoại hỗ trợ học tập bằng LLM và RAG", "Lý thuyết Chatbot & RAG, kiến trúc StudyAI, giao diện nút dấu cộng (+), thực nghiệm 5 bộ dữ liệu song ngữ"),
        ("IX. Kết luận và hướng phát triển", "Kết quả đạt được, hạn chế tồn tại và lộ trình mở rộng hệ thống"),
        ("X. Tài liệu tham khảo", "Danh mục tài liệu học thuật và công nghệ sử dụng"),
    ]
    _add_table(doc, ["Mục báo cáo", "Nội dung chính"], [[a, b] for a, b in toc_items], [6.5, 9.7])


def build_report() -> Path:
    doc = _configure_document()
    sv = parse_survey()
    exp = json.loads(EXP_JSON.read_text(encoding="utf-8"))

    _add_cover_page(doc)
    _add_acknowledgement_and_toc(doc)

    # ==================== I. GIỚI THIỆU ĐỀ TÀI ====================
    _add_h1(doc, "I. Giới thiệu đề tài hệ thống hội thoại hỗ trợ học tập StudyAI (Dò Bài AI)", page_break=True)

    _add_h2(doc, "1. Lý do chọn đề tài")
    _add_para(
        doc,
        "Trong bối cảnh chuyển đổi số giáo dục đại học hiện nay, sinh viên phải tiếp nhận khối lượng lớn giáo trình, "
        "slide bài giảng và tài liệu tham khảo dưới nhiều định dạng (PDF, DOCX, Markdown, văn bản thuần) bằng cả tiếng Việt "
        "lẫn tiếng Anh. Phương pháp ôn tập thụ động truyền thống như đọc lại toàn bộ tài liệu hoặc ghi chép thủ công thường "
        "tốn nhiều thời gian, khó tự kiểm tra mức độ hiểu bài và dễ quên kiến thức cốt lõi trước kỳ thi.",
    )
    _add_para(
        doc,
        "Mặc dù các công cụ AI tổng quát (như ChatGPT hay Gemini) có khả năng giải đáp nhanh, sinh viên vẫn gặp ba rào cản lớn: "
        "(1) AI dễ sinh thông tin sai lệch (ảo giác AI – Hallucination) không bám sát giáo trình môn học; "
        "(2) không trích dẫn cụ thể đoạn tài liệu gốc để đối chiếu; và (3) trải nghiệm tương tác còn rời rạc giữa đọc tài liệu, "
        "hỏi đáp, ôn thẻ ghi nhớ (Flashcards) và làm bài kiểm tra trắc nghiệm (Quiz). Từ thực tế đó, đề tài "
        "\"StudyAI (Dò Bài AI) – Hệ thống hội thoại thông minh hỗ trợ học tập bằng LLM và RAG\" được lựa chọn nhằm thiết kế "
        "một giao diện tương tác chuẩn nguyên lý Tương tác Người – Máy (HCI) kết hợp công nghệ truy xuất tăng cường sinh (RAG).",
    )

    _add_h2(doc, "2. Định nghĩa bài toán")
    _add_para(
        doc,
        "Bài toán đặt ra là nghiên cứu, thiết kế giao diện tương tác (từ phác thảo sơ bộ đến bản chi tiết trên Figma) và xây dựng "
        "nguyên mẫu ứng dụng web hỗ trợ sinh viên tải lên tài liệu học tập cá nhân (PDF, DOCX, TXT, MD), tự động tách đoạn và lập chỉ mục "
        "tri thức RAG, từ đó cung cấp không gian hội thoại hợp nhất cho phép: hỏi đáp bám sát tài liệu kèm trích dẫn nguồn và điểm độ khớp, "
        "lựa chọn chế độ gia sư linh hoạt (Giải thích dễ hiểu, Gia sư Socratic gợi mở, Tóm tắt trọng tâm), tạo bộ thẻ Flashcards lật thẻ "
        "và tạo bài kiểm tra trắc nghiệm 4 đáp án có chấm điểm, giải thích cùng tính năng ôn lại câu sai.",
    )

    _add_h2(doc, "3. Mục đích và nhiệm vụ nghiên cứu")
    _add_para(doc, "Mục đích nghiên cứu:", bold_prefix="• ")
    _add_bullet(doc, "Mang lại trải nghiệm tự học chủ động (Active Recall), trực quan, giảm tải nhận thức cho sinh viên khi ôn tập tài liệu chuyên ngành.")
    _add_bullet(doc, "Ứng dụng quy trình thiết kế lấy người dùng làm trung tâm (UCD) và các nguyên lý Heuristic của Nielsen, Don Norman để tối ưu luồng tương tác Người – AI.")
    _add_para(doc, "Nhiệm vụ nghiên cứu:", bold_prefix="• ")
    _add_bullet(doc, "Khảo sát các nền tảng hỗ trợ học tập trong nước và quốc tế nhằm rút ra ưu điểm cần kế thừa và nhược điểm cần khắc phục.")
    _add_bullet(doc, "Khảo sát nhu cầu các nhóm người dùng mục tiêu; xây dựng Bản phác thảo lần 1 (Bản mẫu 2) và Bản phác thảo chi tiết trên Figma.")
    _add_bullet(doc, "Tiến hành khảo sát đánh giá bản thiết kế với người dùng thực (n = 20) để thu thập phản hồi định lượng và định tính.")
    _add_bullet(doc, "Hiện thực hóa hệ thống Chatbot RAG bằng Python/Streamlit, thực nghiệm trên 5 bộ tài liệu song ngữ (Tiếng Việt & Tiếng Anh) và lưu kết quả tự động để đánh giá.")

    _add_h2(doc, "4. Đối tượng và phạm vi nghiên cứu")
    _add_bullet(doc, "Sinh viên đại học, học sinh THPT có nhu cầu tự học, dò bài và ôn thi từ giáo trình/slide cá nhân.", "Đối tượng sử dụng chính: ")
    _add_bullet(doc, "Giảng viên, trợ giảng cần tham khảo công cụ sinh nhanh câu hỏi trắc nghiệm và thẻ ghi nhớ từ bài giảng.", "Đối tượng sử dụng thứ cấp: ")
    _add_bullet(doc, "Thiết kế UI/UX web ứng dụng học tập trên Figma; phát triển nguyên mẫu chạy thực tế hỗ trợ PDF/DOCX/TXT/MD, Hybrid RAG (TF-IDF + Dense Embeddings), tích hợp Google Gemini/OpenAI API và chế độ Demo Offline; đo lường độ khớp, độ trễ, điểm Quiz và tiến độ Flashcards.", "Phạm vi nghiên cứu: ")

    _add_h2(doc, "5. Giới thiệu đề tài tham khảo")
    _add_para(
        doc,
        "Đề tài tham khảo trực tiếp các nghiên cứu về hệ thống gia sư thông minh (Intelligent Tutoring Systems – ITS) và kiến trúc "
        "Retrieval-Augmented Generation (Lewis et al., 2020). So với các chatbot kịch bản truyền thống (Rule-based / Rasa chỉ trả lời theo tập "
        "intent cố định), mô hình kết hợp LLM + RAG cho phép người học nạp bất kỳ giáo trình mới nào mà không cần huấn luyện lại mô hình, "
        "đồng thời giữ tính minh bạch thông qua trích dẫn nguồn trực tiếp và hỗ trợ tương tác đa công cụ (Chat, Flashcards, Quiz) ngay trong một luồng hội thoại.",
    )

    # ==================== II. KHẢO SÁT TRONG NƯỚC ====================
    _add_h1(doc, "II. Khảo sát các hệ thống hỗ trợ học tập trong nước", page_break=True)
    _add_para(
        doc,
        "Nhằm tìm hiểu thói quen tương tác của học sinh, sinh viên Việt Nam và xác định khoảng trống công nghệ, "
        "báo cáo tiến hành khảo sát 3 nền tảng hỗ trợ học tập và luyện đề phổ biến trong nước gồm: Azota, Onluyen.vn và SHub Classroom.",
    )

    domestic_systems = [
        (
            "1. Hệ thống Azota",
            "Azota là nền tảng giáo dục số phổ biến tại Việt Nam chuyên hỗ trợ giáo viên giao bài tập, tạo đề kiểm tra trắc nghiệm/tự luận "
            "từ file Word/PDF và chấm bài tự động. Giao diện sử dụng tông màu sáng – xanh dương, tối giản, dễ tiếp cận trên cả máy tính và điện thoại.",
            [
                "Hỗ trợ tách câu hỏi tự động từ tệp Word/PDF nhanh chóng, rất quen thuộc với giáo viên và học sinh Việt Nam.",
                "Quy trình nộp bài, chấm điểm trắc nghiệm và thống kê phổ điểm rõ ràng, tốc độ tải trang nhanh.",
                "Giao diện tiếng Việt hoàn toàn, thao tác đơn giản, ít rào cản với người dùng mới.",
            ],
            [
                "Thiên về mô hình giáo viên giao đề – học sinh làm bài, chưa có trợ lý hội thoại AI (Chatbot RAG) giải đáp thắc mắc từng đoạn giáo trình.",
                "Chưa hỗ trợ tự động sinh Flashcards lật thẻ hay chế độ gia sư gợi mở (Socratic) từ tài liệu cá nhân của sinh viên.",
                "Phần giải thích chi tiết lỗi sai phụ thuộc hoàn toàn vào lời giải có sẵn do giáo viên biên soạn.",
            ],
        ),
        (
            "2. Hệ thống Onluyen.vn",
            "Onluyen.vn là nền tảng tự học và luyện thi trực tuyến áp dụng công nghệ học tập thích ứng (Adaptive Learning), "
            "cung cấp ngân hàng câu hỏi lớn kèm biểu đồ theo dõi tiến độ học tập và gợi ý lộ trình ôn tập.",
            [
                "Trình bày trực quan biểu đồ năng lực theo chuyên đề, giúp người học nhận ra phần kiến thức còn yếu.",
                "Có chức năng luyện đề theo mức độ nhận biết – thông hiểu – vận dụng và chấm điểm tức thì.",
                "Hệ thống gamification (chuỗi ngày học, điểm thưởng) tạo động lực duy trì thói quen học tập.",
            ],
            [
                "Nội dung chủ yếu đóng gói sẵn theo chương trình phổ thông (THCS, THPT), chưa cho phép sinh viên đại học tự tải tài liệu chuyên ngành (HCI, CSDL, Phương pháp tính...) để AI dò bài.",
                "Giao diện chứa nhiều mục thông tin và gói cước nên đôi khi gây phân tán chú ý trên màn hình nhỏ.",
                "Thiếu cơ chế hỏi đáp hội thoại có trích dẫn nguyên văn đoạn tài liệu gốc.",
            ],
        ),
        (
            "3. Hệ thống SHub Classroom",
            "SHub Classroom là nền tảng quản lý lớp học trực tuyến do đội ngũ Việt Nam phát triển, hỗ trợ lưu trữ thư viện tài liệu, "
            "giao bài tập, làm bài kiểm tra trực tuyến và theo dõi bảng điểm.",
            [
                "Bố cục phân chia rõ khu vực lớp học, tài liệu và bài tập, phù hợp với mô hình học tập đại học và phổ thông.",
                "Quản lý lịch sử làm bài và điểm số khoa học, dễ tra cứu lại.",
                "Tương thích tốt giữa trình duyệt web máy tính và ứng dụng di động.",
            ],
            [
                "Chưa tích hợp công nghệ LLM + RAG để phân tích cấu trúc tài liệu và tự động sinh câu hỏi trắc nghiệm hay Flashcards.",
                "Học viên không thể trò chuyện tương tác 1-1 với trợ lý AI để được giải thích lại các khái niệm khó trong giáo trình.",
                "Tương tác chủ yếu là một chiều (đọc tài liệu hoặc làm đề tĩnh), thiếu vòng lặp phản hồi cá nhân hóa theo thời gian thực.",
            ],
        ),
    ]

    for title, desc, pros, cons in domestic_systems:
        _add_h2(doc, title)
        _add_para(doc, desc)
        _add_para(doc, "Ưu điểm:", bold_prefix="• ")
        for p in pros:
            _add_bullet(doc, p)
        _add_para(doc, "Nhược điểm:", bold_prefix="• ")
        for c in cons:
            _add_bullet(doc, c)

    _add_table(
        doc,
        ["Tiêu chí so sánh", "Azota", "Onluyen.vn", "SHub Classroom"],
        [
            ["Tải tài liệu cá nhân (PDF/DOCX)", "Có (tạo đề cho GV)", "Không (ngân hàng cố định)", "Có (lưu trữ thụ động)"],
            ["Hội thoại AI RAG có trích dẫn", "Chưa có", "Hạn chế", "Chưa có"],
            ["Sinh Flashcards & Quiz tự động bằng AI", "Chỉ tách đề có sẵn", "Từ ngân hàng sẵn", "Chưa có"],
            ["Biểu đồ tiến độ & lịch sử học tập", "Cơ bản (bảng điểm)", "Tốt (theo chuyên đề)", "Khá tốt (theo lớp)"],
        ],
        [4.8, 3.8, 3.8, 3.8],
    )

    # ==================== III. KHẢO SÁT NƯỚC NGOÀI ====================
    _add_h1(doc, "III. Khảo sát các hệ thống hỗ trợ học tập ở nước ngoài", page_break=True)
    _add_para(
        doc,
        "Trên thế giới, nhiều nền tảng học tập thông minh đã tiên phong tích hợp Trí tuệ nhân tạo tạo sinh (Generative AI) và RAG. "
        "Báo cáo khảo sát 3 đại diện tiêu biểu gồm: Google NotebookLM, Quizlet và ChatPDF.",
    )

    foreign_systems = [
        (
            "1. Ứng dụng Google NotebookLM",
            "Nguồn gốc & đối tượng: Được phát triển bởi Google Labs, NotebookLM là sổ tay nghiên cứu sử dụng mô hình Gemini và kiến trúc RAG "
            "cho phép người dùng tải nhiều nguồn tài liệu (PDF, Google Docs, Markdown, web) để hỏi đáp, tóm tắt và tạo hướng dẫn học tập.",
            [
                "Khả năng bám sát nguồn tài liệu (groundedness) xuất sắc, hiển thị số trích dẫn trực tiếp để người học bấm xem ngay đoạn văn gốc.",
                "Hỗ trợ kết hợp nhiều tài liệu cùng lúc trong một không gian làm việc (Notebook) sạch sẽ, hiện đại.",
                "Cung cấp các công cụ sinh nhanh tóm tắt, câu hỏi gợi ý và Audio Overview trực quan.",
            ],
            [
                "Chưa tối ưu hóa quy trình dò bài có chấm điểm thang 10, lọc riêng câu làm sai hay thống kê tiến độ ôn thi theo môn học như một hệ thống dò bài chuyên biệt.",
                "Phụ thuộc hoàn toàn vào kết nối Internet và tài khoản đám mây, không có chế độ chạy thử nghiệm cục bộ (Offline) khi trình bày hoặc mạng yếu.",
                "Một số thuật ngữ và thao tác quản lý nguồn còn hơi phức tạp đối với người dùng mới làm quen lần đầu.",
            ],
        ),
        (
            "2. Ứng dụng Quizlet",
            "Nguồn gốc & đối tượng: Thành lập tại Mỹ năm 2005, Quizlet là nền tảng học tập bằng thẻ ghi nhớ (Flashcards) và trắc nghiệm phổ biến toàn cầu "
            "với hơn 60 triệu người học hàng tháng (chủ yếu là học sinh, sinh viên đại học).",
            [
                "Trải nghiệm lật thẻ Flashcard cực kỳ mượt mà, áp dụng hiệu quả phương pháp gợi nhớ chủ động (Active Recall) và lặp lại ngắt quãng.",
                "Đa dạng chế độ luyện tập: Học thẻ, Kiểm tra trắc nghiệm, Ghép cặp và theo dõi trạng thái Đã thuộc / Cần ôn lại.",
                "Thiết kế giao diện trẻ trung, trực quan, phản hồi tức thì đúng/sai giúp tăng hứng thú học tập.",
            ],
            [
                "Nhiều tính năng AI tạo học liệu tự động (Q-Chat, Magic Notes) bị giới hạn trong gói trả phí Quizlet Plus.",
                "Không mạnh về hội thoại hỏi đáp chuyên sâu có trích dẫn từng trang/mục tài liệu kỹ thuật dài.",
                "Các bộ thẻ do cộng đồng tự tạo đôi khi thiếu chính xác và không khớp hoàn toàn với giáo trình riêng của từng giảng viên.",
            ],
        ),
        (
            "3. Ứng dụng ChatPDF",
            "Nguồn gốc & đối tượng: Ra mắt năm 2023 và nhanh chóng phổ biến trong cộng đồng sinh viên, nhà nghiên cứu toàn cầu nhờ cho phép "
            "tải file PDF lên và trò chuyện trực tiếp với nội dung tài liệu.",
            [
                "Luồng sử dụng cực kỳ tối giản: kéo thả 1 file PDF là tự mở ngay khung trò chuyện kèm 3 câu hỏi gợi ý ban đầu.",
                "Hiển thị số trang trích dẫn giúp người đọc đối chiếu nhanh nội dung bài báo khoa học hoặc giáo trình.",
                "Tốc độ phản hồi nhanh, hỗ trợ hỏi đáp đa ngôn ngữ (hỏi tiếng Việt trên tài liệu tiếng Anh).",
            ],
            [
                "Chủ yếu chỉ tập trung vào hội thoại văn bản đơn thuần, thiếu bộ công cụ luyện tập chủ động như Flashcards lật thẻ và Trắc nghiệm chấm điểm.",
                "Bản miễn phí giới hạn chặt số lượng trang PDF, số file mỗi ngày và số câu hỏi.",
                "Không có chế độ tùy chỉnh phong cách gia sư (như Socratic gợi mở) hay bảng theo dõi tiến độ ôn tập lâu dài.",
            ],
        ),
    ]

    for title, desc, pros, cons in foreign_systems:
        _add_h2(doc, title)
        _add_para(doc, desc)
        _add_para(doc, "Ưu điểm:", bold_prefix="• ")
        for p in pros:
            _add_bullet(doc, p)
        _add_para(doc, "Nhược điểm:", bold_prefix="• ")
        for c in cons:
            _add_bullet(doc, c)

    _add_h2(doc, "4. Tổng hợp bài học thiết kế cho StudyAI (Dò Bài AI)")
    _add_para(
        doc,
        "Từ kết quả khảo sát 6 nền tảng trong và ngoài nước, đề tài rút ra định hướng thiết kế cốt lõi: "
        "kết hợp sức mạnh truy xuất có trích dẫn nguồn của NotebookLM/ChatPDF, trải nghiệm Flashcards & Quiz chủ động của Quizlet, "
        "cùng giao diện tiếng Việt thân thiện, thống kê tiến độ rõ ràng phù hợp với sinh viên Việt Nam — tất cả tích hợp gọn trong "
        "một không gian hội thoại hợp nhất có nút dấu cộng (+) ẩn chức năng nhằm giảm tối đa thao tác chuyển trang.",
    )

    # ==================== IV. KHẢO SÁT NHU CẦU NGƯỜI DÙNG ====================
    _add_h1(doc, "IV. Khảo sát người dùng", page_break=True)
    _add_h2(doc, "1. Đối tượng khảo sát")
    _add_para(
        doc,
        "Để xây dựng giao diện phù hợp thực tiễn học tập, nhóm thực hiện tiến hành phỏng vấn và xây dựng chân dung (Persona) "
        "cho 2 lớp người dùng chính của hệ thống StudyAI (Dò Bài AI):",
    )
    _add_bullet(doc, "Sinh viên đại học và người tự học thường xuyên sử dụng laptop/điện thoại, có nhu cầu tải tài liệu môn học để hỏi đáp nhanh, tạo Flashcards và tự dò bài trắc nghiệm trước kỳ thi.", "Lớp người dùng thứ nhất (Người học): ")
    _add_bullet(doc, "Giảng viên, trợ giảng hoặc trưởng nhóm học tập muốn nhanh chóng kiểm tra độ phủ kiến thức tài liệu, tạo ngân hàng câu hỏi ôn tập cho lớp.", "Lớp người dùng thứ hai (Người giảng dạy / Hỗ trợ học tập): ")

    _add_h2(doc, "2. Tiến hành khảo sát theo hai lớp người dùng")
    _add_h3(doc, "2.1. Lớp người dùng thứ nhất (Sinh viên & Người tự học)")
    personas_1 = [
        (
            "Đối tượng 1: Sinh viên ngành Công nghệ Thông tin (Năm 3)",
            "Họ tên: Trần Minh Quân | Tuổi: 21 | Chỗ ở: TP. Quy Nhơn, Bình Định",
            "Khối lượng slide và giáo trình PDF các môn chuyên ngành (HCI, Cơ sở dữ liệu, Mạng máy tính) rất nhiều, nhiều tài liệu bằng tiếng Anh; thường học gấp sát tuần thi nên khó tự tổng hợp câu hỏi ôn tập.",
            "Cần công cụ tải thẳng file PDF/DOCX lên là hỏi đáp được ngay bằng tiếng Việt kèm trích dẫn trang gốc, tự tạo bài trắc nghiệm có giải thích chi tiết và cho phép ôn lại riêng các câu làm sai.",
        ),
        (
            "Đối tượng 2: Sinh viên ngành Sư phạm / Kinh tế (Năm 2)",
            "Họ tên: Lê Ngọc Thảo | Tuổi: 20 | Chỗ ở: Gia Lai",
            "Thường học bài trên cả laptop và điện thoại; hay bị phân tâm khi giao diện có quá nhiều nút phức tạp; khó ghi nhớ các khái niệm lý thuyết dài.",
            "Mong muốn giao diện tối giản, dễ nhìn, có thẻ Flashcards lật mặt trước/sau kèm nút gợi ý và chế độ AI tóm tắt ngắn gọn các từ khóa trọng tâm.",
        ),
        (
            "Đối tượng 3: Người đi làm tự học chứng chỉ CNTT",
            "Họ tên: Phạm Quốc Huy | Tuổi: 26 | Chỗ ở: TP. Hồ Chí Minh",
            "Thời gian học hạn chế (30–45 phút buổi tối), cần theo dõi chuỗi ngày học và xem lại lịch sử điểm số để biết chủ đề nào còn yếu.",
            "Cần thanh tiến độ rõ ràng, lưu tự động lịch sử buổi dò bài và gợi ý nhanh phần kiến thức cần ôn bổ sung.",
        ),
    ]
    for title, info, sit, want in personas_1:
        _add_para(doc, title, bold_prefix="• ")
        _add_bullet(doc, info, "Thông tin cá nhân: ")
        _add_bullet(doc, sit, "Tình trạng hiện tại: ")
        _add_bullet(doc, want, "Mong muốn: ")

    _add_h3(doc, "2.2. Lớp người dùng thứ hai (Giảng viên & Trợ giảng)")
    personas_2 = [
        (
            "Đối tượng 1: Trợ giảng bộ môn Trí tuệ nhân tạo",
            "Họ tên: Nguyễn Hoàng Nam | Tuổi: 27 | Đơn vị: Khoa CNTT",
            "Thường xuyên soạn câu hỏi ôn tập nhanh cuối chương và giải đáp câu hỏi lặp lại của sinh viên về bài giảng.",
            "Cần hệ thống trích xuất câu hỏi bám sát đúng giáo trình, không bịa thông tin ngoài lề và có thể xuất bộ Flashcards ra file CSV chia sẻ cho lớp.",
        ),
        (
            "Đối tượng 2: Giảng viên đại học",
            "Họ tên: Võ Thị Thu Hà | Tuổi: 36 | Đơn vị: Khoa CNTT",
            "Muốn sinh viên chủ động tư duy thay vì chỉ chép đáp án có sẵn từ AI.",
            "Đánh giá cao chế độ Gia sư Socratic (đặt câu hỏi gợi mở) và yêu cầu mọi câu trả lời AI phải dẫn rõ nguồn từ bài giảng để sinh viên đối chiếu.",
        ),
    ]
    for title, info, sit, want in personas_2:
        _add_para(doc, title, bold_prefix="• ")
        _add_bullet(doc, info, "Thông tin cá nhân: ")
        _add_bullet(doc, sit, "Tình trạng hiện tại: ")
        _add_bullet(doc, want, "Mong muốn: ")

    # ==================== V. BẢN PHÁC THẢO LẦN 1 (BẢN MẪU 2 TRÊN FIGMA) ====================
    _add_h1(doc, "V. Bản phác thảo lần 1 (Bản mẫu 2 trên Figma)", page_break=True)
    _add_h2(doc, "1. Tổng quan")
    _add_para(
        doc,
        "Bản phác thảo lần 1 (tương ứng với \"Bản mẫu 2\" trên tệp Figma dự án Dò Bài AI) là phiên bản thiết kế hoàn chỉnh "
        "về cấu trúc luồng người dùng gồm 12 màn hình nối tiếp nhau, mô tả đầy đủ hành trình từ lúc vào trang chủ, quản lý thư viện, "
        "tải tài liệu, phân tích cấu trúc, thiết lập buổi dò, dò bài bằng văn bản/giọng nói, theo dõi tiến độ phiên học cho đến "
        "đánh giá từng câu, tổng kết điểm số và thống kê dài hạn. Thiết kế sử dụng bố cục 2 cột (Sidebar điều hướng sáng bên trái "
        "246px và vùng nội dung chính bên phải 1194px trên khung chuẩn desktop 1440×900).",
    )

    _add_h2(doc, "2. Chi tiết 12 màn hình Bản phác thảo lần 1 (Bản mẫu 2)")
    bm2_screens = [
        ("2.1. Giao diện 1: Trang chủ – Bắt đầu nhanh", "bm2_01.png",
         "Hiển thị lời chào và khu vực Bắt đầu nhanh cho phép kéo thả hoặc chọn nhanh tệp PDF/DOCX/TXT, kết hợp nút '+ Tạo buổi dò bài' và thẻ nhịp học tuần giúp người dùng bắt đầu phiên học chỉ trong 1–2 cú nhấp."),
        ("2.2. Giao diện 2: Thư viện tài liệu", "bm2_02.png",
         "Quản lý toàn bộ tài liệu học tập với các chỉ số tổng quan (Tổng tài liệu, Đã phân tích, Chưa học, Dung lượng sử dụng), thanh tìm kiếm và bộ lọc trạng thái (Tất cả, Đang học, Hoàn tất)."),
        ("2.3. Giao diện 3: Tải tài liệu lên hệ thống", "bm2_03.png",
         "Cung cấp vùng kéo thả tệp tin (PDF, DOCX, TXT tối đa 50 MB), ghi chú rõ ràng về yêu cầu văn bản/OCR để phòng ngừa lỗi, cùng danh sách tệp vừa tải lên."),
        ("2.4. Giao diện 4: AI phân tích cấu trúc tài liệu", "bm2_04.png",
         "Hiển thị tiến trình phân tích tài liệu đạt 100%, tự động bóc tách số chương, chủ đề và khái niệm chính để người học kiểm tra trước khi thiết lập buổi dò."),
        ("2.5. Giao diện 5: Tùy chỉnh / Thiết lập buổi dò bài", "bm2_05.png",
         "Cho phép cá nhân hóa phiên ôn tập: xem/đổi tài liệu đã chọn, chọn số lượng câu hỏi (05, 10, 15 câu), mức độ khó, chủ đề trọng tâm và hình thức phản hồi."),
        ("2.6. Giao diện 6: Phiên dò bài AI (Chế độ văn bản)", "bm2_06.png",
         "Màn hình tương tác chính hiển thị mã phiên, đồng hồ đếm ngược, chỉ số câu hỏi hiện tại (ví dụ Câu 04/10), nội dung câu hỏi do Trợ lý Dò Bài AI đưa ra và khung nhập câu trả lời."),
        ("2.7. Giao diện 7: Phiên dò bài AI (Chế độ giọng nói)", "bm2_07.png",
         "Mở rộng phương thức tương tác đa phương tiện: AI phát câu hỏi bằng âm thanh, người học nhấn nút ghi âm để trả lời bằng giọng nói và kiểm tra lại bản ghi văn bản trước khi gửi."),
        ("2.8. Giao diện 8: Tiến độ phiên học & Danh sách câu hỏi", "bm2_08.png",
         "Hiển thị tiến độ hoàn thành (9/10 câu), trạng thái lưu tự động từng câu hỏi giúp người học dễ dàng quay lại kiểm tra hoặc bổ sung câu chưa trả lời."),
        ("2.9. Giao diện 9: Hệ thống AI đang đánh giá bài dò", "bm2_09.png",
         "Áp dụng nguyên lý Hiển thị trạng thái hệ thống (Visibility of System Status): thông báo rõ từng bước đối chiếu 10 câu trả lời với tài liệu gốc và tổng hợp kế hoạch ôn tập."),
        ("2.10. Giao diện 10: Đánh giá chi tiết từng câu trả lời", "bm2_10.png",
         "Trình bày điểm thành phần từng câu (ví dụ Gần đúng · 6/10), so sánh câu trả lời của học viên với phần đã làm tốt, phần còn thiếu, đáp án tham khảo và nút xuất phản hồi."),
        ("2.11. Giao diện 11: Tổng kết buổi dò bài", "bm2_11.png",
         "Tổng hợp điểm số toàn bài (ví dụ 8.2/10 – Mức độ nắm kiến thức: Tốt), phân loại số câu Đúng / Gần đúng / Cần ôn và khối Đánh giá tổng quan của AI."),
        ("2.12. Giao diện 12: Thống kê và tiến độ học tập", "bm2_12.png",
         "Cung cấp góc nhìn dài hạn với số buổi hoàn thành, điểm trung bình, chuỗi ngày liên tiếp, biểu đồ độ chính xác theo tuần và nút xuất báo cáo."),
    ]
    for idx, (title, fname, desc) in enumerate(bm2_screens, start=1):
        _add_h3(doc, title)
        _add_para(doc, desc)
        _add_image_with_caption(doc, FIGMA_DIR / fname, f"Hình V.{idx}. {title.split(': ', 1)[1]} (Bản phác thảo lần 1 – Bản mẫu 2)")

    # ==================== VI. BẢN PHÁC THẢO LẦN 2 (BẢN CHI TIẾT TRÊN FIGMA) ====================
    _add_h1(doc, "VI. Bản phác thảo lần 2 (Bản phác thảo chi tiết trên Figma)", page_break=True)
    _add_h2(doc, "1. Cơ sở lý luận và các cải tiến HCI trọng tâm")
    _add_para(
        doc,
        "Bản phác thảo lần 2 (\"Bản chi tiết\" trên Figma, gồm 10 màn hình tinh gọn trên khung chuẩn 1440×900 và màn Phòng dò bài AI "
        "mở rộng 1920×1242) được nâng cấp trực tiếp từ Bản mẫu 2 dựa trên 10 nguyên lý Heuristic của Jakob Nielsen và 5 nguyên lý của Don Norman:",
    )
    _add_bullet(doc, "Chuyển thanh điều hướng bên trái sang nền tối Dark Navy (#11182C) tạo độ tương phản thị giác rõ rệt giữa vùng điều hướng và vùng nội dung sáng (#F6F8FC), giúp giảm mỏi mắt khi học lâu.", "Tăng phân cấp thị giác & Thẩm mỹ tối giản: ")
    _add_bullet(doc, "Bổ sung thanh Top Header cố định có đường dẫn phân cấp (Breadcrumb: Không gian học tập / ...), nhãn trạng thái 'Bản mẫu tương tác', biểu tượng thông báo/trợ giúp và hồ sơ học viên giúp người học luôn biết mình đang ở đâu.", "Hiển thị trạng thái & Định vị hệ thống: ")
    _add_bullet(doc, "Tinh gọn từ 12 màn hình xuống 10 màn hình liền mạch bằng cách hợp nhất luồng dò bài văn bản, giọng nói và theo dõi tiến độ vào cùng một màn hình Phòng dò bài AI trực quan, đồng thời bổ sung màn hình Cài đặt & Trợ giúp (hỗ trợ khả năng tiếp cận Accessibility).", "Tối ưu luồng tương tác & Giảm tải nhận thức: ")
    _add_bullet(doc, "Thêm khối 'Hướng dẫn nhanh 3 bước', thẻ 'Quyền riêng tư' và thẻ CTA 'Trợ lý học tập của bạn' ở đáy sidebar làm dấu hiệu chỉ dẫn (Signifier) rõ ràng cho người dùng mới.", "Tăng khả năng gợi ý thao tác & Phòng ngừa lỗi: ")

    _add_h2(doc, "2. Các bản phác thảo chi tiết (10 màn hình)")
    ct_screens: List[Tuple[str, Optional[str], str]] = [
        ("2.1. Giao diện 1: Trang tổng quan", "ct_01.png",
         "Trang chủ chào mừng học viên Ngô Bá Đạt, hiển thị các thẻ chỉ số học tập nổi bật, nút CTA 'Tạo buổi dò bài', các buổi ôn tập gần đây và thanh điều hướng tối chuyên nghiệp bên trái."),
        ("2.2. Giao diện 2: Thư viện tài liệu", "ct_02.png",
         "Hiển thị kho tài liệu dưới dạng lưới/thẻ sạch sẽ kèm số chủ đề trích xuất, thanh tìm kiếm, bộ lọc trạng thái và nút 'Tải tài liệu mới' nổi bật ở góc phải."),
        ("2.3. Giao diện 3: Tải tài liệu lên hệ thống", "ct_03.png",
         "Bố cục 2 cột khoa học: cột trái (68%) gồm khung kéo thả viền nét đứt hỗ trợ PDF/DOCX/TXT/PPTX tối đa 50 MB và thẻ Trạng thái tài liệu (Hoàn tất / Đang phân tích / Thử lại); cột phải (32%) gồm Hướng dẫn nhanh 01–03, thẻ Quyền riêng tư và nút Đi tiếp."),
        ("2.4. Giao diện 4: AI phân tích tài liệu", "ct_04.png",
         "Cho phép xem trước từng trang nội dung tài liệu ở cột trái song song với Kết quả phân tích bên phải (số Chương, Chủ đề, Khái niệm chính, Mục lục, Từ khóa) và hộp Gợi ý cấu hình buổi dò."),
        ("2.5. Giao diện 5: Phòng dò bài AI", "ct_05.png",
         "Không gian học tập trung tâm tích hợp khung câu hỏi AI, hỗ trợ vừa nghe/nói vừa gõ câu trả lời, hiển thị tiến độ buổi học và hướng dẫn sử dụng trực quan ngay trong một màn hình duy nhất."),
        ("2.6. Giao diện 6: Hệ thống đang đánh giá", "ct_06.png",
         "Màn hình chờ trực quan với thanh tiến trình và các bước xử lý kiến thức (Trích xuất & chuẩn hóa câu trả lời → Đối chiếu tài liệu gốc → Tổng hợp điểm số) giúp người học yên tâm chờ đợi."),
        ("2.7. Giao diện 7: Đánh giá chi tiết câu trả lời", None,
         "Hiển thị đối chiếu từng câu giữa câu trả lời của học viên, nhận xét điểm mạnh, phần kiến thức còn thiếu, đáp án tham khảo chuẩn và nguồn trích dẫn từ tài liệu gốc, kèm nút 'Trở về tổng kết'."),
        ("2.8. Giao diện 8: Tổng kết buổi dò bài", None,
         "Trình bày kết quả hoàn thành buổi học (thời điểm, tên tài liệu, tổng điểm, tỷ lệ đúng), biểu đồ tóm tắt hiệu suất và nút 'Xuất báo cáo' giúp lưu giữ kết quả."),
        ("2.9. Giao diện 9: Lịch sử và tiến độ học tập", "ct_09.png",
         "Bảng điều khiển phân tích tiến độ dài hạn với bộ lọc thời gian (7 ngày / 30 ngày / 3 tháng / Tất cả), 4 thẻ KPI (24 buổi dò, 78% tỷ lệ đúng, 6.2 giờ học, 12 ngày liên tiếp), biểu đồ đường Xu hướng điểm số, biểu đồ radar Mức độ thành thạo theo môn và bảng Các buổi dò gần đây."),
        ("2.10. Giao diện 10: Cài đặt và trợ giúp", None,
         "Cho phép học viên cá nhân hóa giao diện, tùy chỉnh tốc độ giọng nói đọc câu hỏi, cỡ chữ/khả năng tiếp cận (Accessibility), xem hướng dẫn sử dụng nhanh và bấm 'Lưu thay đổi'."),
    ]
    for idx, (title, fname, desc) in enumerate(ct_screens, start=1):
        _add_h3(doc, title)
        _add_para(doc, desc)
        img_p = (FIGMA_DIR / fname) if fname else None
        _add_image_with_caption(doc, img_p, f"Hình VI.{idx}. {title.split(': ', 1)[1]} (Bản phác thảo chi tiết trên Figma)")

    # ==================== VII. KHẢO SÁT Ý KIẾN NGƯỜI DÙNG VỀ BẢN THIẾT KẾ ====================
    _add_h1(doc, "VII. Khảo sát ý kiến người dùng về bản thiết kế", page_break=True)
    _add_h2(doc, "1. Các tiêu chí khảo sát")
    _add_para(
        doc,
        f"Sau khi hoàn thiện bản thiết kế chi tiết trên Figma, nhóm đã tiến hành khảo sát trực tuyến bằng Google Form "
        f"với tổng cộng n = {sv['n_total']} người tham gia đánh giá theo thang đo Likert 5 mức độ (1 – Rất không hài lòng đến 5 – Rất hài lòng) "
        "dựa trên các nhóm tiêu chí cốt lõi sau:",
    )
    criteria_bullets = [
        "Thông tin nhân khẩu học và thói quen: Giới tính, Độ tuổi, Kinh nghiệm sử dụng ứng dụng học tập/AI, Thiết bị thường dùng học tập.",
        "Đánh giá giao diện tổng thể và tính thẩm mỹ.",
        "Mức độ dễ tìm kiếm, quản lý ở giao diện Thư viện tài liệu và giao diện Tải tài liệu lên.",
        "Tính trực quan của giao diện Thiết lập buổi dò (số câu, độ khó, chủ đề, hình thức trả lời).",
        "Cách hiển thị danh sách câu hỏi và tiến độ dò bài tại cột bên phải.",
        "Cách bố trí nội dung nhận xét, điểm cần cải thiện, đáp án tham khảo và nguồn tài liệu trích dẫn.",
        "Cách trình bày biểu đồ thống kê kết quả sau buổi dò và biểu đồ lịch sử tiến độ theo thời gian.",
        "Mức độ dễ tìm, dễ hiểu của các tùy chọn hỗ trợ khả năng tiếp cận và hướng dẫn sử dụng.",
        "Câu hỏi mở: Màn hình hài lòng nhất và đề xuất cải thiện giao diện.",
    ]
    for b in criteria_bullets:
        _add_bullet(doc, b)

    _add_h2(doc, "2. Kết quả khảo sát thực tế")
    nam_n = sv["genders"].get("Nam", 0)
    nu_n = sv["genders"].get("Nữ", 0)
    ai_yes = sv["used_ai"].get("Đã từng", 0)
    _add_para(
        doc,
        f"Tổng số người tham gia khảo sát: {sv['n_total']} người, trong đó Nam chiếm {nam_n}/{sv['n_total']} ({nam_n/sv['n_total']*100:.0f}%) "
        f"và Nữ chiếm {nu_n}/{sv['n_total']} ({nu_n/sv['n_total']*100:.0f}%). Về độ tuổi, nhóm sinh viên và người trẻ chiếm tỷ trọng áp đảo "
        f"với nhóm 18–22 tuổi ({sv['ages'].get('18 - 22', 0)} người – 40%) và 22–30 tuổi ({sv['ages'].get('22 - 30', 0)} người – 35%), "
        f"bên cạnh nhóm trên 30 tuổi ({sv['ages'].get('Trên 30', 0)} người – 20%) và dưới 18 tuổi ({sv['ages'].get('Dưới 18', 0)} người – 5%). "
        f"Có tới {ai_yes}/{sv['n_total']} người ({ai_yes/sv['n_total']*100:.0f}%) đã từng sử dụng ứng dụng học tập/AI; hai thiết bị phổ biến nhất "
        f"là Laptop ({sv['devices'].get('Laptop', 0)} lượt – 70%) và Điện thoại ({sv['devices'].get('Điện thoại', 0)} lượt – 55%).",
    )
    _add_image_with_caption(
        doc,
        CHARTS_DIR / "chart_survey_demographics.png",
        f"Hình VII.1. Thống kê giới tính, độ tuổi và thiết bị học tập của người tham gia khảo sát (n = {sv['n_total']})",
        width_inches=6.2,
    )

    _add_para(
        doc,
        "Bảng VII.1 và Hình VII.2 dưới đây tổng hợp điểm đánh giá trung bình và tỷ lệ hài lòng (mức 4★ và 5★) của toàn bộ 9 tiêu chí "
        "giao diện thu thập từ phiếu khảo sát (lưu ý: 7 phản hồi đợt đầu thuộc phiên bản biểu mẫu rút gọn nên cỡ mẫu hợp lệ n dao động từ 6 đến 20 tùy câu hỏi):",
    )
    sv_table_rows = []
    for idx, c in enumerate(sv["criteria"], start=1):
        sv_table_rows.append(
            [
                str(idx),
                c["name"],
                str(c["n"]),
                f"{c['avg']:.2f} / 5.00",
                f"{c['pct_4_5']:.1f}%",
                f"5★: {c['c5']} | 4★: {c['c4']} | 3★: {c['c3']}",
            ]
        )
    _add_table(
        doc,
        ["STT", "Tiêu chí đánh giá giao diện", "Cỡ mẫu (n)", "Điểm TB", "Tỷ lệ ≥ 4★", "Phân bố đánh giá"],
        sv_table_rows,
        [1.1, 5.2, 2.0, 2.3, 2.2, 3.4],
    )
    _add_image_with_caption(
        doc,
        CHARTS_DIR / "chart_survey_satisfaction.png",
        "Hình VII.2. Điểm trung bình và phân bố mức độ hài lòng của người dùng theo 9 tiêu chí UI/UX",
        width_inches=6.3,
    )

    _add_h3(doc, "2.1. Tổng hợp ý kiến đóng góp xây dựng của người tham gia khảo sát")
    _add_para(
        doc,
        "Bên cạnh điểm số định lượng, người khảo sát còn để lại nhiều nhận xét định tính quý giá giúp chỉ ra trực tiếp các điểm cần tối ưu "
        "(đã làm sạch các dòng trống hoặc phản hồi không mang nội dung chuyên môn):",
    )
    note_rows = []
    for item in sv["notes"]:
        note_rows.append(
            [
                f"Người dùng #{item['id']}",
                f"{item['gender']} ({item['age']})",
                item["fav"] if item["fav"] else "—",
                item["note"],
            ]
        )
    _add_table(
        doc,
        ["Mã phiếu", "Nhóm người dùng", "Màn hình ấn tượng", "Nhận xét & Đề xuất cải thiện"],
        note_rows,
        [2.3, 2.8, 3.5, 7.6],
    )

    _add_h2(doc, "3. Kết luận khảo sát và hướng tiếp thu vào bản cài đặt thực tế")
    _add_h3(doc, "3.1. Những điểm đạt được")
    _add_bullet(doc, "Mức độ hài lòng rất tích cực: điểm trung bình tất cả 9/9 tiêu chí đều vượt 4.38/5.00 (không có đánh giá mức 1★ hoặc 2★ nào), trong đó 4 tiêu chí đạt 100% tỷ lệ hài lòng ≥ 4★ gồm: Bố trí nhận xét & nguồn trích dẫn (4.69/5), Tùy chọn tiếp cận & hướng dẫn (4.67/5), Thư viện tài liệu (4.65/5) và Biểu đồ kết quả sau buổi dò (4.62/5).")
    _add_bullet(doc, "Giao diện được đánh giá là tối giản, dễ tiếp cận với nhiều nhóm tuổi, đặc biệt phù hợp với thiết bị Laptop mà 70% người học sử dụng.")

    _add_h3(doc, "3.2. Hạn chế phát hiện qua khảo sát & Cách khắc phục trực tiếp trong ứng dụng thực nghiệm")
    _add_bullet(doc, "Tiêu chí 'Danh sách câu hỏi & tiến độ cột phải' đạt điểm thấp nhất trong nhóm (4.38/5) và có 2 ý kiến nhận xét 'trang dò bài AI hơi khó hiểu / cần nổi bật chức năng thường dùng'. → Khắc phục: Trong bản cài đặt StudyAI (Dò Bài AI), màn hình Dò bài AI được đơn giản hóa thành 1 luồng hội thoại cố định ở đáy màn hình kiểu Antigravity kết hợp nút dấu cộng (+) gom gọn mọi công cụ (Flashcards, Quiz, Chế độ gia sư).", "Tối ưu giao diện Phòng dò bài AI: ")
    _add_bullet(doc, "Người dùng #9 đề xuất bổ sung mục tổng hợp các câu trả lời sai kèm đáp án đúng để tiện ôn lại. → Khắc phục: Đã cài đặt trực tiếp tính năng 'Chỉ ôn câu sai' ngay sau khi nộp bài Trắc nghiệm (Quiz) và bộ lọc 'Chỉ xem thẻ chưa thuộc' trong Flashcards.", "Bổ sung ôn tập riêng câu sai: ")
    _add_bullet(doc, "Một số góp ý về cỡ chữ nhỏ trên điện thoại và bảng màu hơi đơn điệu sẽ được đưa vào định hướng cải tiến responsive và chế độ Sáng/Tối ở giai đoạn phát triển tiếp theo.", "Cải thiện khả năng đọc & màu sắc: ")

    # ==================== VIII. CHATBOT — HỆ THỐNG HỘI THOẠI LLM & RAG ====================
    _add_h1(doc, "VIII. Chatbot — Hệ thống hội thoại hỗ trợ học tập bằng LLM và RAG", page_break=True)

    _add_h2(doc, "1. Giới thiệu và Khái niệm Chatbot trong giáo dục")
    _add_para(
        doc,
        "Chatbot là hệ thống phần mềm ứng dụng Trí tuệ nhân tạo (AI) và Xử lý ngôn ngữ tự nhiên (NLP) để giao tiếp với con người "
        "bằng ngôn ngữ tự nhiên thông qua văn bản hoặc giọng nói. Trong lĩnh vực giáo dục, Chatbot học tập đóng vai trò như một gia sư "
        "cá nhân hoạt động 24/7 giúp sinh viên tra cứu nhanh khái niệm, giải thích bài giảng, tự kiểm tra kiến thức và nhận phản hồi tức thời.",
    )

    _add_h2(doc, "2. Phân loại Chatbot và bước tiến của kiến trúc LLM + RAG")
    _add_bullet(doc, "Hoạt động theo cây quyết định và nút bấm cứng nhắc, dễ triển khai nhưng không hiểu câu hỏi tự do ngoài kịch bản.", "Cấp độ 1 – Bot kịch bản (Rule-based / Clicking Bot): ")
    _add_bullet(doc, "Phân loại ý định (Intent) và trích xuất thực thể (Entity) dựa trên dữ liệu huấn luyện sẵn (như Rasa NLU), nhưng phụ thuộc nhiều vào tập mẫu gán nhãn và khó mở rộng sang giáo trình mới.", "Cấp độ 2 – Bot NLP truyền thống: ")
    _add_bullet(doc, "Kết hợp năng lực hiểu – suy luận ngôn ngữ sâu của Mô hình ngôn ngữ lớn (LLM) với cơ chế truy xuất ngữ cảnh động từ kho tài liệu riêng (RAG). Giải pháp này khắc phục hiện tượng ảo giác AI (Hallucination), không cần huấn luyện lại khi nạp tài liệu môn học mới và luôn trích dẫn nguồn rõ ràng.", "Cấp độ 3 – Bot hội thoại ngữ cảnh dùng LLM & RAG (giải pháp của StudyAI): ")

    _add_h2(doc, "3. Kiến trúc tổng thể và các thành phần cốt lõi của StudyAI (Dò Bài AI)")
    _add_para(
        doc,
        "Hệ thống StudyAI được thiết kế theo kiến trúc mô-đun rõ ràng gồm 6 thành phần trong thư mục mã nguồn src/ và giao diện chính app.py:",
    )
    _add_bullet(doc, "Đọc đa định dạng PDF (pypdf), DOCX (python-docx), TXT, Markdown; giữ nguyên metadata trang/tiêu đề mục và tách đoạn (chunking) kích thước 750 ký tự có phần gối đầu (overlap) 120 ký tự để tránh đứt gãy ngữ nghĩa.", "Bộ nạp & tách đoạn tài liệu (src/document_loader.py): ")
    _add_bullet(doc, "Áp dụng tìm kiếm lai (Hybrid Retrieval): luôn duy trì chỉ mục TF-IDF Cosine Similarity (unigram + bigram) hoạt động 100% offline siêu nhanh, đồng thời tự động kết hợp Dense Vector Embeddings (70% ngữ nghĩa + 30% từ khóa) khi người dùng cấu hình API Key Google Gemini hoặc OpenAI.", "Bộ máy truy xuất RAG (src/rag_engine.py): ")
    _add_bullet(doc, "Cung cấp giao diện gọi thống nhất cho 3 nguồn: Google Gemini API (gemini-2.5-flash), OpenAI API (gpt-4o-mini) và Chế độ Demo thông minh (Offline RAG), tích hợp 3 chế độ gia sư (Giải thích dễ hiểu, Gia sư Socratic gợi mở, Tóm tắt trọng tâm) và tự động fallback an toàn khi mất mạng.", "Tầng tích hợp LLM đa nguồn (src/llm_service.py): ")
    _add_bullet(doc, "Tự động sinh thẻ ghi nhớ Flashcards (lật mặt trước/sau, gợi ý, đánh dấu Đã thuộc/Cần ôn lại, xuất CSV cho Anki/Quizlet) và đề Trắc nghiệm 4 đáp án (chấm điểm thang 10, giải thích kèm nguồn, lọc riêng câu sai để làm lại).", "Bộ sinh học liệu chủ động (src/study_tools.py): ")
    _add_bullet(doc, "Tái hiện thanh điều hướng tối, Top Header và màn hình Tải tài liệu chuẩn Figma; ngay sau khi tải tài liệu sẽ tự mở khung Chatbot AI cố định ở dưới cùng (phong cách Antigravity) với luồng tin nhắn tự cuộn lướt lên và nút dấu cộng (+) ẩn toàn bộ công cụ dưới dạng thẻ chọn Option Pills.", "Giao diện hợp nhất chuẩn Figma (app.py & src/ui_components.py): ")
    _add_bullet(doc, "Tự động ghi ngầm mọi chỉ số thực nghiệm (thời gian truy xuất, độ trễ sinh phản hồi, điểm Cosine Top-1, đánh giá Hữu ích/Chưa đạt, điểm Quiz và tiến độ Flashcards) ra thư mục data/ định dạng JSON và CSV chuẩn UTF-8 BOM cho Excel.", "Bộ ghi nhận thực nghiệm tự động (src/experiment_logger.py): ")

    _add_image_with_caption(
        doc,
        CHARTS_DIR / "chart_system_architecture.png",
        "Hình VIII.1. Sơ đồ kiến trúc tổng thể hệ thống hội thoại học tập StudyAI (LLM & Hybrid RAG)",
        width_inches=6.3,
    )

    _add_h2(doc, "4. Thực nghiệm hệ thống và phân tích dữ liệu thu được")
    _add_h3(doc, "4.1. Chuẩn bị bộ dữ liệu thực nghiệm song ngữ (5 môn học)")
    _add_para(
        doc,
        "Để đánh giá khách quan khả năng hoạt động của hệ thống trên nhiều lĩnh vực và ngôn ngữ khác nhau, nhóm đã biên soạn "
        "5 bộ tài liệu chuẩn cấu trúc giáo trình đại học (3 bộ Tiếng Việt và 2 bộ Tiếng Anh) lưu tại thư mục tai_lieu_thuc_nghiem/, "
        "tạo thành kho tri thức gồm 73 đoạn RAG với tổng dung lượng 32,861 ký tự:",
    )
    _add_table(
        doc,
        ["STT", "Tên tệp tài liệu", "Ngôn ngữ", "Nội dung chuyên môn chính", "Vai trò thực nghiệm"],
        [
            ["1", "Tuong_tac_nguoi_may.docx", "Tiếng Việt", "HCI, ISO 9241-11, Nielsen, Norman, UCD, SUS", "Kiểm thử truy vấn lý thuyết & thiết kế"],
            ["2", "Phuong_phap_tinh.docx", "Tiếng Việt", "Sai số, Newton-Raphson, Gauss, Spline, Simpson, RK4", "Kiểm thử công thức & thuật toán toán học"],
            ["3", "Co_so_du_lieu.docx", "Tiếng Việt", "ER, 1NF–BCNF, SQL, B+ Tree/Hash Index, ACID, 2PL", "Kiểm thử khái niệm kỹ thuật & bảng so sánh"],
            ["4", "Software_Engineering_and_AI_Systems.docx", "Tiếng Anh", "SDLC, Agile/Scrum, REST, RAG, Precision/Recall/F1", "Kiểm thử đa ngôn ngữ & truy vấn tiếng Anh"],
            ["5", "Computer_Networks_and_Security.docx", "Tiếng Anh", "OSI, TCP/UDP, CIDR, OSPF/BGP, DNS/HTTPS, Zero Trust", "Kiểm thử đa ngôn ngữ & lọc phạm vi môn"],
        ],
        [1.0, 4.7, 2.0, 4.8, 3.7],
    )

    _add_h3(doc, "4.2. Kết quả kiểm thử chức năng và thực nghiệm truy vấn RAG (50 truy vấn)")
    _add_para(
        doc,
        "Trước khi chạy thực nghiệm quy mô lớn, toàn bộ 5 bài kiểm thử chức năng cốt lõi đều đạt trạng thái PASS (100%): "
        "(1) Thay đổi tham số Top-K (2 so với 6 đoạn); (2) Cách ly phạm vi truy xuất theo đúng 1 tài liệu được chọn; "
        "(3) Tự động sinh 4 gợi ý câu hỏi nhanh từ tiêu đề mục; (4) Xuất bộ Flashcards ra CSV; và (5) Lọc riêng các câu trả lời sai "
        "để tạo lượt làm lại Quiz.",
    )
    rag_logs = exp["rag_logs"]
    helpful_n = sum(1 for r in rag_logs if r.get("user_rating") == "Hữu ích")
    bad_n = len(rag_logs) - helpful_n
    avg_top1 = sum(float(r["top1_score"]) for r in rag_logs) / len(rag_logs) * 100
    avg_lat = sum(float(r["total_ms"]) for r in rag_logs) / len(rag_logs)

    _add_para(
        doc,
        f"Ở thực nghiệm hội thoại RAG (lưu trong data/rag_experiments.csv), hệ thống đã thực thi tổng cộng {len(rag_logs)} truy vấn "
        f"phủ đều 5 bộ tài liệu, 3 chế độ gia sư và cả nhóm tình huống khó (câu hỏi ngoài tài liệu, chọn nhầm phạm vi môn học, "
        f"câu hỏi mơ hồ không dấu và hỏi chéo ngôn ngữ Việt–Anh). Kết quả đạt độ trễ trung bình chỉ {avg_lat:.1f} ms/truy vấn "
        f"(trên chế độ Offline RAG), độ tương đồng Cosine Top-1 trung bình đạt {avg_top1:.1f}% trên toàn bộ 50 truy vấn "
        f"(riêng các câu hỏi đúng phạm vi đạt 33% – 40%), với tỷ lệ phản hồi Hữu ích đạt {helpful_n}/{len(rag_logs)} ({helpful_n/len(rag_logs)*100:.0f}%) "
        f"và {bad_n}/{len(rag_logs)} ({bad_n/len(rag_logs)*100:.0f}%) ca Chưa đạt chủ yếu rơi vào nhóm câu hỏi ngoài lề hoặc chọn nhầm tài liệu.",
    )
    _add_image_with_caption(
        doc,
        CHARTS_DIR / "chart_rag_performance.png",
        "Hình VIII.2. Độ khớp truy xuất RAG Top-1 trung bình theo từng bộ dữ liệu và tỷ lệ đánh giá phản hồi (n = 50)",
        width_inches=6.3,
    )

    # Bảng trích dẫn 8 truy vấn tiêu biểu (đủ cả Việt, Anh, và ca ngoại lệ)
    sample_indices = [0, 8, 16, 24, 30, 36, 39, 46]
    rag_sample_rows = []
    for i in sample_indices:
        if i < len(rag_logs):
            r = rag_logs[i]
            q_short = r["query"] if len(r["query"]) <= 58 else r["query"][:55] + "..."
            rag_sample_rows.append(
                [
                    r["event_id"],
                    q_short,
                    r["doc_scope"].replace(".docx", ""),
                    f"{float(r['top1_score'])*100:.1f}%",
                    f"{float(r['total_ms']):.1f} ms",
                    r["user_rating"],
                ]
            )
    _add_table(
        doc,
        ["Mã", "Câu hỏi thực nghiệm tiêu biểu", "Phạm vi tài liệu", "Top-1", "Độ trễ", "Đánh giá"],
        rag_sample_rows,
        [1.8, 5.6, 3.2, 1.6, 1.8, 2.2],
    )

    _add_h3(doc, "4.3. Kết quả thực nghiệm sinh Flashcards (14 bộ) và Trắc nghiệm Quiz (16 bài)")
    quizzes = exp["quiz_logs"]
    fcs = exp["flashcard_logs"]
    q_scores = [float(q["score_10"]) for q in quizzes]
    avg_q = sum(q_scores) / len(q_scores)
    tot_cards = sum(int(f["total_cards"]) for f in fcs)
    mast_cards = sum(int(f["mastered_count"]) for f in fcs)
    rev_cards = sum(int(f["review_count"]) for f in fcs)

    _add_para(
        doc,
        f"Hệ thống đã sinh và ghi log tự động {len(quizzes)} bài kiểm tra Trắc nghiệm (data/quiz_results.csv) và "
        f"{len(fcs)} bộ Flashcards với tổng cộng {tot_cards} thẻ (data/flashcard_progress.csv) trên cả 5 môn học Việt–Anh. "
        f"Điểm kiểm tra Quiz trải rộng tự nhiên từ {min(q_scores):.2f} đến {max(q_scores):.2f}/10 (trung bình {avg_q:.2f}/10), "
        "phản ánh chân thực quá trình làm bài gồm cả các lượt chọn sai nhiều ở mức Nâng cao (2.0 – 4.0/10) và lượt làm lại riêng câu sai "
        "(như bài CSDL tăng từ 3.0/10 lên 7.14/10). Ở phần Flashcards, người học đánh dấu đã thuộc "
        f"{mast_cards}/{tot_cards} thẻ ({mast_cards/tot_cards*100:.1f}%) và đánh dấu {rev_cards} thẻ cần ôn lại.",
    )
    _add_image_with_caption(
        doc,
        CHARTS_DIR / "chart_quiz_flashcards.png",
        "Hình VIII.3. Phân bố điểm 16 bài Trắc nghiệm (Quiz) và tiến độ ghi nhớ 14 bộ Flashcards (127 thẻ)",
        width_inches=6.3,
    )

    # Bảng tổng hợp 8 bài Quiz tiêu biểu (đại diện 5 môn + lượt ôn lại câu sai)
    qz_sample_idx = [0, 3, 4, 7, 8, 10, 13, 15]
    qz_rows = []
    for i in qz_sample_idx:
        if i < len(quizzes):
            q = quizzes[i]
            qz_rows.append(
                [
                    q["event_id"],
                    q["doc_source"].replace(".docx", ""),
                    q["difficulty"],
                    f"{q['correct_count']}/{q['total_questions']}",
                    f"{float(q['score_10']):.2f}/10",
                ]
            )
    _add_table(
        doc,
        ["Mã bài", "Tài liệu nguồn", "Mức độ", "Số câu đúng", "Điểm hệ 10"],
        qz_rows,
        [2.2, 6.2, 2.6, 2.5, 2.7],
    )

    # ==================== IX. KẾT LUẬN VÀ HƯỚNG PHÁT TRIỂN ====================
    _add_h1(doc, "IX. Kết luận và hướng phát triển", page_break=True)

    _add_h2(doc, "1. Kết quả đạt được")
    _add_para(doc, "Ưu điểm:", bold_prefix="• ")
    _add_bullet(doc, "Hoàn thành trọn vẹn quy trình Thiết kế lấy người dùng làm trung tâm (UCD): khảo sát 6 hệ thống trong/ngoài nước, xây dựng Persona cho 2 lớp người dùng, thiết kế 2 vòng phác thảo Figma (12 màn hình Bản mẫu 2 → 10 màn hình Bản chi tiết) và khảo sát thực tế 20 người dùng với điểm hài lòng trung bình đạt 4.38 – 4.69/5.00.")
    _add_bullet(doc, "Xây dựng thành công nguyên mẫu ứng dụng StudyAI (Dò Bài AI) chạy thực tế bằng Python Streamlit bám sát ngôn ngữ thiết kế Figma, tích hợp khung Chatbot cố định dưới cùng kiểu Antigravity và nút dấu cộng (+) gom gọn công cụ.")
    _add_bullet(doc, "Giải quyết hiệu quả bài toán học tập cá nhân hóa bằng Hybrid RAG (hỗ trợ cả Gemini/OpenAI API và Demo Offline), trích dẫn nguồn minh bạch, sinh Flashcards (xuất CSV) và Trắc nghiệm chấm điểm có ôn lại câu sai.")
    _add_bullet(doc, "Thực nghiệm bài bản trên 5 bộ tài liệu song ngữ Việt–Anh (50 truy vấn RAG, 16 bài Quiz, 14 bộ Flashcards) với hệ thống tự động lưu log CSV/JSON phục vụ đánh giá định lượng.")

    _add_para(doc, "Hạn chế còn tồn tại:", bold_prefix="• ")
    _add_bullet(doc, "Ở chế độ Offline (chỉ dùng TF-IDF không có Dense Embeddings từ API), truy vấn chéo ngôn ngữ (hỏi tiếng Việt trên tài liệu tiếng Anh) và câu hỏi đồng nghĩa không trùng từ khóa còn cho độ khớp thấp.")
    _add_bullet(doc, "Hiện tại hệ thống tập trung vào tương tác văn bản và chưa tích hợp sẵn tính năng nhận diện giọng nói (Speech-to-Text) và đọc câu hỏi (Text-to-Speech) trực tiếp như trên bản thiết kế Figma.")
    _add_bullet(doc, "Chưa hỗ trợ đọc trực tiếp file PDF dạng ảnh scan (chưa tích hợp OCR) hoặc cào trực tiếp đường dẫn bài báo web.")

    _add_h2(doc, "2. Hướng phát triển")
    _add_bullet(doc, "Tích hợp Speech-to-Text (Whisper) và Text-to-Speech tiếng Việt để hiện thực hóa đầy đủ trải nghiệm dò bài bằng giọng nói như bản thiết kế Figma.")
    _add_bullet(doc, "Bổ sung mô-đun OCR (Tesseract / PaddleOCR) cho file PDF scan và hỗ trợ mô hình Embedding cục bộ đa ngôn ngữ (như BGE-M3 hoặc multilingual-e5) để truy xuất chéo ngôn ngữ chính xác ngay cả khi chạy offline.")
    _add_bullet(doc, "Xây dựng cơ sở dữ liệu tài khoản người dùng (SQLite/PostgreSQL), đồng bộ giao diện biểu đồ lịch sử học tập dài hạn và thuật toán lặp lại ngắt quãng (Spaced Repetition – SM-2) cho Flashcards.")
    _add_bullet(doc, "Tối ưu giao diện đáp ứng (Responsive) trên màn hình điện thoại di động và bổ sung chế độ Sáng/Tối (Dark/Light Mode) theo góp ý của người dùng khảo sát.")

    # ==================== X. TÀI LIỆU THAM KHẢO ====================
    _add_h1(doc, "X. Tài liệu tham khảo", page_break=False)
    refs_with_links = [
        (
            "Jakob Nielsen (1994, cập nhật 2024). \"10 Usability Heuristics for User Interface Design\", Nielsen Norman Group.",
            [("", "https://www.nngroup.com/articles/ten-usability-heuristics/")],
        ),
        (
            "Don Norman (2013). \"The Design of Everyday Things: Revised and Expanded Edition\", Basic Books.",
            [("", "https://jnd.org/books/the-design-of-everyday-things-revised-and-expanded-edition/")],
        ),
        (
            "Ben Shneiderman (2016). \"The Eight Golden Rules of Interface Design\", University of Maryland.",
            [("", "https://www.cs.umd.edu/users/ben/goldenrules.html")],
        ),
        (
            "John Brooke (1996). \"SUS: A Quick and Dirty Usability Scale\", Usability Evaluation in Industry (tổng quan tiêu chuẩn SUS).",
            [("", "https://www.usability.gov/how-to-and-tools/methods/system-usability-scale.html")],
        ),
        (
            "Patrick Lewis et al. (2020). \"Retrieval-Augmented Generation for Knowledge-Intensive NLP Tasks\", NeurIPS 2020 (arXiv:2005.11401).",
            [("", "https://arxiv.org/abs/2005.11401")],
        ),
        (
            "Microsoft Research (2019). \"Guidelines for Human-AI Interaction\", ACM CHI Conference.",
            [("", "https://www.microsoft.com/en-us/research/project/guidelines-for-human-ai-interaction/")],
        ),
        (
            "Tài liệu kỹ thuật phát triển ứng dụng Python & AI:",
            [
                ("Streamlit", "https://docs.streamlit.io/"),
                ("Google Gemini API", "https://ai.google.dev/gemini-api/docs"),
                ("OpenAI API", "https://platform.openai.com/docs"),
                ("Scikit-learn TF-IDF", "https://scikit-learn.org/stable/modules/feature_extraction.html"),
            ],
        ),
        (
            "Các nền tảng hỗ trợ học tập trong nước được khảo sát:",
            [
                ("Azota", "https://azota.vn/"),
                ("Onluyen.vn", "https://www.onluyen.vn/"),
                ("SHub Classroom", "https://shub.edu.vn/"),
            ],
        ),
        (
            "Các nền tảng hỗ trợ học tập quốc tế được khảo sát:",
            [
                ("Google NotebookLM", "https://notebooklm.google.com/"),
                ("Quizlet", "https://quizlet.com/"),
                ("ChatPDF", "https://www.chatpdf.com/"),
            ],
        ),
        (
            "Tệp thiết kế nguyên mẫu Figma của đề tài Dò Bài AI – Tương tác Người Máy:",
            [("Figma", "https://www.figma.com/design/5IMdBPOXdPBEEx2gZGKkTd/D%C3%B2-b%C3%A0i-AI---T%C6%B0%C6%A1ng-t%C3%A1c-ng%C6%B0%E1%BB%9Di-m%C3%A1y")],
        ),
    ]
    for idx, (citation, links) in enumerate(refs_with_links, start=1):
        _add_ref_item(doc, idx, citation, links)

    try:
        doc.save(OUT_DOCX)
        return OUT_DOCX
    except PermissionError:
        alt_out = OUT_DOCX.with_name(OUT_DOCX.stem + "_v2.docx")
        doc.save(alt_out)
        return alt_out


if __name__ == "__main__":
    out = build_report()
    print(f"REPORT GENERATED SUCCESSFULLY: {out} ({out.stat().st_size:,} bytes)")
