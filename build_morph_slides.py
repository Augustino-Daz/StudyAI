"""Tạo bài thuyết trình PowerPoint 16 slide chuẩn học thuật với hiệu ứng Morph Transition thật
(OpenXML p159:morph + đặt tên đối tượng !!name khớp nhau giữa các slide kế tiếp),
tích hợp logo ĐH Quy Nhơn, ảnh Figma (Bản mẫu 2 & Bản chi tiết), 6 nền tảng khảo sát,
biểu đồ khảo sát người dùng (n=20), biểu đồ thực nghiệm (50 RAG, 16 Quiz, 14 Flashcards) và ghi chú thuyết trình.
"""

from __future__ import annotations

from pathlib import Path
from typing import List, Optional, Tuple

from docx import Document as DocxDocument
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

BASE_DIR = Path(__file__).resolve().parent
FIGMA_DIR = BASE_DIR / "report_assets" / "figma"
PLAT_DIR = BASE_DIR / "report_assets" / "platforms"
CHARTS_DIR = BASE_DIR / "report_assets" / "charts"
SLIDE_ASSETS_DIR = BASE_DIR / "report_assets" / "slides"
SLIDE_ASSETS_DIR.mkdir(parents=True, exist_ok=True)
OUT_PPTX = BASE_DIR / "Slide_Bao_Cao_StudyAI_HCI_Morph.pptx"

# Bảng màu đồng bộ tuyệt đối với Figma Dò Bài AI
NAVY_BG = RGBColor(0x0F, 0x17, 0x2A)
NAVY_CARD = RGBColor(0x1E, 0x29, 0x3B)
NAVY_SOFT = RGBColor(0x17, 0x20, 0x3A)
LIGHT_BG = RGBColor(0xF6, 0xF8, 0xFC)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
INDIGO = RGBColor(0x5B, 0x5C, 0xE6)
INDIGO_DARK = RGBColor(0x37, 0x30, 0xA3)
INDIGO_SOFT = RGBColor(0xEE, 0xF2, 0xFF)
VIOLET = RGBColor(0x7C, 0x3A, 0xED)
EMERALD = RGBColor(0x10, 0xB9, 0x81)
EMERALD_SOFT = RGBColor(0xEC, 0xFD, 0xF5)
AMBER = RGBColor(0xF5, 0x9E, 0x0B)
AMBER_SOFT = RGBColor(0xFF, 0xFB, 0xEB)
ROSE = RGBColor(0xEF, 0x44, 0x44)
ROSE_SOFT = RGBColor(0xFE, 0xF2, 0xF2)
TEXT_DARK = RGBColor(0x0F, 0x17, 0x2A)
TEXT_MUTED = RGBColor(0x47, 0x55, 0x69)
TEXT_LIGHT = RGBColor(0xCB, 0xD5, 0xE1)
BORDER_LIGHT = RGBColor(0xE2, 0xE8, 0xF0)

FONT_MAIN = "Segoe UI"
TOTAL_SLIDES = 16


def _extract_qnu_logo() -> Optional[Path]:
    """Trích xuất logo Trường Đại học Quy Nhơn từ file Thực_hành_chuyên_ngành_TaskWeaver.docx."""
    logo_path = SLIDE_ASSETS_DIR / "qnu_logo.png"
    if logo_path.exists():
        return logo_path
    src_docx = BASE_DIR / "Thực_hành_chuyên_ngành_TaskWeaver.docx"
    if not src_docx.exists():
        return None
    d = DocxDocument(src_docx)
    if "rId12" in d.part.rels:
        logo_path.write_bytes(d.part.rels["rId12"].target_part.blob)
        return logo_path
    return None


def _add_morph_transition(slide, duration_ms: int = 850) -> None:
    """Gắn hiệu ứng chuyển slide Morph chuẩn OpenXML (p159:morph byObject) kèm fallback Fade."""
    xml_str = f"""
    <mc:AlternateContent
        xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
        xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
        xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"
        xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main">
      <mc:Choice Requires="p159">
        <p:transition spd="med" p14:dur="{duration_ms}">
          <p159:morph option="byObject"/>
        </p:transition>
      </mc:Choice>
      <mc:Fallback>
        <p:transition spd="med">
          <p:fade/>
        </p:transition>
      </mc:Fallback>
    </mc:AlternateContent>
    """
    el = etree.fromstring(xml_str.encode("utf-8"))
    sld = slide._element
    # Đặt ngay sau <p:cSld> hoặc <p:clrMapOvr> theo đúng thứ tự schema OOXML
    timing = sld.find("{http://schemas.openxmlformats.org/presentationml/2006/main}timing")
    if timing is not None:
        sld.insert(list(sld).index(timing), el)
    else:
        sld.append(el)


def _set_bg(slide, color: RGBColor) -> None:
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def _set_notes(slide, text: str) -> None:
    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.text = text


def _add_shape(
    slide,
    shape_type,
    left: float,
    top: float,
    width: float,
    height: float,
    fill_color: RGBColor,
    line_color: Optional[RGBColor] = None,
    line_pt: float = 1.0,
    name: Optional[str] = None,
    transparency_alpha: Optional[int] = None,
):
    shp = slide.shapes.add_shape(shape_type, Inches(left), Inches(top), Inches(width), Inches(height))
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill_color
    if transparency_alpha is not None:
        # Đặt độ trong suốt alpha (0..100000, ví dụ 18000 = 18% opacity)
        srgb = shp._element.xpath(".//a:solidFill/a:srgbClr")
        if srgb:
            alpha = etree.SubElement(srgb[0], "{http://schemas.openxmlformats.org/drawingml/2006/main}alpha")
            alpha.set("val", str(transparency_alpha))
    if line_color is not None:
        shp.line.color.rgb = line_color
        shp.line.width = Pt(line_pt)
    else:
        shp.line.fill.background()
    if name:
        shp.name = name
    return shp


def _add_text(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    font_size: float = 14,
    bold: bool = False,
    italic: bool = False,
    color: RGBColor = TEXT_DARK,
    align=PP_ALIGN.LEFT,
    valign=MSO_ANCHOR.TOP,
    name: Optional[str] = None,
):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.03)
    tf.margin_bottom = Inches(0.03)
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = text
    r.font.name = FONT_MAIN
    r.font.size = Pt(font_size)
    r.font.bold = bold
    r.font.italic = italic
    r.font.color.rgb = color
    return tb


def _add_bullets(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    items: List[Tuple[str, str]],
    font_size: float = 13,
    text_color: RGBColor = TEXT_DARK,
    accent_color: RGBColor = INDIGO_DARK,
    space_after: float = 7,
    name: Optional[str] = None,
):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    for idx, (lead, body) in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(space_after)
        p.line_spacing = 1.2
        r_dot = p.add_run()
        r_dot.text = "▸ "
        r_dot.font.name = FONT_MAIN
        r_dot.font.size = Pt(font_size)
        r_dot.font.bold = True
        r_dot.font.color.rgb = INDIGO
        if lead:
            r_l = p.add_run()
            r_l.text = lead + " "
            r_l.font.name = FONT_MAIN
            r_l.font.size = Pt(font_size)
            r_l.font.bold = True
            r_l.font.color.rgb = accent_color
        r_b = p.add_run()
        r_b.text = body
        r_b.font.name = FONT_MAIN
        r_b.font.size = Pt(font_size)
        r_b.font.color.rgb = text_color
    return tb


def _add_pic_fit(
    slide,
    img_path: Path,
    left: float,
    top: float,
    max_w: float,
    max_h: float,
    name: Optional[str] = None,
    add_frame: bool = True,
    frame_color: RGBColor = BORDER_LIGHT,
):
    """Chèn ảnh giữ đúng tỷ lệ gốc, căn giữa trong khung (max_w, max_h) kèm viền bo nhẹ."""
    from PIL import Image

    with Image.open(img_path) as im:
        iw, ih = im.size
    ratio = min(max_w / iw, max_h / ih)
    w = iw * ratio
    h = ih * ratio
    x = left + (max_w - w) / 2
    y = top + (max_h - h) / 2

    if add_frame:
        _add_shape(
            slide,
            MSO_SHAPE.ROUNDED_RECTANGLE,
            x - 0.05,
            y - 0.05,
            w + 0.10,
            h + 0.10,
            WHITE,
            line_color=frame_color,
            line_pt=1.2,
            name=(name + "_frame") if name else None,
        )
    pic = slide.shapes.add_picture(str(img_path), Inches(x), Inches(y), width=Inches(w), height=Inches(h))
    if name:
        pic.name = name
    return pic


def _add_morph_chrome(
    slide,
    slide_idx: int,
    section_tag: str,
    title: str,
    subtitle: str = "",
    dark: bool = False,
    orb1_pos: Tuple[float, float, float] = (11.2, -0.9, 3.2),
    orb2_pos: Tuple[float, float, float] = (-0.8, 5.8, 2.4),
) -> None:
    """Chèn bộ phần tử Morph xuyên suốt toàn bộ 16 slide (orb nền, thanh tiến độ, badge mục, đường nhấn)."""
    _set_bg(slide, NAVY_BG if dark else LIGHT_BG)

    # 1. Hai khối cầu trang trí Morph mượt vị trí & kích thước qua từng slide
    o1x, o1y, o1s = orb1_pos
    o2x, o2y, o2s = orb2_pos
    _add_shape(
        slide, MSO_SHAPE.OVAL, o1x, o1y, o1s, o1s,
        INDIGO if dark else INDIGO,
        name="!!orb_primary",
        transparency_alpha=24000 if dark else 9000,
    )
    _add_shape(
        slide, MSO_SHAPE.OVAL, o2x, o2y, o2s, o2s,
        VIOLET if dark else EMERALD,
        name="!!orb_secondary",
        transparency_alpha=22000 if dark else 8500,
    )

    if slide_idx > 1:
        _add_morph_transition(slide, duration_ms=850)

    # 2. Thanh tiến độ Morph chạy mượt ở đáy slide
    bar_y = 7.22
    _add_shape(
        slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.55, bar_y, 11.4, 0.08,
        NAVY_CARD if dark else BORDER_LIGHT,
        name="!!progress_track",
    )
    fill_w = max(0.4, 11.4 * (slide_idx / TOTAL_SLIDES))
    _add_shape(
        slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.55, bar_y, fill_w, 0.08,
        INDIGO if not dark else EMERALD,
        name="!!progress_fill",
    )
    _add_text(
        slide, 12.05, 7.08, 0.8, 0.3,
        f"{slide_idx:02d} / {TOTAL_SLIDES}",
        font_size=10.5, bold=True,
        color=TEXT_LIGHT if dark else TEXT_MUTED,
        align=PP_ALIGN.RIGHT,
        name="!!slide_num",
    )
    _add_text(
        slide, 0.55, 6.95, 6.5, 0.24,
        "STUDYAI — TƯƠNG TÁC NGƯỜI MÁY  |  NGÔ BÁ ĐẠT (CNTT K46D)",
        font_size=9, bold=False,
        color=TEXT_LIGHT if dark else TEXT_MUTED,
        name="!!footer_brand",
    )

    # Nếu là slide nội dung (2..15) thì thêm header chuẩn có Morph badge + accent stripe
    if not dark and title:
        # Pill badge mục
        pill = _add_shape(
            slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.55, 0.32, 2.85, 0.34,
            INDIGO_SOFT, line_color=INDIGO, line_pt=0.8, name="!!section_badge"
        )
        tf = pill.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = section_tag
        r.font.name = FONT_MAIN
        r.font.size = Pt(10)
        r.font.bold = True
        r.font.color.rgb = INDIGO_DARK

        # Đường nhấn Morph
        _add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.55, 0.74, 0.08, 0.62, INDIGO, name="!!accent_stripe")

        _add_text(slide, 0.75, 0.68, 11.9, 0.48, title, font_size=24, bold=True, color=TEXT_DARK, name="!!slide_title")
        if subtitle:
            _add_text(slide, 0.75, 1.15, 11.9, 0.34, subtitle, font_size=12.5, italic=False, color=TEXT_MUTED, name="!!slide_sub")


def _add_kpi_card(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    big_val: str,
    label: str,
    sub: str,
    accent: RGBColor,
    bg: RGBColor = WHITE,
    name: Optional[str] = None,
) -> None:
    _add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height, bg, line_color=BORDER_LIGHT, line_pt=1.0, name=name)
    _add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, 0.08, accent)
    _add_text(slide, left + 0.16, top + 0.18, width - 0.32, 0.52, big_val, font_size=26, bold=True, color=accent)
    _add_text(slide, left + 0.16, top + 0.72, width - 0.32, 0.3, label, font_size=12, bold=True, color=TEXT_DARK)
    if sub:
        _add_text(slide, left + 0.16, top + 1.0, width - 0.32, 0.4, sub, font_size=10, color=TEXT_MUTED)


def build_presentation() -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    logo_path = _extract_qnu_logo()

    # ==================== SLIDE 1: TRANG BÌA (DARK NAVY HERO) ====================
    s1 = prs.slides.add_slide(blank)
    _add_morph_chrome(s1, 1, "BÁO CÁO BÀI TẬP LỚN", "", dark=True, orb1_pos=(9.8, -1.2, 4.6), orb2_pos=(-1.2, 4.8, 3.6))

    # Accent vertical bar (sẽ Morph thành thanh nhấn tiêu đề ở Slide 2!)
    _add_shape(s1, MSO_SHAPE.ROUNDED_RECTANGLE, 0.65, 1.55, 0.11, 2.35, INDIGO, name="!!accent_stripe")

    # Header trường & logo
    if logo_path and logo_path.exists():
        s1.shapes.add_picture(str(logo_path), Inches(0.65), Inches(0.45), height=Inches(0.82))
        _add_text(s1, 1.62, 0.48, 6.2, 0.36, "TRƯỜNG ĐẠI HỌC QUY NHƠN", font_size=14, bold=True, color=WHITE)
        _add_text(s1, 1.62, 0.82, 6.2, 0.32, "KHOA CÔNG NGHỆ THÔNG TIN  ·  HỌC PHẦN TƯƠNG TÁC NGƯỜI MÁY", font_size=10.5, bold=False, color=TEXT_LIGHT)

    # Pill badge (Morph actor)
    b1 = _add_shape(s1, MSO_SHAPE.ROUNDED_RECTANGLE, 0.95, 1.55, 3.35, 0.36, NAVY_CARD, line_color=INDIGO, line_pt=1.0, name="!!section_badge")
    p = b1.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = "✦  BÁO CÁO BÀI TẬP LỚN  ·  2026"
    r.font.name = FONT_MAIN
    r.font.size = Pt(10.5)
    r.font.bold = True
    r.font.color.rgb = RGBColor(0xA5, 0xB4, 0xFC)

    _add_text(s1, 0.92, 2.02, 6.8, 0.9, "STUDYAI", font_size=48, bold=True, color=WHITE, name="!!slide_title")
    _add_text(
        s1, 0.92, 2.95, 6.6, 1.0,
        "Hệ thống hội thoại thông minh hỗ trợ học tập\nbằng LLM và RAG",
        font_size=21, bold=True, color=RGBColor(0xC7, 0xD2, 0xFE), name="!!slide_sub",
    )

    # Thẻ thông tin sinh viên (Morph card_1)
    _add_shape(s1, MSO_SHAPE.ROUNDED_RECTANGLE, 0.65, 4.35, 6.55, 2.15, NAVY_CARD, line_color=RGBColor(0x33, 0x41, 0x55), line_pt=1.0, name="!!card_1")
    _add_bullets(
        s1, 0.88, 4.55, 6.1, 1.85,
        [
            ("Sinh viên thực hiện:", "NGÔ BÁ ĐẠT  —  MSSV: 4651050053"),
            ("Ngành & Khóa:", "Công nghệ Thông tin  ·  CNTT K46D"),
            ("Giảng viên hướng dẫn:", "TS. LÊ QUANG HÙNG"),
            ("Thời gian báo cáo:", "Gia Lai, Tháng 11 năm 2026"),
        ],
        font_size=13, text_color=WHITE, accent_color=RGBColor(0xA5, 0xB4, 0xFC), space_after=6,
    )

    # Hero preview Figma giao diện bên phải (Morph hero_stage)
    _add_shape(s1, MSO_SHAPE.ROUNDED_RECTANGLE, 7.55, 1.45, 5.25, 5.05, NAVY_CARD, line_color=INDIGO, line_pt=1.5, name="!!hero_stage")
    _add_pic_fit(s1, FIGMA_DIR / "ct_01.png", 7.72, 1.65, 4.91, 3.35, name="!!figma_preview", add_frame=False)
    _add_text(s1, 7.75, 5.18, 4.85, 0.35, "Thiết kế Figma → Ứng dụng Streamlit RAG thực tế", font_size=12.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    _add_text(s1, 7.75, 5.55, 4.85, 0.72, "Chat RAG có trích dẫn · 3 Chế độ gia sư · Flashcards lật thẻ\nTrắc nghiệm tự động · Tự động ghi log thực nghiệm", font_size=10.5, color=TEXT_LIGHT, align=PP_ALIGN.CENTER)

    _set_notes(s1, "Xin chào Thầy và các bạn. Em là Ngô Bá Đạt, lớp CNTT K46D. Hôm nay em xin trình bày báo cáo bài tập lớn môn Tương tác Người Máy với đề tài: StudyAI – Hệ thống hội thoại thông minh hỗ trợ học tập bằng LLM và RAG.")

    # ==================== SLIDE 2: NỘI DUNG TRÌNH BÀY (AGENDA — MORPH 6 THẺ) ====================
    s2 = prs.slides.add_slide(blank)
    _add_morph_chrome(s2, 2, "TỔNG QUAN BÁO CÁO", "Lộ trình trình bày", "Quy trình Thiết kế lấy người dùng làm trung tâm (UCD) từ khảo sát đến thực nghiệm LLM & RAG", orb1_pos=(10.5, -1.0, 2.8), orb2_pos=(-0.7, 5.5, 2.2))

    agenda = [
        ("01", "Giới thiệu & Bài toán", "Bối cảnh tự học đại học, vấn đề ảo giác AI và định hướng StudyAI", INDIGO, "!!card_1"),
        ("02", "Khảo sát 6 nền tảng", "3 hệ thống trong nước (Azota, Onluyen, SHub) & 3 quốc tế (NotebookLM, Quizlet, ChatPDF)", VIOLET, "!!card_2"),
        ("03", "Phân tích người dùng", "2 lớp người dùng (Sinh viên & Giảng viên), 5 Persona và yêu cầu HCI cốt lõi", EMERALD, "!!card_3"),
        ("04", "Thiết kế 2 vòng Figma", "Bản mẫu 2 (12 màn hình) nâng cấp lên Bản chi tiết (10 màn hình) chuẩn Heuristic", INDIGO, "!!card_4"),
        ("05", "Khảo sát UX (n = 20)", "Đánh giá 9 tiêu chí giao diện (4.38–4.69/5) và tiếp thu cải tiến trực tiếp", AMBER, "!!card_5"),
        ("06", "Chatbot RAG & Thực nghiệm", "Kiến trúc Hybrid RAG, nút dấu cộng (+) và kết quả trên 5 bộ tài liệu song ngữ", EMERALD, "!!card_6"),
    ]
    for idx, (num, head, desc, col, cname) in enumerate(agenda):
        r_i, c_i = divmod(idx, 3)
        x = 0.55 + c_i * 4.15
        y = 1.85 + r_i * 2.45
        _add_shape(s2, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, 3.92, 2.18, WHITE, line_color=BORDER_LIGHT, line_pt=1.2, name=cname)
        badge = _add_shape(slide=s2, shape_type=MSO_SHAPE.ROUNDED_RECTANGLE, left=x + 0.22, top=y + 0.22, width=0.65, height=0.45, fill_color=col)
        bp = badge.text_frame.paragraphs[0]
        bp.alignment = PP_ALIGN.CENTER
        br = bp.add_run()
        br.text = num
        br.font.name = FONT_MAIN
        br.font.size = Pt(14)
        br.font.bold = True
        br.font.color.rgb = WHITE
        _add_text(s2, x + 0.22, y + 0.80, 3.48, 0.42, head, font_size=15.5, bold=True, color=TEXT_DARK)
        _add_text(s2, x + 0.22, y + 1.25, 3.48, 0.80, desc, font_size=11.5, color=TEXT_MUTED)

    _set_notes(s2, "Bài trình bày gồm 6 phần chính theo đúng quy trình Thiết kế lấy người dùng làm trung tâm UCD: từ xác định bài toán, khảo sát 6 hệ thống trong và ngoài nước, thiết kế 2 vòng trên Figma, khảo sát 20 người dùng đến xây dựng và thực nghiệm Chatbot LLM + RAG.")

    # ==================== SLIDE 3: LÝ DO CHỌN ĐỀ TÀI & ĐỊNH NGHĨA BÀI TOÁN ====================
    s3 = prs.slides.add_slide(blank)
    _add_morph_chrome(s3, 3, "01 · GIỚI THIỆU & BÀI TOÁN", "Vấn đề thực tiễn & Giải pháp StudyAI", "Giải quyết bài toán tự học chủ động từ giáo trình cá nhân bằng LLM kết hợp Hybrid RAG", orb1_pos=(11.3, 4.9, 2.9), orb2_pos=(-0.9, -0.7, 2.3))

    # Cột trái: 3 Nỗi đau (Morph từ card_1)
    _add_shape(s3, MSO_SHAPE.ROUNDED_RECTANGLE, 0.55, 1.72, 5.75, 4.95, WHITE, line_color=ROSE, line_pt=1.3, name="!!card_1")
    _add_shape(s3, MSO_SHAPE.ROUNDED_RECTANGLE, 0.55, 1.72, 5.75, 0.52, ROSE_SOFT)
    _add_text(s3, 0.78, 1.82, 5.3, 0.36, "⚠️  Hạn chế của phương pháp học & AI truyền thống", font_size=14.5, bold=True, color=ROSE)
    _add_bullets(
        s3, 0.78, 2.45, 5.3, 4.0,
        [
            ("Quá tải tài liệu đa định dạng:", "Giáo trình PDF, DOCX, slide tiếng Việt & tiếng Anh dài hàng trăm trang khiến sinh viên khó tự tổng hợp câu hỏi ôn thi."),
            ("Ảo giác AI (Hallucination):", "Chatbot AI tổng quát dễ trả lời sai giáo trình, thiếu trích dẫn nguồn nên sinh viên khó kiểm chứng độ chính xác."),
            ("Trải nghiệm học tập rời rạc:", "Phải chuyển qua lại giữa trình đọc PDF, công cụ chat, app làm Flashcards và web luyện trắc nghiệm gây phân tán chú ý."),
        ],
        font_size=13, accent_color=ROSE, space_after=14,
    )

    # Mũi tên chuyển hóa giữa 2 cột
    arr = _add_shape(s3, MSO_SHAPE.RIGHT_ARROW, 6.45, 3.85, 0.55, 0.55, INDIGO, name="!!card_3")

    # Cột phải: Giải pháp StudyAI (Morph từ card_2)
    _add_shape(s3, MSO_SHAPE.ROUNDED_RECTANGLE, 7.15, 1.72, 5.63, 4.95, WHITE, line_color=INDIGO, line_pt=1.5, name="!!card_2")
    _add_shape(s3, MSO_SHAPE.ROUNDED_RECTANGLE, 7.15, 1.72, 5.63, 0.52, INDIGO_SOFT)
    _add_text(s3, 7.38, 1.82, 5.2, 0.36, "✨  Giải pháp StudyAI (LLM + Hybrid RAG)", font_size=14.5, bold=True, color=INDIGO_DARK)
    _add_bullets(
        s3, 7.38, 2.45, 5.2, 4.0,
        [
            ("Nạp tài liệu đa định dạng:", "Tải trực tiếp PDF, DOCX, TXT, MD → tự động tách đoạn (chunking) và lập chỉ mục Hybrid RAG."),
            ("Hội thoại bám sát nguồn:", "Mọi câu trả lời đều kèm trích dẫn [Nguồn X] (tên file, mục/trang, % độ khớp) và 3 Chế độ gia sư."),
            ("Học chủ động (Active Recall):", "Tự động sinh bộ Flashcards lật thẻ (xuất CSV) và đề Trắc nghiệm chấm điểm kèm chức năng Ôn lại câu sai."),
            ("Giao diện hợp nhất chuẩn HCI:", "Khung Chatbot cố định đáy màn hình + nút dấu cộng (+) gom gọn mọi công cụ trên một không gian duy nhất."),
        ],
        font_size=12.5, accent_color=INDIGO_DARK, space_after=11,
    )

    _set_notes(s3, "Sinh viên hiện nay gặp 3 vấn đề lớn: tài liệu nhiều định dạng, AI tổng quát dễ bịa thông tin không dẫn nguồn, và phải chuyển đổi quá nhiều công cụ. StudyAI giải quyết bằng kiến trúc Hybrid RAG có trích dẫn nguồn, kết hợp Flashcards và Trắc nghiệm tự động trong một giao diện hợp nhất.")

    # ==================== SLIDE 4: KHẢO SÁT TRONG NƯỚC (3 NỀN TẢNG + ẢNH CHỨC NĂNG) ====================
    s4 = prs.slides.add_slide(blank)
    _add_morph_chrome(s4, 4, "02 · KHẢO SÁT HỆ THỐNG", "Khảo sát 3 nền tảng hỗ trợ học tập trong nước", "Phân tích giao diện thực tế, ưu điểm và khoảng trống chức năng của Azota, Onluyen.vn và SHub Classroom", orb1_pos=(10.8, -0.8, 2.6), orb2_pos=(-0.6, 5.6, 2.1))

    dom = [
        ("Azota", PLAT_DIR / "01_azota_features.png", INDIGO, "!!card_1",
         "Tách đề nhanh từ Word/PDF, chấm điểm & phổ điểm rõ ràng, giao diện tiếng Việt dễ dùng.",
         "Thiên về GV giao bài; chưa có Chatbot RAG hỏi đáp giáo trình hay Flashcards tự động."),
        ("Onluyen.vn", PLAT_DIR / "02_onluyen_features.png", VIOLET, "!!card_2",
         "Biểu đồ cây kiến thức & tiến độ trực quan, luyện thi thích ứng theo chuyên đề.",
         "Nội dung đóng gói cố định cho phổ thông; chưa cho sinh viên tải giáo trình riêng."),
        ("SHub Classroom", PLAT_DIR / "03_shub_features.png", EMERALD, "!!card_3",
         "Quản lý lớp học, bảng điểm chi tiết và lịch dạy khoa học, đồng bộ đa thiết bị.",
         "Tương tác một chiều (đọc file / làm đề tĩnh); thiếu gia sư AI gợi mở & sinh học liệu."),
    ]
    for idx, (name, img, col, cname, pro, con) in enumerate(dom):
        x = 0.55 + idx * 4.16
        _add_shape(s4, MSO_SHAPE.ROUNDED_RECTANGLE, x, 1.70, 3.92, 5.05, WHITE, line_color=BORDER_LIGHT, line_pt=1.2, name=cname)
        _add_shape(s4, MSO_SHAPE.ROUNDED_RECTANGLE, x, 1.70, 3.92, 0.44, col)
        _add_text(s4, x + 0.16, 1.76, 3.6, 0.32, f"{idx+1}. {name}", font_size=14, bold=True, color=WHITE)
        _add_pic_fit(s4, img, x + 0.14, 2.25, 3.64, 2.15, add_frame=True)
        _add_bullets(
            s4, x + 0.14, 4.52, 3.64, 2.12,
            [("Ưu điểm:", pro), ("Hạn chế:", con)],
            font_size=11, accent_color=col, space_after=6,
        )

    _set_notes(s4, "Ở trong nước, em khảo sát 3 nền tảng tiêu biểu là Azota, Onluyen.vn và SHub Classroom. Điểm mạnh chung là quản lý lớp, chấm trắc nghiệm và biểu đồ tốt, nhưng cả 3 đều thiếu trợ lý hội thoại RAG cho phép sinh viên tự tải giáo trình đại học lên để hỏi đáp có trích dẫn và sinh Flashcards/Quiz tự động.")

    # ==================== SLIDE 5: KHẢO SÁT QUỐC TẾ (MORPH 3 THẺ TỪ SLIDE 4!) ====================
    s5 = prs.slides.add_slide(blank)
    _add_morph_chrome(s5, 5, "02 · KHẢO SÁT HỆ THỐNG", "Khảo sát 3 nền tảng học tập quốc tế", "Kế thừa sức mạnh RAG trích dẫn của NotebookLM/ChatPDF và trải nghiệm Active Recall của Quizlet", orb1_pos=(11.1, 5.2, 2.5), orb2_pos=(-0.7, -0.6, 2.2))

    intl = [
        ("Google NotebookLM", PLAT_DIR / "04_notebooklm_features.png", INDIGO, "!!card_1",
         "RAG đa nguồn bám sát tài liệu xuất sắc, trích dẫn chính xác giảm ảo giác AI.",
         "Thiếu quy trình dò bài chấm điểm thang 10, ôn câu sai và không chạy được Offline."),
        ("Quizlet", PLAT_DIR / "05_quizlet_features.png", VIOLET, "!!card_2",
         "Trải nghiệm lật Flashcards (Still learning / Know it) và chế độ Learn cực kỳ trực quan.",
         "Tính năng AI tạo học liệu bị khóa trả phí; không mạnh về hỏi đáp chuyên sâu theo tài liệu."),
        ("ChatPDF", PLAT_DIR / "06_chatpdf_features.png", EMERALD, "!!card_3",
         "Luồng kéo thả PDF tối giản, mở ngay khung chat hỏi đáp kèm trích dẫn số trang [1].",
         "Chỉ chat văn bản đơn thuần; thiếu Flashcards, Quiz chấm điểm và giới hạn bản miễn phí."),
    ]
    for idx, (name, img, col, cname, pro, con) in enumerate(intl):
        x = 0.55 + idx * 4.16
        _add_shape(s5, MSO_SHAPE.ROUNDED_RECTANGLE, x, 1.70, 3.92, 4.42, WHITE, line_color=BORDER_LIGHT, line_pt=1.2, name=cname)
        _add_shape(s5, MSO_SHAPE.ROUNDED_RECTANGLE, x, 1.70, 3.92, 0.44, col)
        _add_text(s5, x + 0.16, 1.76, 3.6, 0.32, f"{idx+1}. {name}", font_size=14, bold=True, color=WHITE)
        _add_pic_fit(s5, img, x + 0.14, 2.24, 3.64, 1.92, add_frame=True)
        _add_bullets(
            s5, x + 0.14, 4.25, 3.64, 1.80,
            [("Ưu điểm:", pro), ("Hạn chế:", con)],
            font_size=10.8, accent_color=col, space_after=5,
        )

    # Dải kết luận bài học thiết kế dưới cùng
    _add_shape(s5, MSO_SHAPE.ROUNDED_RECTANGLE, 0.55, 6.26, 12.23, 0.58, INDIGO_SOFT, line_color=INDIGO, line_pt=1.0, name="!!card_4")
    _add_text(
        s5, 0.78, 6.36, 11.8, 0.38,
        "💡 Định hướng StudyAI: Hội tụ RAG trích dẫn (NotebookLM/ChatPDF) + Flashcards/Quiz chủ động (Quizlet) + Giao diện tiếng Việt chạy được cả API & Offline.",
        font_size=11.8, bold=True, color=INDIGO_DARK, align=PP_ALIGN.CENTER,
    )

    _set_notes(s5, "Với 3 nền tảng quốc tế là Google NotebookLM, Quizlet và ChatPDF, mỗi hệ thống mạnh một mảng riêng. StudyAI kết hợp cả 3 ưu điểm này vào một không gian duy nhất phù hợp với sinh viên Việt Nam.")

    # ==================== SLIDE 6: PHÂN TÍCH NGƯỜI DÙNG & PERSONAS ====================
    s6 = prs.slides.add_slide(blank)
    _add_morph_chrome(s6, 6, "03 · PHÂN TÍCH NGƯỜI DÙNG", "Đối tượng người dùng & Yêu cầu thiết kế HCI", "Phân tích 2 lớp người dùng (5 hồ sơ Persona) làm nền tảng cho kiến trúc thông tin và giao diện", orb1_pos=(10.9, -0.9, 2.8), orb2_pos=(9.8, 5.4, 2.1))

    # 2 lớp người dùng (bên trái)
    _add_shape(s6, MSO_SHAPE.ROUNDED_RECTANGLE, 0.55, 1.72, 6.1, 2.42, WHITE, line_color=INDIGO, line_pt=1.2, name="!!card_1")
    _add_text(s6, 0.78, 1.85, 5.65, 0.36, "🎓  Lớp 1: Sinh viên & Người tự học (3 Persona)", font_size=14.5, bold=True, color=INDIGO_DARK)
    _add_bullets(
        s6, 0.78, 2.28, 5.65, 1.75,
        [
            ("Sinh viên CNTT (21t):", "Nhiều slide PDF/tiếng Anh; cần hỏi đáp nhanh có trích dẫn trang & ôn riêng câu sai."),
            ("Sinh viên năm 2 (20t):", "Học trên laptop & điện thoại; cần giao diện tối giản, Flashcards lật thẻ có gợi ý."),
            ("Người đi làm tự học (26t):", "Thời gian ngắn (30–45p/tối); cần biểu đồ tiến độ và lịch sử ôn tập rõ ràng."),
        ],
        font_size=11.5, accent_color=INDIGO_DARK, space_after=5,
    )

    _add_shape(s6, MSO_SHAPE.ROUNDED_RECTANGLE, 0.55, 4.34, 6.1, 2.32, WHITE, line_color=EMERALD, line_pt=1.2, name="!!card_2")
    _add_text(s6, 0.78, 4.47, 5.65, 0.36, "👨‍🏫  Lớp 2: Giảng viên & Trợ giảng (2 Persona)", font_size=14.5, bold=True, color=EMERALD)
    _add_bullets(
        s6, 0.78, 4.90, 5.65, 1.65,
        [
            ("Trợ giảng AI (27t):", "Cần sinh nhanh câu hỏi bám sát giáo trình và xuất Flashcards ra CSV chia sẻ lớp."),
            ("Giảng viên ĐH (36t):", "Đề cao phương pháp Socratic (gợi mở tư duy thay vì chép đáp án) & nguồn minh bạch."),
        ],
        font_size=11.5, accent_color=EMERALD, space_after=8,
    )

    # 4 yêu cầu HCI cốt lõi (bên phải)
    _add_shape(s6, MSO_SHAPE.ROUNDED_RECTANGLE, 6.95, 1.72, 5.83, 4.94, INDIGO_SOFT, line_color=INDIGO, line_pt=1.2, name="!!card_3")
    _add_text(s6, 7.20, 1.88, 5.35, 0.4, "🎯  4 Yêu cầu HCI rút ra cho thiết kế", font_size=15, bold=True, color=NAVY_BG)

    reqs = [
        ("01 · Giảm tải trí nhớ (Recognition > Recall)", "Hiển thị sẵn gợi ý câu hỏi nhanh từ tài liệu và nút chọn Option Pills thay vì bắt người học nhớ lệnh."),
        ("02 · Minh bạch nguồn AI (Explainability)", "Mọi phản hồi AI phải kèm nguồn trích dẫn có thể mở rộng xem nguyên văn và % độ khớp."),
        ("03 · Luồng thao tác ngắn & ít chuyển trang", "Tải tài liệu xong mở ngay không gian học tập; gom công cụ vào nút (+) gọn gàng."),
        ("04 · Phản hồi tức thì & Ôn tập chủ động", "Chấm điểm Quiz ngay, giải thích lỗi sai chi tiết và cho phép làm lại riêng các câu sai."),
    ]
    for idx, (rt, rd) in enumerate(reqs):
        ry = 2.42 + idx * 1.03
        _add_shape(s6, MSO_SHAPE.ROUNDED_RECTANGLE, 7.18, ry, 5.38, 0.90, WHITE, line_color=BORDER_LIGHT, line_pt=0.8)
        _add_text(s6, 7.34, ry + 0.08, 5.08, 0.28, rt, font_size=11.8, bold=True, color=INDIGO_DARK)
        _add_text(s6, 7.34, ry + 0.37, 5.08, 0.46, rd, font_size=10.5, color=TEXT_MUTED)

    _set_notes(s6, "Qua khảo sát 2 lớp người dùng với 5 Persona, chúng em đúc kết 4 yêu cầu HCI trọng tâm: giảm tải trí nhớ bằng gợi ý sẵn, minh bạch nguồn trích dẫn AI, luồng thao tác gọn ít chuyển trang và phản hồi tức thì hỗ trợ ôn câu sai.")

    # ==================== SLIDE 7: BẢN PHÁC THẢO LẦN 1 — BẢN MẪU 2 (12 MÀN HÌNH) ====================
    s7 = prs.slides.add_slide(blank)
    _add_morph_chrome(s7, 7, "04 · THIẾT KẾ FIGMA (VÒNG 1)", "Bản phác thảo lần 1 — Bản mẫu 2 (12 màn hình)", "Xây dựng đầy đủ luồng người dùng từ trang chủ, tải tài liệu, dò bài văn bản/giọng nói đến tổng kết điểm", orb1_pos=(-0.7, -0.7, 2.5), orb2_pos=(11.3, 5.1, 2.4))

    bm2_grid = [
        ("1. Trang chủ – Bắt đầu nhanh", FIGMA_DIR / "bm2_01.png", 0.55, 1.70),
        ("5. Tùy chỉnh buổi dò bài", FIGMA_DIR / "bm2_05.png", 4.68, 1.70),
        ("6. Phiên dò bài AI (Text/Voice)", FIGMA_DIR / "bm2_06.png", 0.55, 4.30),
        ("11. Tổng kết & Đánh giá AI", FIGMA_DIR / "bm2_11.png", 4.68, 4.30),
    ]
    for cap, img_p, gx, gy in bm2_grid:
        _add_pic_fit(s7, img_p, gx, gy, 3.92, 2.18, add_frame=True)
        _add_text(s7, gx, gy + 2.22, 3.92, 0.28, cap, font_size=10.5, bold=True, color=TEXT_DARK, align=PP_ALIGN.CENTER)

    # Cột tóm tắt luồng 12 màn hình bên phải (Morph hero_stage)
    _add_shape(s7, MSO_SHAPE.ROUNDED_RECTANGLE, 8.88, 1.70, 3.90, 5.05, WHITE, line_color=INDIGO, line_pt=1.2, name="!!hero_stage")
    _add_text(s7, 9.10, 1.88, 3.48, 0.36, "📐 Đặc điểm Bản mẫu 2", font_size=14.5, bold=True, color=INDIGO_DARK)
    _add_bullets(
        s7, 9.10, 2.34, 3.48, 4.25,
        [
            ("Quy mô:", "12 màn hình trên khung desktop 1440×900, sidebar sáng bên trái."),
            ("Luồng khép kín:", "Trang chủ → Thư viện → Tải file → Phân tích → Thiết lập → Dò bài (Text & Voice) → Tiến độ → Đánh giá → Tổng kết → Thống kê."),
            ("Điểm cần tối ưu:", "Số màn hình còn dài (tách rời Text, Voice và Tiến độ thành 3 màn), độ tương phản giữa sidebar sáng và nội dung chính chưa nổi bật."),
        ],
        font_size=11.5, accent_color=INDIGO_DARK, space_after=10,
    )

    _set_notes(s7, "Ở vòng phác thảo 1 tức Bản mẫu 2 trên Figma, em thiết kế đầy đủ 12 màn hình bao phủ toàn bộ hành trình học tập. Tuy nhiên khi đánh giá lại theo Heuristic, việc tách rời quá nhiều màn hình trung gian và dùng sidebar sáng làm giảm độ nổi bật thị giác.")

    # ==================== SLIDE 8: MORPH SO SÁNH BẢN MẪU 2 -> BẢN CHI TIẾT ====================
    s8 = prs.slides.add_slide(blank)
    _add_morph_chrome(s8, 8, "04 · NÂNG CẤP THIẾT KẾ HCI", "Cải tiến từ Bản mẫu 2 → Bản chi tiết", "Áp dụng 10 nguyên lý Heuristic của Jakob Nielsen & Don Norman để tinh gọn 12 → 10 màn hình", orb1_pos=(10.9, -0.8, 2.9), orb2_pos=(-0.7, 5.5, 2.4))

    # Trước (Trái)
    _add_shape(s8, MSO_SHAPE.ROUNDED_RECTANGLE, 0.55, 1.72, 5.68, 3.55, WHITE, line_color=BORDER_LIGHT, line_pt=1.2, name="!!card_1")
    _add_text(s8, 0.72, 1.80, 5.35, 0.30, "BẢN MẪU 2 (Vòng 1 — 12 màn hình)", font_size=11.5, bold=True, color=TEXT_MUTED)
    _add_pic_fit(s8, FIGMA_DIR / "bm2_03.png", 0.72, 2.15, 5.34, 2.98, add_frame=False)

    # Mũi tên chuyển tiếp
    _add_shape(s8, MSO_SHAPE.RIGHT_ARROW, 6.42, 3.25, 0.50, 0.45, INDIGO, name="!!card_3")

    # Sau (Phải — Morph figma_preview)
    _add_shape(s8, MSO_SHAPE.ROUNDED_RECTANGLE, 7.10, 1.72, 5.68, 3.55, WHITE, line_color=INDIGO, line_pt=1.8, name="!!card_2")
    _add_text(s8, 7.28, 1.80, 5.35, 0.30, "✦  BẢN CHI TIẾT (Vòng 2 — 10 màn hình hoàn thiện)", font_size=11.5, bold=True, color=INDIGO_DARK)
    _add_pic_fit(s8, FIGMA_DIR / "ct_03.png", 7.28, 2.15, 5.34, 2.98, name="!!figma_preview", add_frame=False)

    # 3 điểm cải tiến dưới cùng
    upgrades = [
        ("1. Sidebar Dark Navy (#11182C)", "Tăng phân cấp thị giác rõ rệt giữa vùng điều hướng tối và khu vực học tập sáng (#F6F8FC).", INDIGO),
        ("2. Breadcrumb & Hướng dẫn 3 bước", "Hiển thị vị trí trang, trạng thái hệ thống, thẻ Quyền riêng tư và hướng dẫn 01–03 ngay cạnh dropzone.", EMERALD),
        ("3. Tinh gọn 12 → 10 màn liền mạch", "Hợp nhất dò bài văn bản, giọng nói & tiến độ vào 1 Phòng dò bài AI; bổ sung màn Cài đặt tiếp cận.", VIOLET),
    ]
    for idx, (ut, ud, col) in enumerate(upgrades):
        ux = 0.55 + idx * 4.16
        _add_shape(s8, MSO_SHAPE.ROUNDED_RECTANGLE, ux, 5.45, 3.92, 1.35, WHITE, line_color=col, line_pt=1.1)
        _add_text(s8, ux + 0.16, 5.55, 3.60, 0.32, ut, font_size=12, bold=True, color=col)
        _add_text(s8, ux + 0.16, 5.88, 3.60, 0.84, ud, font_size=10.5, color=TEXT_MUTED)

    _set_notes(s8, "So sánh trực tiếp màn hình Tải tài liệu giữa Bản mẫu 2 và Bản chi tiết: Bản chi tiết chuyển sidebar sang Dark Navy tạo độ tương phản cao, bổ sung thanh Breadcrumb định vị, thẻ Hướng dẫn nhanh 3 bước, Quyền riêng tư và rút gọn quy trình từ 12 xuống 10 màn hình mạch lạc hơn.")

    # ==================== SLIDE 9: TRƯNG BÀY 4 MÀN HÌNH TRỌNG TÂM BẢN CHI TIẾT ====================
    s9 = prs.slides.add_slide(blank)
    _add_morph_chrome(s9, 9, "04 · BẢN CHI TIẾT FIGMA", "4 màn hình trọng tâm của Bản chi tiết", "Thiết kế nhất quán bảng màu, typography, biểu đồ trực quan và phản hồi trạng thái rõ ràng", orb1_pos=(11.2, 5.0, 2.6), orb2_pos=(-0.8, -0.7, 2.3))

    ct_grid = [
        ("Trang tổng quan — KPI & CTA nổi bật", FIGMA_DIR / "ct_01.png", 0.55, 1.66),
        ("AI phân tích tài liệu — Xem trước & Chương mục", FIGMA_DIR / "ct_04.png", 6.80, 1.66),
        ("Phòng dò bài AI — Tương tác hội thoại trung tâm", FIGMA_DIR / "ct_05.png", 0.55, 4.32),
        ("Lịch sử & tiến độ — Biểu đồ xu hướng & Radar", FIGMA_DIR / "ct_09.png", 6.80, 4.32),
    ]
    for cap, img_p, gx, gy in ct_grid:
        _add_pic_fit(s9, img_p, gx, gy, 5.98, 2.25, add_frame=True, frame_color=INDIGO)
        _add_text(s9, gx, gy + 2.28, 5.98, 0.28, cap, font_size=11, bold=True, color=NAVY_BG, align=PP_ALIGN.CENTER)

    _set_notes(s9, "Đây là 4 màn hình tiêu biểu trong Bản chi tiết trên Figma: Trang tổng quan, AI phân tích tài liệu song song xem trước nội dung, Phòng dò bài AI và Trang Lịch sử & tiến độ với biểu đồ đường và biểu đồ radar đánh giá mức độ thành thạo.")

    # ==================== SLIDE 10: KHẢO SÁT NGƯỜI DÙNG VỀ BẢN THIẾT KẾ (NHÂN KHẨU HỌC) ====================
    s10 = prs.slides.add_slide(blank)
    _add_morph_chrome(s10, 10, "05 · KHẢO SÁT UX (n = 20)", "Khảo sát ý kiến người dùng về bản thiết kế", "Thu thập phản hồi thực tế qua Google Form từ 20 người tham gia trên 9 tiêu chí UI/UX (Likert 1–5)", orb1_pos=(10.7, -0.8, 2.8), orb2_pos=(-0.7, 5.5, 2.2))

    # 4 KPI cards ở trên (Morph từ card_1..4)
    _add_kpi_card(s10, 0.55, 1.68, 2.88, 1.48, "20", "Người tham gia", "14 Nam (70%) · 6 Nữ (30%)", INDIGO, name="!!card_1")
    _add_kpi_card(s10, 3.66, 1.68, 2.88, 1.48, "90%", "Đã từng dùng AI", "18/20 quen ứng dụng học tập AI", EMERALD, name="!!card_2")
    _add_kpi_card(s10, 6.77, 1.68, 2.88, 1.48, "75%", "Nhóm tuổi 18–30", "40% (18–22) · 35% (22–30)", VIOLET, name="!!card_3")
    _add_kpi_card(s10, 9.88, 1.68, 2.90, 1.48, "70%", "Học trên Laptop", "14 Laptop · 11 Điện thoại · 5 PC", AMBER, name="!!card_4")

    # Biểu đồ nhân khẩu học thật
    _add_pic_fit(s10, CHARTS_DIR / "chart_survey_demographics.png", 0.55, 3.35, 12.23, 3.48, name="!!hero_stage", add_frame=True)

    _set_notes(s10, "Sau khi hoàn thiện bản thiết kế chi tiết, em tiến hành khảo sát 20 người dùng thực tế. 75% thuộc độ tuổi 18–30 (sinh viên và người trẻ), 90% đã từng sử dụng ứng dụng AI hỗ trợ học tập và 70% ưu tiên học trên Laptop — rất khớp với bố cục desktop của StudyAI.")

    # ==================== SLIDE 11: KẾT QUẢ 9 TIÊU CHÍ UX & TIẾP THU CẢI TIẾN ====================
    s11 = prs.slides.add_slide(blank)
    _add_morph_chrome(s11, 11, "05 · KHẢO SÁT UX (n = 20)", "Kết quả 9 tiêu chí UI/UX & Tiếp thu cải tiến", "Toàn bộ 9/9 tiêu chí đạt 4.38 – 4.69 / 5.00 (không có mức 1★–2★) cùng 3 cải tiến từ góp ý thực tế", orb1_pos=(11.2, 5.1, 2.6), orb2_pos=(-0.7, -0.7, 2.2))

    _add_pic_fit(s11, CHARTS_DIR / "chart_survey_satisfaction.png", 0.55, 1.68, 8.25, 4.95, name="!!hero_stage", add_frame=True)

    # Cột tiếp thu góp ý (bên phải)
    _add_shape(s11, MSO_SHAPE.ROUNDED_RECTANGLE, 9.00, 1.68, 3.78, 4.95, WHITE, line_color=EMERALD, line_pt=1.3, name="!!card_1")
    _add_shape(s11, MSO_SHAPE.ROUNDED_RECTANGLE, 9.00, 1.68, 3.78, 0.48, EMERALD_SOFT)
    _add_text(s11, 9.18, 1.77, 3.45, 0.32, "✅ Tiếp thu vào bản cài đặt", font_size=13.5, bold=True, color=EMERALD)
    _add_bullets(
        s11, 9.18, 2.30, 3.45, 4.20,
        [
            ("Điểm cao nhất (4.69/5):", "Bố trí nhận xét, đáp án tham khảo & nguồn trích dẫn đạt 100% ≥ 4★."),
            ("Góp ý 'Phòng dò bài hơi khó hiểu':", "Đơn giản hóa thành 1 khung Chatbot cố định dưới cùng kiểu Antigravity + nút (+) gom công cụ."),
            ("Góp ý 'Tổng hợp câu sai để ôn lại':", "Cài đặt ngay nút 'Chỉ ôn câu sai' sau khi nộp Quiz và bộ lọc 'Chỉ xem thẻ chưa thuộc'."),
            ("Góp ý cỡ chữ & màu sắc:", "Đưa vào lộ trình tối ưu Responsive mobile & Dark/Light Mode."),
        ],
        font_size=11, accent_color=TEXT_DARK, space_after=9,
    )

    _set_notes(s11, "Kết quả khảo sát cho thấy tất cả 9 tiêu chí đều đạt từ 4.38 đến 4.69 trên 5 điểm, đặc biệt phần nhận xét và trích dẫn nguồn đạt 4.69/5 với 100% hài lòng. Đặc biệt, hai góp ý giá trị về đơn giản hóa trang dò bài và ôn lại câu sai đã được em hiện thực hóa ngay vào ứng dụng StudyAI.")

    # ==================== SLIDE 12: KIẾN TRÚC CHATBOT LLM & HYBRID RAG ====================
    s12 = prs.slides.add_slide(blank)
    _add_morph_chrome(s12, 12, "06 · CHATBOT LLM & RAG", "Kiến trúc hệ thống StudyAI (LLM + Hybrid RAG)", "Kết hợp truy xuất ngữ nghĩa lai (TF-IDF Offline + Dense Embeddings) với 3 nguồn LLM linh hoạt", orb1_pos=(10.9, -0.8, 2.7), orb2_pos=(-0.7, 5.5, 2.2))

    _add_pic_fit(s12, CHARTS_DIR / "chart_system_architecture.png", 0.55, 1.66, 12.23, 3.65, name="!!hero_stage", add_frame=True, frame_color=INDIGO)

    tech_cards = [
        ("📄 Chunking thông minh", "Đọc PDF, DOCX, TXT, MD; cắt đoạn 750 ký tự gối đầu 120 ký tự giữ nguyên trang/tiêu đề.", INDIGO, "!!card_1"),
        ("🔍 Hybrid Retrieval", "TF-IDF Cosine (100% offline, ~2ms) + tự động ghép Dense Embeddings (70/30) khi có API key.", VIOLET, "!!card_2"),
        ("🎭 3 Chế độ Gia sư", "Giải thích dễ hiểu · Gia sư Socratic (gợi mở tư duy) · Tóm tắt trọng tâm kèm [Nguồn X].", EMERALD, "!!card_3"),
        ("💾 Tự động lưu log", "Tự ghi ngầm JSON & CSV (UTF-8 Excel): độ trễ ms, Top-1 Score, đánh giá, điểm Quiz & Flashcards.", AMBER, "!!card_4"),
    ]
    for idx, (tt, td, col, cname) in enumerate(tech_cards):
        tx = 0.55 + idx * 3.11
        _add_shape(s12, MSO_SHAPE.ROUNDED_RECTANGLE, tx, 5.46, 2.92, 1.38, WHITE, line_color=col, line_pt=1.1, name=cname)
        _add_text(s12, tx + 0.14, 5.55, 2.65, 0.30, tt, font_size=11.5, bold=True, color=col)
        _add_text(s12, tx + 0.14, 5.87, 2.65, 0.90, td, font_size=9.8, color=TEXT_MUTED)

    _set_notes(s12, "Về mặt kỹ thuật, StudyAI được viết bằng Python Streamlit theo kiến trúc mô-đun: đọc đa định dạng và tách đoạn 750 ký tự gối đầu 120 ký tự, truy xuất lai Hybrid RAG kết hợp TF-IDF và Embeddings, hỗ trợ cả Google Gemini, OpenAI và Chế độ Demo Offline hoàn toàn không cần API key.")

    # ==================== SLIDE 13: GIAO DIỆN HỢP NHẤT KIỂU ANTIGRAVITY VỚI NÚT (+) ====================
    s13 = prs.slides.add_slide(blank)
    _add_morph_chrome(s13, 13, "06 · NGUYÊN MẪU THỰC TẾ", "Trải nghiệm hợp nhất: Khung chat cố định & Nút ➕", "Tải tài liệu chuẩn Figma → Tự động mở khung Chatbot cố định đáy màn hình không cần chuyển trang", orb1_pos=(11.1, 5.0, 2.8), orb2_pos=(-0.8, -0.6, 2.2))

    # Trái: Quy trình 3 bước tương tác
    _add_shape(s13, MSO_SHAPE.ROUNDED_RECTANGLE, 0.55, 1.72, 6.25, 4.98, WHITE, line_color=INDIGO, line_pt=1.3, name="!!card_1")
    _add_text(s13, 0.78, 1.88, 5.8, 0.38, "✨ Luồng tương tác hợp nhất kiểu Antigravity", font_size=15, bold=True, color=INDIGO_DARK)
    _add_bullets(
        s13, 0.78, 2.38, 5.8, 4.15,
        [
            ("Bước 1 — Tải tài liệu chuẩn Figma:", "Kéo thả PDF/DOCX/TXT/MD trên màn hình 2 cột Figma; nạp xong tự chuyển ngay vào khung Chatbot AI."),
            ("Bước 2 — Hội thoại cố định đáy màn hình:", "Luồng tin nhắn, thẻ Flashcards và đề Quiz tự cuộn lướt lên mượt mà (autoscroll), thanh nhập liệu đứng yên cố định."),
            ("Bước 3 — Nút dấu cộng (+) ẩn toàn bộ công cụ:", "Bấm (+) mở menu chọn nhanh: Flashcards · Trắc nghiệm (Quiz) · Chế độ gia sư · Gợi ý câu hỏi · Tải thêm tài liệu."),
            ("Bước 4 — Thẻ chọn Option Pills trực quan:", "Chọn tài liệu, số câu/thẻ, mức độ bằng 1 cú bấm; kết quả hiển thị và tương tác trực tiếp ngay trong dòng chat."),
        ],
        font_size=12.2, accent_color=INDIGO_DARK, space_after=11,
    )

    # Phải: Minh họa trực quan cấu trúc nút (+) & các công cụ
    _add_shape(s13, MSO_SHAPE.ROUNDED_RECTANGLE, 7.05, 1.72, 5.73, 4.98, NAVY_BG, line_color=INDIGO, line_pt=1.5, name="!!hero_stage")
    _add_text(s13, 7.30, 1.92, 5.25, 0.36, "Cấu trúc Menu Dấu Cộng (➕) trong StudyAI", font_size=14, bold=True, color=WHITE)

    menu_items = [
        ("🗂️  Tạo Flashcards tự động", "Lật mặt trước/sau · Gợi ý · Đã thuộc/Ôn lại · Xuất CSV Anki", INDIGO),
        ("📝  Tạo Trắc nghiệm (Quiz)", "4 đáp án A/B/C/D · Chấm điểm thang 10 · Giải thích & Ôn câu sai", VIOLET),
        ("🎭  Chế độ Gia sư & Phạm vi RAG", "Giải thích dễ hiểu · Socratic gợi mở · Tóm tắt trọng tâm", EMERALD),
        ("💡  Gợi ý câu hỏi & Tải thêm file", "Sinh sẵn 4 câu hỏi từ tiêu đề mục · Nạp thêm tài liệu tức thì", AMBER),
    ]
    for idx, (mt, md, col) in enumerate(menu_items):
        my = 2.42 + idx * 0.96
        _add_shape(s13, MSO_SHAPE.ROUNDED_RECTANGLE, 7.30, my, 5.23, 0.82, NAVY_CARD, line_color=col, line_pt=1.1)
        _add_text(s13, 7.48, my + 0.08, 4.88, 0.30, mt, font_size=12.5, bold=True, color=WHITE)
        _add_text(s13, 7.48, my + 0.40, 4.88, 0.34, md, font_size=10.2, color=TEXT_LIGHT)

    # Thanh composer mô phỏng ở đáy hộp phải
    _add_shape(s13, MSO_SHAPE.ROUNDED_RECTANGLE, 7.30, 6.26, 0.56, 0.34, INDIGO)
    _add_text(s13, 7.30, 6.26, 0.56, 0.34, "➕", font_size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    _add_shape(s13, MSO_SHAPE.ROUNDED_RECTANGLE, 7.95, 6.26, 3.55, 0.34, WHITE)
    _add_text(s13, 8.05, 6.28, 3.35, 0.30, "Hỏi StudyAI về tài liệu của bạn...", font_size=9.8, color=TEXT_MUTED)
    _add_shape(s13, MSO_SHAPE.ROUNDED_RECTANGLE, 11.58, 6.26, 0.95, 0.34, INDIGO)
    _add_text(s13, 11.58, 6.26, 0.95, 0.34, "Gửi ➤", font_size=10.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

    _set_notes(s13, "Điểm nhấn trải nghiệm của ứng dụng thực tế là thiết kế hợp nhất kiểu Antigravity: người học không phải chuyển qua lại giữa nhiều trang, mọi chức năng tạo Flashcards, tạo Trắc nghiệm, đổi Chế độ gia sư đều gom gọn trong nút dấu cộng bên cạnh ô nhập liệu cố định ở đáy màn hình.")

    # ==================== SLIDE 14: THỰC NGHIỆM RAG (5 BỘ DỮ LIỆU SONG NGỮ — 50 TRUY VẤN) ====================
    s14 = prs.slides.add_slide(blank)
    _add_morph_chrome(s14, 14, "07 · KẾT QUẢ THỰC NGHIỆM", "Thực nghiệm RAG trên 5 bộ tài liệu song ngữ", "50 truy vấn thực tế (3 môn Tiếng Việt + 2 môn Tiếng Anh + ca ngoại lệ/sai phạm vi) & 5/5 kiểm thử chức năng PASS", orb1_pos=(10.9, -0.8, 2.7), orb2_pos=(-0.7, 5.5, 2.2))

    _add_kpi_card(s14, 0.55, 1.66, 2.88, 1.38, "5 môn", "3 Việt · 2 Anh", "73 đoạn RAG · 32,861 ký tự", INDIGO, name="!!card_1")
    _add_kpi_card(s14, 3.66, 1.66, 2.88, 1.38, "78%", "Phản hồi Hữu ích", "39 Hữu ích · 11 Ca ngoại lệ", EMERALD, name="!!card_2")
    _add_kpi_card(s14, 6.77, 1.66, 2.88, 1.38, "2.2 ms", "Độ trễ TB Offline", "Truy xuất TF-IDF tức thì", VIOLET, name="!!card_3")
    _add_kpi_card(s14, 9.88, 1.66, 2.90, 1.38, "5 / 5", "Kiểm thử chức năng", "Top-K · Lọc file · CSV · Ôn sai", AMBER, name="!!card_4")

    _add_pic_fit(s14, CHARTS_DIR / "chart_rag_performance.png", 0.55, 3.20, 12.23, 3.62, name="!!hero_stage", add_frame=True)

    _set_notes(s14, "Em đã thực nghiệm hệ thống trên 5 bộ tài liệu học thuật gồm 3 môn tiếng Việt (Tương tác Người Máy, Phương pháp tính, Cơ sở dữ liệu) và 2 môn tiếng Anh (Software Engineering & AI, Computer Networks & Security). Trên 50 truy vấn RAG kể cả các câu ngoài lề và chọn nhầm phạm vi, độ khớp đúng phạm vi đạt 33–40%, độ trễ trung bình 2.2 ms và tỷ lệ hữu ích đạt 78%.")

    # ==================== SLIDE 15: THỰC NGHIỆM FLASHCARDS & TRẮC NGHIỆM QUIZ ====================
    s15 = prs.slides.add_slide(blank)
    _add_morph_chrome(s15, 15, "07 · KẾT QUẢ THỰC NGHIỆM", "Thực nghiệm sinh Flashcards (14 bộ) & Quiz (16 bài)", "Đánh giá tự động trên dữ liệu thật lưu trong data/quiz_results.csv và data/flashcard_progress.csv", orb1_pos=(11.2, 5.1, 2.6), orb2_pos=(-0.7, -0.6, 2.3))

    _add_pic_fit(s15, CHARTS_DIR / "chart_quiz_flashcards.png", 0.55, 1.66, 12.23, 3.68, name="!!hero_stage", add_frame=True)

    ins = [
        ("📝 16 Bài Trắc nghiệm Quiz", "Điểm trải rộng tự nhiên từ 2.00 → 10.00 (TB 6.06/10) trên cả câu dễ và câu nâng cao chọn sai nhiều.", INDIGO, "!!card_1"),
        ("🎯 Hiệu quả Ôn lại câu sai", "Ví dụ bài CSDL nâng cao tăng từ 3.0/10 lên 7.14/10 khi dùng nút lọc ôn riêng các câu làm sai.", EMERALD, "!!card_2"),
        ("🗂️ 14 Bộ Flashcards (127 thẻ)", "Tỷ lệ ghi nhớ đạt 69/127 thẻ (54.3%), hỗ trợ đánh dấu Cần ôn lại & xuất CSV sang Anki/Quizlet.", VIOLET, "!!card_3"),
    ]
    for idx, (it, idesc, col, cname) in enumerate(ins):
        ix = 0.55 + idx * 4.16
        _add_shape(s15, MSO_SHAPE.ROUNDED_RECTANGLE, ix, 5.48, 3.92, 1.36, WHITE, line_color=col, line_pt=1.1, name=cname)
        _add_text(s15, ix + 0.16, 5.58, 3.60, 0.30, it, font_size=12.2, bold=True, color=col)
        _add_text(s15, ix + 0.16, 5.90, 3.60, 0.85, idesc, font_size=10.5, color=TEXT_MUTED)

    _set_notes(s15, "Ở thực nghiệm học liệu chủ động, hệ thống đã sinh và chấm điểm 16 bài Quiz với điểm trải từ 2.0 đến 10.0 (trung bình 6.06/10) và 14 bộ Flashcards gồm 127 thẻ. Đặc biệt chức năng lọc làm lại riêng câu sai cho thấy sự cải thiện điểm rõ rệt, minh chứng hiệu quả sư phạm của Active Recall.")

    # ==================== SLIDE 16: KẾT LUẬN, HƯỚNG PHÁT TRIỂN & CẢM ƠN (DARK NAVY FINALE) ====================
    s16 = prs.slides.add_slide(blank)
    _add_morph_chrome(s16, 16, "08 · KẾT LUẬN", "", dark=True, orb1_pos=(9.6, -1.0, 4.4), orb2_pos=(-1.0, 4.9, 3.4))

    _add_shape(s16, MSO_SHAPE.ROUNDED_RECTANGLE, 0.65, 0.55, 0.10, 0.85, EMERALD, name="!!accent_stripe")
    b16 = _add_shape(s16, MSO_SHAPE.ROUNDED_RECTANGLE, 0.90, 0.55, 2.75, 0.34, NAVY_CARD, line_color=EMERALD, line_pt=1.0, name="!!section_badge")
    bp16 = b16.text_frame.paragraphs[0]
    bp16.alignment = PP_ALIGN.CENTER
    br16 = bp16.add_run()
    br16.text = "08 · KẾT LUẬN & PHÁT TRIỂN"
    br16.font.name = FONT_MAIN
    br16.font.size = Pt(10)
    br16.font.bold = True
    br16.font.color.rgb = EMERALD

    _add_text(s16, 0.90, 0.92, 11.5, 0.55, "Tổng kết & Hướng phát triển StudyAI", font_size=26, bold=True, color=WHITE, name="!!slide_title")

    # 2 thẻ kết luận & hướng phát triển (Morph từ card_1 & card_2)
    _add_shape(s16, MSO_SHAPE.ROUNDED_RECTANGLE, 0.65, 1.72, 5.85, 3.35, NAVY_CARD, line_color=EMERALD, line_pt=1.2, name="!!card_1")
    _add_text(s16, 0.90, 1.88, 5.35, 0.38, "✅  Kết quả đạt được", font_size=15.5, bold=True, color=EMERALD)
    _add_bullets(
        s16, 0.90, 2.34, 5.35, 2.55,
        [
            ("Quy trình UCD đầy đủ:", "Khảo sát 6 nền tảng, 5 Persona, 2 vòng Figma (12 → 10 màn) & khảo sát 20 người dùng (4.38–4.69/5)."),
            ("Ứng dụng chạy thực tế:", "Giao diện chuẩn Figma + Chatbot cố định kiểu Antigravity + nút (+) gom Flashcards, Quiz & 3 chế độ gia sư."),
            ("Thực nghiệm định lượng:", "5 bộ tài liệu song ngữ, 50 truy vấn RAG, 16 Quiz, 14 bộ Flashcards, tự động lưu CSV/JSON."),
        ],
        font_size=12, text_color=WHITE, accent_color=RGBColor(0x6E, 0xE7, 0xB7), space_after=9,
    )

    _add_shape(s16, MSO_SHAPE.ROUNDED_RECTANGLE, 6.83, 1.72, 5.85, 3.35, NAVY_CARD, line_color=INDIGO, line_pt=1.2, name="!!card_2")
    _add_text(s16, 7.08, 1.88, 5.35, 0.38, "🚀  Hướng phát triển tiếp theo", font_size=15.5, bold=True, color=RGBColor(0xA5, 0xB4, 0xFC))
    _add_bullets(
        s16, 7.08, 2.34, 5.35, 2.55,
        [
            ("Hội thoại giọng nói (Voice):", "Tích hợp Speech-to-Text (Whisper) & Text-to-Speech tiếng Việt đồng bộ bản Figma."),
            ("OCR & Embedding đa ngôn ngữ:", "Đọc PDF ảnh scan và dùng mô hình BGE-M3 cục bộ để hỏi chéo Việt–Anh chính xác offline."),
            ("Cá nhân hóa dài hạn:", "Lưu tài khoản SQLite, biểu đồ tiến độ trực tiếp, thuật toán SM-2 và Responsive Mobile + Dark Mode."),
        ],
        font_size=12, text_color=WHITE, accent_color=RGBColor(0xC7, 0xD2, 0xFE), space_after=9,
    )

    # Khối Cảm ơn dưới cùng (Morph hero_stage)
    _add_shape(s16, MSO_SHAPE.ROUNDED_RECTANGLE, 0.65, 5.32, 12.03, 1.48, NAVY_SOFT, line_color=INDIGO, line_pt=1.3, name="!!hero_stage")
    _add_text(s16, 0.90, 5.48, 11.5, 0.55, "TRÂN TRỌNG CẢM ƠN THẦY VÀ CÁC BẠN ĐÃ LẮNG NGHE!", font_size=20, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    _add_text(s16, 0.90, 6.08, 11.5, 0.45, "Sinh viên: NGÔ BÁ ĐẠT (4651050053 · CNTT K46D)   |   Sẵn sàng Demo trực tiếp tại http://localhost:8501", font_size=12.5, color=RGBColor(0xA5, 0xB4, 0xFC), align=PP_ALIGN.CENTER)

    _set_notes(s16, "Tóm lại, đề tài StudyAI đã hoàn thành trọn vẹn từ khảo sát, thiết kế 2 vòng Figma, khảo sát người dùng đến cài đặt ứng dụng RAG chạy thực tế và thực nghiệm định lượng. Em xin trân trọng cảm ơn Thầy và các bạn đã lắng nghe, và em xin phép mời Thầy xem phần Demo trực tiếp ứng dụng ạ!")

    try:
        prs.save(OUT_PPTX)
        return OUT_PPTX
    except PermissionError:
        alt = OUT_PPTX.with_name(OUT_PPTX.stem + "_v2.pptx")
        prs.save(alt)
        return alt


if __name__ == "__main__":
    out = build_presentation()
    print(f"PPTX CREATED: {out} ({out.stat().st_size:,} bytes)")
