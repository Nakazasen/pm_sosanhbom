"""
Generate concise 1-slide Japanese-standard corporate report PowerPoint files for SSBOM (v1.1.4).
Produces two files (each strictly 1 slide, '一枚もの' executive summary):
1. Bao_Cao_SSBOM_Manager_VI.pptx (Vietnamese - Font: Times New Roman, all text >= 12pt)
2. Bao_Cao_SSBOM_Manager_JA.pptx (Japanese   - Font: Meiryo UI, all text >= 12pt)
"""

from pathlib import Path
from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt


ROOT_DIR = Path(__file__).resolve().parent.parent
IMG_DIR = ROOT_DIR / "docs" / "images"
LOGO_PATH = ROOT_DIR / "assets" / "kyocera_logo.png"

# Restrained Japanese Corporate Color Palette (Kyocera Industrial Report Style)
C_WHITE = RGBColor(255, 255, 255)
C_BG_SUBTLE = RGBColor(248, 250, 252)      # #F8FAFC
C_BG_LEAD = RGBColor(241, 245, 249)        # #F1F5F9
C_NAVY_DARK = RGBColor(24, 52, 94)         # #18345E - Primary header banner
C_NAVY_CARD = RGBColor(30, 58, 104)        # #1E3A68 - Section/Table header
C_SLATE_BEFORE = RGBColor(71, 85, 105)     # #475569 - "Before" muted slate
C_TEAL_AFTER = RGBColor(15, 98, 146)       # #0F6292 - "After" industrial blue-teal
C_GREEN_OK = RGBColor(22, 101, 52)         # #166534 - Positive result / OK badge
C_RED_ACCENT = RGBColor(185, 28, 28)       # #B91C1C - Subtle Kyocera dark red accent
C_BURST_FILL = RGBColor(254, 242, 242)     # #FEF2F2 - Soft warm fill for explosion badge
C_BURST_INNER = RGBColor(254, 226, 226)    # #FEE2E2 - Inner explosion accent
C_BORDER = RGBColor(203, 213, 225)         # #CBD5E1 - Crisp 1pt border
C_BORDER_DARK = RGBColor(148, 163, 184)    # #94A3B8
C_TEXT_DARK = RGBColor(15, 23, 42)         # #0F172A - Primary dark ink
C_TEXT_MUTED = RGBColor(51, 65, 85)        # #334155 - Secondary dark slate
C_ROW_ALT = RGBColor(241, 245, 249)        # #F1F5F9 - Table alternating row
C_STEP_BG = RGBColor(239, 246, 255)        # #EFF6FF - Light step box fill


def set_xml_font_family(rPr_or_defRPr, font_name: str) -> None:
    """Force latin, ea (East Asian), and cs (Complex Script) typeface on an XML rPr/defRPr element."""
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rPr_or_defRPr.find(qn(tag))
        if el is not None:
            rPr_or_defRPr.remove(el)
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = OxmlElement(tag)
        el.set("typeface", font_name)
        rPr_or_defRPr.append(el)


def configure_master_fonts(prs: Presentation, font_name: str) -> None:
    """Configure slide master font scheme and default text styles so no fallback font or <12pt exists."""
    master = prs.slide_master
    for part in master.part.rels.values():
        if "theme" in part.reltype:
            theme_el = etree.fromstring(part.target_part.blob)
            for typeface_node in theme_el.xpath(".//*[@typeface]"):
                typeface_node.set("typeface", font_name)
            part.target_part._blob = etree.tostring(
                theme_el, xml_declaration=True, encoding="UTF-8", standalone="yes"
            )

    tx_styles = master.element.find(qn("p:txStyles"))
    if tx_styles is not None:
        for def_rpr in tx_styles.iter(qn("a:defRPr")):
            sz = def_rpr.get("sz")
            if sz is None or int(sz) < 1200:
                def_rpr.set("sz", "1200")
            set_xml_font_family(def_rpr, font_name)


def style_run(
    run,
    font_name: str,
    size_pt: float,
    bold: bool = False,
    color: RGBColor = C_TEXT_DARK,
) -> None:
    """Apply strict font family (including East Asian XML tags) and >=12pt size to a run."""
    if size_pt < 12.0:
        raise ValueError(f"Font size {size_pt}pt violates minimum 12pt rule!")
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    set_xml_font_family(rPr, font_name)


def add_blank_slide(prs: Presentation):
    """Add a clean blank slide with zero inherited placeholders."""
    blank_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank_layout)
    for shp in list(slide.shapes):
        sp = shp._element
        sp.getparent().remove(sp)
    return slide


def add_box(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    fill_color: RGBColor = C_WHITE,
    border_color: RGBColor | None = C_BORDER,
    border_pt: float = 1.0,
    shape_type=MSO_SHAPE.RECTANGLE,
):
    """Add a styled geometric shape in inches."""
    shp = slide.shapes.add_shape(
        shape_type,
        Inches(left),
        Inches(top),
        Inches(width),
        Inches(height),
    )
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill_color
    if border_color is not None and border_pt > 0:
        shp.line.color.rgb = border_color
        shp.line.width = Pt(border_pt)
    else:
        shp.line.fill.background()
    return shp


def add_text_box(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    lines: list[str],
    font_name: str,
    size_pt: float = 12.0,
    bold: bool = False,
    color: RGBColor = C_TEXT_DARK,
    align=PP_ALIGN.LEFT,
    valign=MSO_ANCHOR.TOP,
    line_spacing: float = 1.12,
    space_after_pt: float = 3.0,
    margin_in: tuple[float, float, float, float] = (0.06, 0.04, 0.06, 0.04),
):
    """Add a text box with multiple paragraphs, all strictly >=12pt."""
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(margin_in[0])
    tf.margin_top = Inches(margin_in[1])
    tf.margin_right = Inches(margin_in[2])
    tf.margin_bottom = Inches(margin_in[3])

    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        p.space_after = Pt(space_after_pt if idx < len(lines) - 1 else 0)
        run = p.add_run()
        run.text = line
        style_run(run, font_name, size_pt, bold=bold, color=color)
    return tb


def add_picture_fit(
    slide,
    img_path: Path,
    box_left: float,
    box_top: float,
    box_w: float,
    box_h: float,
    draw_border: bool = True,
) -> tuple[float, float, float, float]:
    """Insert an image fitted proportionally inside a bounding box without aspect-ratio distortion."""
    with Image.open(img_path) as im:
        img_w, img_h = im.size
    scale = min(box_w / img_w, box_h / img_h)
    final_w = img_w * scale
    final_h = img_h * scale
    final_left = box_left + (box_w - final_w) / 2.0
    final_top = box_top + (box_h - final_h) / 2.0

    if draw_border:
        add_box(
            slide,
            final_left - 0.02,
            final_top - 0.02,
            final_w + 0.04,
            final_h + 0.04,
            fill_color=C_WHITE,
            border_color=C_BORDER_DARK,
            border_pt=1.0,
        )
    slide.shapes.add_picture(
        str(img_path),
        Inches(final_left),
        Inches(final_top),
        width=Inches(final_w),
        height=Inches(final_h),
    )
    return final_left, final_top, final_w, final_h


def add_header_and_footer(
    slide,
    title_text: str,
    subtitle_text: str,
    lead_text: str,
    footer_left: str,
    page_num: int,
    total_pages: int,
    font_name: str,
) -> None:
    """Render standardized Japanese corporate slide header, lead takeaway bar, and footer."""
    add_box(slide, 0.0, 0.0, 13.333, 0.72, fill_color=C_NAVY_DARK, border_color=None)
    add_box(slide, 0.0, 0.72, 13.333, 0.03, fill_color=C_RED_ACCENT, border_color=None)

    add_text_box(
        slide,
        left=0.30,
        top=0.04,
        width=10.90,
        height=0.38,
        lines=[title_text],
        font_name=font_name,
        size_pt=17.0,
        bold=True,
        color=C_WHITE,
        valign=MSO_ANCHOR.MIDDLE,
        margin_in=(0.02, 0.0, 0.02, 0.0),
    )
    add_text_box(
        slide,
        left=0.30,
        top=0.42,
        width=10.90,
        height=0.28,
        lines=[subtitle_text],
        font_name=font_name,
        size_pt=12.0,
        bold=False,
        color=RGBColor(226, 232, 240),
        valign=MSO_ANCHOR.MIDDLE,
        margin_in=(0.02, 0.0, 0.02, 0.0),
    )

    if LOGO_PATH.exists():
        add_box(slide, 11.35, 0.11, 1.70, 0.50, fill_color=C_WHITE, border_color=None)
        add_picture_fit(slide, LOGO_PATH, 11.43, 0.16, 1.54, 0.40, draw_border=False)

    add_box(slide, 0.30, 0.82, 12.733, 0.46, fill_color=C_BG_LEAD, border_color=C_BORDER, border_pt=1.0)
    add_box(slide, 0.30, 0.82, 0.08, 0.46, fill_color=C_TEAL_AFTER, border_color=None)
    add_text_box(
        slide,
        left=0.44,
        top=0.84,
        width=12.50,
        height=0.42,
        lines=[lead_text],
        font_name=font_name,
        size_pt=12.0,
        bold=True,
        color=C_TEXT_DARK,
        valign=MSO_ANCHOR.MIDDLE,
        line_spacing=1.05,
        margin_in=(0.04, 0.01, 0.04, 0.01),
    )

    add_box(slide, 0.30, 7.12, 12.733, 0.015, fill_color=C_BORDER, border_color=None)
    add_text_box(
        slide,
        left=0.30,
        top=7.14,
        width=9.50,
        height=0.32,
        lines=[footer_left],
        font_name=font_name,
        size_pt=12.0,
        bold=False,
        color=C_TEXT_MUTED,
        valign=MSO_ANCHOR.MIDDLE,
        margin_in=(0.0, 0.0, 0.0, 0.0),
    )
    add_text_box(
        slide,
        left=11.00,
        top=7.14,
        width=2.033,
        height=0.32,
        lines=[f"{page_num} / {total_pages}"],
        font_name=font_name,
        size_pt=12.0,
        bold=True,
        color=C_TEXT_MUTED,
        align=PP_ALIGN.RIGHT,
        valign=MSO_ANCHOR.MIDDLE,
        margin_in=(0.0, 0.0, 0.0, 0.0),
    )


def add_section_card(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    header_title: str,
    body_lines: list[str],
    font_name: str,
    header_bg: RGBColor = C_NAVY_CARD,
    body_bg: RGBColor = C_WHITE,
    body_size_pt: float = 12.0,
    header_h: float = 0.35,
    body_h: float | None = None,
    line_spacing: float = 1.10,
    space_after_pt: float = 3.0,
) -> None:
    """Draw a bordered Japanese report card with a solid header bar and clean body lines."""
    add_box(slide, left, top, width, height, fill_color=body_bg, border_color=C_BORDER, border_pt=1.0)
    add_box(slide, left, top, width, header_h, fill_color=header_bg, border_color=None)
    add_text_box(
        slide,
        left=left + 0.08,
        top=top + 0.02,
        width=width - 0.16,
        height=header_h - 0.04,
        lines=[header_title],
        font_name=font_name,
        size_pt=13.0,
        bold=True,
        color=C_WHITE,
        valign=MSO_ANCHOR.MIDDLE,
        margin_in=(0.02, 0.0, 0.02, 0.0),
    )
    if body_lines:
        tb_h = body_h if body_h is not None else (height - header_h - 0.06)
        add_text_box(
            slide,
            left=left + 0.08,
            top=top + header_h + 0.03,
            width=width - 0.16,
            height=tb_h,
            lines=body_lines,
            font_name=font_name,
            size_pt=body_size_pt,
            bold=False,
            color=C_TEXT_DARK,
            valign=MSO_ANCHOR.TOP,
            line_spacing=line_spacing,
            space_after_pt=space_after_pt,
            margin_in=(0.04, 0.02, 0.04, 0.02),
        )


def add_image_card(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    header_title: str,
    img_path: Path,
    caption: str | list[str],
    font_name: str,
    header_bg: RGBColor = C_NAVY_CARD,
) -> None:
    """Draw a structured visual card containing a header bar, aspect-fitted screenshot, and >=12pt caption."""
    header_h = 0.35
    caption_lines = [caption] if isinstance(caption, str) else caption
    caption_h = 0.44 if caption_lines else 0.06
    add_section_card(
        slide,
        left=left,
        top=top,
        width=width,
        height=height,
        header_title=header_title,
        body_lines=[],
        font_name=font_name,
        header_bg=header_bg,
        body_bg=C_BG_SUBTLE,
        header_h=header_h,
    )
    img_box_top = top + header_h + 0.04
    img_box_h = height - header_h - caption_h - 0.12
    final_left, final_top, final_w, final_h = add_picture_fit(
        slide,
        img_path=img_path,
        box_left=left + 0.10,
        box_top=img_box_top,
        box_w=width - 0.20,
        box_h=img_box_h,
        draw_border=True,
    )
    if caption_lines:
        add_text_box(
            slide,
            left=left + 0.08,
            top=final_top + final_h + 0.06,
            width=width - 0.16,
            height=caption_h,
            lines=caption_lines,
            font_name=font_name,
            size_pt=12.0,
            bold=False,
            color=C_TEXT_MUTED,
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.TOP,
            line_spacing=1.04,
            space_after_pt=1.0,
            margin_in=(0.02, 0.0, 0.02, 0.0),
        )


def add_styled_table(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    col_widths: list[float],
    headers: list[str],
    rows: list[list[str]],
    font_name: str,
    font_size_pt: float = 12.0,
    highlight_last_col: bool = True,
):
    """Create a clean corporate table with explicit >=12pt fonts on all cells."""
    total_rows = 1 + len(rows)
    total_cols = len(headers)
    table_shape = slide.shapes.add_table(
        total_rows,
        total_cols,
        Inches(left),
        Inches(top),
        Inches(width),
        Inches(height),
    )
    table = table_shape.table
    for c_idx, w in enumerate(col_widths):
        table.columns[c_idx].width = Inches(w)

    row_h = height / total_rows
    for r_idx in range(total_rows):
        table.rows[r_idx].height = Inches(row_h)

    for c_idx, h_text in enumerate(headers):
        cell = table.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = C_NAVY_CARD
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Inches(0.04)
        cell.margin_right = Inches(0.04)
        cell.margin_top = Inches(0.01)
        cell.margin_bottom = Inches(0.01)
        cell.text_frame.word_wrap = True
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER if c_idx > 0 else PP_ALIGN.LEFT
        run = p.add_run()
        run.text = h_text
        style_run(run, font_name, font_size_pt, bold=True, color=C_WHITE)

    for r_idx, r_data in enumerate(rows):
        row_bg = C_WHITE if r_idx % 2 == 0 else C_ROW_ALT
        for c_idx, val in enumerate(r_data):
            cell = table.cell(r_idx + 1, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = row_bg
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.02)
            cell.margin_right = Inches(0.02)
            cell.margin_top = Inches(0.01)
            cell.margin_bottom = Inches(0.01)
            cell.text_frame.word_wrap = True
            lines = val.split("\n")
            for p_idx, line in enumerate(lines):
                p = cell.text_frame.paragraphs[0] if p_idx == 0 else cell.text_frame.add_paragraph()
                p.alignment = PP_ALIGN.LEFT
                p.line_spacing = 1.02
                p.space_after = Pt(0)
                run = p.add_run()
                run.text = line
                is_bold = (c_idx == 0) or (highlight_last_col and c_idx == total_cols - 1)
                txt_color = C_TEAL_AFTER if (highlight_last_col and c_idx == total_cols - 1) else C_TEXT_DARK
                style_run(run, font_name, font_size_pt, bold=is_bold, color=txt_color)

    return table_shape


def add_step_flow_row(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    steps: list[tuple[str, str]],
    font_name: str,
    box_fill: RGBColor = C_STEP_BG,
    header_fill: RGBColor = C_TEAL_AFTER,
) -> None:
    """Draw a horizontal sequence of step boxes connected by right-arrow shapes."""
    n = len(steps)
    arrow_w = 0.12
    gap = 0.02
    total_arrows_w = (n - 1) * (arrow_w + 2 * gap)
    box_w = (width - total_arrows_w) / n

    cur_x = left
    for i, (st_title, st_desc) in enumerate(steps):
        add_box(slide, cur_x, top, box_w, height, fill_color=box_fill, border_color=header_fill, border_pt=1.0)
        add_box(slide, cur_x, top, box_w, 0.32, fill_color=header_fill, border_color=None)
        add_text_box(
            slide,
            left=cur_x + 0.02,
            top=top + 0.01,
            width=box_w - 0.04,
            height=0.30,
            lines=[st_title],
            font_name=font_name,
            size_pt=12.0,
            bold=True,
            color=C_WHITE,
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.MIDDLE,
            margin_in=(0.01, 0.0, 0.01, 0.0),
        )
        add_text_box(
            slide,
            left=cur_x + 0.02,
            top=top + 0.34,
            width=box_w - 0.04,
            height=height - 0.36,
            lines=[st_desc],
            font_name=font_name,
            size_pt=12.0,
            bold=False,
            color=C_TEXT_DARK,
            align=PP_ALIGN.LEFT,
            valign=MSO_ANCHOR.MIDDLE,
            line_spacing=1.05,
            margin_in=(0.01, 0.02, 0.01, 0.02),
        )
        cur_x += box_w
        if i < n - 1:
            cur_x += gap
            add_box(
                slide,
                cur_x,
                top + height / 2.0 - 0.11,
                arrow_w,
                0.22,
                fill_color=header_fill,
                border_color=None,
                shape_type=MSO_SHAPE.RIGHT_ARROW,
            )
            cur_x += arrow_w + gap


def add_explosion_badge(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    lines: list[str],
    font_name: str,
) -> None:
    """Draw a Japanese Kaizen-style explosion/starburst callout highlighting BOM comparison time reduction."""
    # Outer explosion shape
    burst = add_box(
        slide,
        left=left,
        top=top,
        width=width,
        height=height,
        fill_color=C_RED_ACCENT,
        border_color=C_RED_ACCENT,
        border_pt=1.0,
        shape_type=MSO_SHAPE.EXPLOSION2,
    )
    burst.Name = "Explosion_Time_Reduction"
    # Inner soft cream oval so text is 100% legible and never crosses the jagged explosion spikes
    pad_x = 0.15
    pad_y = 0.18
    add_box(
        slide,
        left=left + pad_x,
        top=top + pad_y,
        width=width - 2 * pad_x,
        height=height - 2 * pad_y,
        fill_color=C_BURST_FILL,
        border_color=C_RED_ACCENT,
        border_pt=1.0,
        shape_type=MSO_SHAPE.OVAL,
    )
    add_text_box(
        slide,
        left=left + pad_x + 0.02,
        top=top + pad_y + 0.04,
        width=width - 2 * pad_x - 0.04,
        height=height - 2 * pad_y - 0.08,
        lines=lines,
        font_name=font_name,
        size_pt=12.0,
        bold=True,
        color=C_RED_ACCENT,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
        line_spacing=1.04,
        space_after_pt=1.0,
        margin_in=(0.01, 0.01, 0.01, 0.01),
    )


def build_deck(lang: str, font_name: str, out_path: Path) -> None:
    """Build the 1-slide Japanese-standard report deck in the specified language and font."""
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    configure_master_fonts(prs, font_name)

    total_pages = 1
    rep_img_dir = IMG_DIR / "report_v114"

    if lang == "vi":
        footer_left = "KYOCERA | Phòng Phát Triển Hệ Thống Chế Tạo"
        sub_common = "Phòng Phát Triển Hệ Thống Chế Tạo | Bùi Đức Vinh (TVN183660) | v1.1.4"

        s1 = add_blank_slide(prs)
        add_header_and_footer(
            s1,
            title_text="BÁO CÁO PHẦN MỀM SO SÁNH BOM TỰ ĐỘNG (SSBOM v1.1.4)",
            subtitle_text=sub_common,
            lead_text="Mục tiêu: Thay thế Excel VBA cũ (chỉ so sánh tệp có sẵn, không tự tải) bằng Python SSBOM tải PLM/R3, đa luồng;\ntriển khai ngang phòng ban sản xuất (MCC, QC, PQC) & xưởng KDTCN/KDC.",
            footer_left=footer_left,
            page_num=1,
            total_pages=total_pages,
            font_name=font_name,
        )
        add_section_card(
            s1,
            left=0.30,
            top=1.36,
            width=6.20,
            height=2.44,
            header_title="1. Hiện trạng trước áp dụng (Hạn chế của Excel VBA cũ)",
            body_lines=[
                "1. VBA cũ không tự tải: Không thể kết nối tự động với PLM (TC14);\nphụ trách phải tự tải PLM, R3 và lọc tay cấp con.",
                "2. Nhập dữ liệu tuần tự: Phụ trách phải chờ nhau chép CTTT vào\nfile Excel tổng hợp, xử lý tuần tự dễ bị treo máy.",
                "3. Đổi BOM tốn công: Phải xuất và chép lại giải\nthích tay, dễ sót lỗi và lãng phí thời gian.",
                "4. Khó theo dõi: Phải mở từng tệp thành viên,\ngộp báo cáo thủ công dễ gây chậm trễ tiến độ.",
            ],
            font_name=font_name,
            header_bg=C_SLATE_BEFORE,
            body_size_pt=12.0,
            line_spacing=1.05,
            space_after_pt=2.0,
        )
        add_section_card(
            s1,
            left=0.30,
            top=3.88,
            width=6.20,
            height=3.14,
            header_title="2. Lưu trình vận hành tự động 4 bước (SSBOM v1.1.4)",
            body_lines=[
                "Tách biệt Quản lý (điều hành) và Thành viên (nhập liệu, tự so sánh):",
            ],
            font_name=font_name,
            header_bg=C_NAVY_CARD,
            body_size_pt=12.0,
            body_h=0.28,
        )
        add_step_flow_row(
            s1,
            left=0.38,
            top=4.58,
            width=6.04,
            height=2.36,
            steps=[
                ("Bước 1", "Nhận diện model,\ntách tệp riêng cho\ntừng công đoạn."),
                ("Bước 2", "Tự tải PLM TC24,\nSAP R3 và lọc sạch\nlinh kiện cấp con."),
                ("Bước 3", "Nhập song song,\ntự so sánh chéo,\nbáo cáo tiến độ."),
                ("Bước 4", "Tự gộp BOM,\nkế thừa giải trình,\ngửi email ngay."),
            ],
            font_name=font_name,
        )
        add_image_card(
            s1,
            left=6.63,
            top=1.36,
            width=6.40,
            height=3.24,
            header_title="3. Giao diện sử dụng thực tế (VD: BOM Iris2024: 110C3M3AK0)",
            img_path=rep_img_dir / "vi_s1_leader.png",
            caption=[
                "Quản lý 4 bước, khôi phục dự án; vận hành đa luồng độc lập với Excel.",
                "Triển khai ngang: Xưởng KDTCN/KDC và các bộ phận MCC, QC, PQC.",
            ],
            font_name=font_name,
            header_bg=C_TEAL_AFTER,
        )
        add_section_card(
            s1,
            left=6.63,
            top=4.68,
            width=6.40,
            height=2.34,
            header_title="4. Tính năng & hiệu quả đạt được sau khi áp dụng",
            body_lines=[],
            font_name=font_name,
            header_bg=C_GREEN_OK,
        )
        add_styled_table(
            s1,
            left=6.71,
            top=5.07,
            width=4.56,
            height=1.83,
            col_widths=[1.16, 1.70, 1.70],
            headers=["Nghiệp vụ", "Excel VBA cũ", "Python SSBOM"],
            rows=[
                ["Tải PLM, R3", "Không tự tải,\nlọc tay cấp con", "Tự động tải &\nlọc sạch 100%"],
                ["Nhập CTTT", "Chờ nhập tuần tự\n1 tệp chung", "Tách tệp riêng,\nnhập song song"],
                ["Cập nhật BOM", "Dò tìm & chép lại\ngiải thích tay", "Tự động kế thừa\ngiải thích 100%"],
                ["Gộp & Báo cáo", "Mở từng tệp &\ngộp thủ công", "Tự động gộp &\ngửi email ngay"],
            ],
            font_name=font_name,
            font_size_pt=12.0,
        )
        add_explosion_badge(
            s1,
            left=11.35,
            top=5.07,
            width=1.60,
            height=1.83,
            lines=[
                "Rút ngắn",
                "thời gian",
                "so sánh!",
            ],
            font_name=font_name,
        )

    else:
        footer_left = "KYOCERA | 製造システム開発課"
        sub_common = "製造システム開発課 | 作成者: Bùi Đức Vinh (TVN183660) | バージョン: v1.1.4"

        s1 = add_blank_slide(prs)
        add_header_and_footer(
            s1,
            title_text="自動BOM照合システム 報告書 (SSBOM v1.1.4)",
            subtitle_text=sub_common,
            lead_text="目的: 取得済データ照合のみで自動取得不可の旧Excel VBAを刷新し、PLM・SAP R3直接取得と他部門展開に対応したPython自動照合へ移行。",
            footer_left=footer_left,
            page_num=1,
            total_pages=total_pages,
            font_name=font_name,
        )
        add_section_card(
            s1,
            left=0.30,
            top=1.36,
            width=6.20,
            height=2.44,
            header_title="1. 導入前の課題 (旧Excel VBAの機能限界と手作業運用)",
            body_lines=[
                "1. 旧VBAはデータ自動取得不可: 取得済データ照合のみ対応し、\nPLM・SAP R3出力や不要階層の除外は全て手作業で多大な時間を消費。",
                "2. 順次入力による待機の発生: 担当者が1つのExcelファイルへ\n順番にCTTTを転記するため、作業待ちやファイルの競合が発生。",
                "3. BOM改訂時の再作業負担: 設計変更時の再出力や差異説明の引き継ぎ・\n再転記を手作業で行うため、確認漏れや工数重複のリスクが存在。",
                "4. 進捗把握と手動集計の手間: 各担当のファイルを個別に開いて確認し、\nリーダーが手作業で統合・集計を行うため集計遅延のリスクが存在。",
            ],
            font_name=font_name,
            header_bg=C_SLATE_BEFORE,
            body_size_pt=12.0,
            line_spacing=1.05,
            space_after_pt=2.0,
        )
        add_section_card(
            s1,
            left=0.30,
            top=3.88,
            width=6.20,
            height=3.14,
            header_title="2. Pythonによる4ステップ自動業務フロー (SSBOM v1.1.4)",
            body_lines=[
                "業務を全自動化し、管理統括と工程別の並行入力を完全分離:",
            ],
            font_name=font_name,
            header_bg=C_NAVY_CARD,
            body_size_pt=12.0,
            body_h=0.28,
        )
        add_step_flow_row(
            s1,
            left=0.38,
            top=4.58,
            width=6.04,
            height=2.36,
            steps=[
                ("ステップ1", "機種を自動判別\n工程別ファイル\n自動分割・生成"),
                ("ステップ2", "PLM・SAP R3\n直接データ取得\n不要子階層除外"),
                ("ステップ3", "工程別並行入力\nクロス自動照合\n進捗を一括共有"),
                ("ステップ4", "全工程を統合し\n説明を自動継承\nメール自動送信"),
            ],
            font_name=font_name,
        )
        add_image_card(
            s1,
            left=6.63,
            top=1.36,
            width=6.40,
            height=3.24,
            header_title="3. システム画面イメージ (Iris2024: 110C3M3AK0) と優位性",
            img_path=rep_img_dir / "ja_s1_leader.png",
            caption=[
                "4ステップ一元管理・作業再開、マルチスレッドでExcel停止を解消。",
                "他部門展開: 製造関連 (MCC・QC・PQC)、KDTCN石龍工場・KDCへ順次展開中。",
            ],
            font_name=font_name,
            header_bg=C_TEAL_AFTER,
        )
        add_section_card(
            s1,
            left=6.63,
            top=4.68,
            width=6.40,
            height=2.34,
            header_title="4. 導入後の改善効果と機能優位性",
            body_lines=[],
            font_name=font_name,
            header_bg=C_GREEN_OK,
        )
        add_styled_table(
            s1,
            left=6.71,
            top=5.07,
            width=4.56,
            height=1.83,
            col_widths=[1.16, 1.70, 1.70],
            headers=["対象業務", "旧Excel VBA", "Python新ソフト"],
            rows=[
                ["PLM・R3取得", "手作業で取得・\n不要子階層を除外", "直接自動取得・\n不要子階層を除外"],
                ["CTTT入力", "1ファイルへ\n順次に手動転記", "工程別ファイル\n並行入力・照合"],
                ["BOM改訂更新", "手作業で差異確認\n過去説明の転記", "差分を自動検出\n説明を自動継承"],
                ["集計・報告", "ファイル個別確認\n手作業で統合集計", "全工程を自動統合\nメール自動送信"],
            ],
            font_name=font_name,
            font_size_pt=12.0,
        )
        add_explosion_badge(
            s1,
            left=11.35,
            top=5.07,
            width=1.60,
            height=1.83,
            lines=[
                "1BOMの",
                "照合時間を",
                "大幅短縮!",
            ],
            font_name=font_name,
        )

    try:
        prs.save(str(out_path))
        print(f"Generated {out_path} ({len(prs.slides)} slide, font='{font_name}')")
    except PermissionError:
        alt_path = out_path.with_name(f"{out_path.stem}_Moi{out_path.suffix}")
        prs.save(str(alt_path))
        print(
            f"WARNING: {out_path.name} is currently open in PowerPoint! "
            f"Saved updated version to {alt_path}"
        )


def export_slide_preview(pptx_path: Path, png_path: Path) -> None:
    """Export slide 1 of PPTX to high-resolution PNG preview using PowerPoint COM if available."""
    try:
        import win32com.client
        ppt = win32com.client.Dispatch("PowerPoint.Application")
        pres = ppt.Presentations.Open(str(pptx_path.resolve()), WithWindow=False)
        png_path.parent.mkdir(parents=True, exist_ok=True)
        pres.Slides(1).Export(str(png_path.resolve()), "PNG", 1920, 1080)
        pres.Close()
        ppt.Quit()
        print(f"Exported preview screenshot: {png_path} (1920x1080)")
    except Exception as exc:
        print(f"Notice: Could not export slide preview via PowerPoint COM ({exc})")


def main() -> None:
    vi_out = ROOT_DIR / "Bao_Cao_SSBOM_Manager_VI.pptx"
    ja_out = ROOT_DIR / "Bao_Cao_SSBOM_Manager_JA.pptx"
    build_deck("vi", "Times New Roman", vi_out)
    build_deck("ja", "Meiryo UI", ja_out)

    rep_img_dir = ROOT_DIR / "docs" / "images" / "report_v114"
    export_slide_preview(vi_out, rep_img_dir / "preview_VI.png")
    export_slide_preview(ja_out, rep_img_dir / "preview_JA.png")


if __name__ == "__main__":
    main()
