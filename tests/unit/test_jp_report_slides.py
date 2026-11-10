"""
Automated verification tests for the generated 1-slide Japanese-standard PowerPoint report files:
- Bao_Cao_SSBOM_Manager_VI.pptx (1 slide, Font: Times New Roman, all text >= 12pt)
- Bao_Cao_SSBOM_Manager_JA.pptx (1 slide, Font: Meiryo UI, all text >= 12pt)
"""

from io import BytesIO
from pathlib import Path
import pytest
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.oxml.ns import qn


ROOT_DIR = Path(__file__).resolve().parent.parent.parent
VI_PPTX = ROOT_DIR / "Bao_Cao_SSBOM_Manager_VI.pptx"
JA_PPTX = ROOT_DIR / "Bao_Cao_SSBOM_Manager_JA.pptx"

BANNED_CHARS = ("—", "–", "■", "⚠", "★", "✔", "🚀", "💡", "•", "➔")
BANNED_TERMS = (
    "CS12",
    "9 phụ trách",
    "9 file",
    "9名",
    "Self-Check",
    "Q2 = OK",
    "Q2=OK",
    "O(N)",
    "Pivot Table",
    "sheet",
    "Manager",
)


def iter_all_paragraphs_and_runs(slide):
    """Yield (shape_name, paragraph, run) for all text frames and table cells on a slide."""
    for shp in slide.shapes:
        if shp.has_text_frame:
            for p in shp.text_frame.paragraphs:
                for r in p.runs:
                    if r.text.strip():
                        yield shp.name, p, r
        if shp.has_table:
            tbl = shp.table
            for r_idx in range(len(tbl.rows)):
                for c_idx in range(len(tbl.columns)):
                    cell = tbl.cell(r_idx, c_idx)
                    for p in cell.text_frame.paragraphs:
                        for r in p.runs:
                            if r.text.strip():
                                yield f"{shp.name}[{r_idx},{c_idx}]", p, r


@pytest.mark.parametrize(
    "pptx_path,expected_font",
    [
        (VI_PPTX, "Times New Roman"),
        (JA_PPTX, "Meiryo UI"),
    ],
)
def test_pptx_exists_and_single_slide_count(pptx_path: Path, expected_font: str):
    assert pptx_path.exists(), f"Missing generated PPTX: {pptx_path}"
    prs = Presentation(str(pptx_path))
    assert len(prs.slides) == 1, f"Expected strictly 1 slide per file, found {len(prs.slides)}"
    assert round(prs.slide_width.inches, 2) == 13.33
    assert round(prs.slide_height.inches, 2) == 7.50


@pytest.mark.parametrize(
    "pptx_path,expected_font",
    [
        (VI_PPTX, "Times New Roman"),
        (JA_PPTX, "Meiryo UI"),
    ],
)
def test_strict_font_family_and_min_12pt_size(pptx_path: Path, expected_font: str):
    prs = Presentation(str(pptx_path))
    run_count = 0
    for s_idx, slide in enumerate(prs.slides, start=1):
        for loc, _p, run in iter_all_paragraphs_and_runs(slide):
            run_count += 1
            assert run.font.name == expected_font, (
                f"Slide {s_idx} {loc}: expected font '{expected_font}', got '{run.font.name}' "
                f"for text '{run.text}'"
            )
            assert run.font.size is not None, (
                f"Slide {s_idx} {loc}: font.size is None for text '{run.text}'"
            )
            pt_val = run.font.size.pt
            assert pt_val >= 12.0, (
                f"Slide {s_idx} {loc}: font size {pt_val}pt < 12pt for text '{run.text}'"
            )
            rPr = run._r.find(qn("a:rPr"))
            assert rPr is not None, f"Slide {s_idx} {loc}: missing a:rPr"
            for tag in ("a:latin", "a:ea", "a:cs"):
                node = rPr.find(qn(tag))
                assert node is not None and node.get("typeface") == expected_font, (
                    f"Slide {s_idx} {loc}: missing or wrong {tag} typeface on '{run.text}'"
                )
    assert run_count >= 25


@pytest.mark.parametrize("pptx_path", [VI_PPTX, JA_PPTX])
def test_visual_elements_and_explosion_icon(pptx_path: Path):
    prs = Presentation(str(pptx_path))
    slide = prs.slides[0]
    pics = [s for s in slide.shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE]
    tables = [s for s in slide.shapes if s.has_table]
    explosions = [
        s for s in slide.shapes
        if s.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE
        and s.auto_shape_type in (MSO_SHAPE.EXPLOSION1, MSO_SHAPE.EXPLOSION2)
    ]
    assert len(pics) >= 2 and len(tables) >= 1
    assert len(explosions) == 1, "Slide must contain 1 explosion icon highlighting BOM comparison time reduction"
    for pic in pics:
        with Image.open(BytesIO(pic.image.blob)) as im:
            nat_w, nat_h = im.size
        nat_ratio = nat_w / nat_h
        box_ratio = pic.width.inches / pic.height.inches
        assert abs(nat_ratio - box_ratio) / nat_ratio < 0.02

    # Verify explosion badge text lines remain concise (<=10 chars) to prevent clipping inner oval
    for shp in slide.shapes:
        if shp.has_text_frame and any(kw in shp.text_frame.text for kw in ("Rút ngắn", "大幅短縮")):
            for p in shp.text_frame.paragraphs:
                for line in p.text.split("\n"):
                    line_str = line.strip()
                    if line_str:
                        assert len(line_str) <= 10, (
                            f"Explosion badge line too long ({len(line_str)} chars), risks clipping oval: '{line_str}'"
                        )


@pytest.mark.parametrize("pptx_path", [VI_PPTX, JA_PPTX])
def test_no_banned_terms_or_english_jargon(pptx_path: Path):
    prs = Presentation(str(pptx_path))
    slide = prs.slides[0]
    slide_texts = []
    for loc, _p, run in iter_all_paragraphs_and_runs(slide):
        txt = run.text
        slide_texts.append(txt)
        for ch in BANNED_CHARS:
            assert ch not in txt, f"{loc} contains banned symbol '{ch}' in '{txt}'"
        for term in BANNED_TERMS:
            assert term.lower() not in txt.lower(), f"{loc} contains banned term '{term}' in '{txt}'"
    full_slide_str = " ".join(slide_texts)
    assert len(full_slide_str) < 1800


@pytest.mark.parametrize("pptx_path", [VI_PPTX, JA_PPTX])
def test_shapes_within_slide_bounds(pptx_path: Path):
    prs = Presentation(str(pptx_path))
    max_w = prs.slide_width.inches + 0.02
    max_h = prs.slide_height.inches + 0.02
    slide = prs.slides[0]
    for shp in slide.shapes:
        left = shp.left.inches
        top = shp.top.inches
        right = left + shp.width.inches
        bottom = top + shp.height.inches
        assert left >= -0.02 and top >= -0.02
        assert right <= max_w and bottom <= max_h


def test_department_name_and_page_number():
    """Verify VI and JA decks use 'Phòng Phát Triển Hệ Thống Chế Tạo' / '製造システム開発課', 'Iris2024', 'Excel VBA', and '1 / 1'."""
    prs_vi = Presentation(str(VI_PPTX))
    prs_ja = Presentation(str(JA_PPTX))

    txt_vi = " ".join(r.text for _, _, r in iter_all_paragraphs_and_runs(prs_vi.slides[0]))
    assert "Phòng Phát Triển Hệ Thống Chế Tạo" in txt_vi
    assert "Cơ khí 3" not in txt_vi
    assert "Iris2024" in txt_vi
    assert "Virgo" not in txt_vi
    assert "Excel VBA" in txt_vi
    assert "bảng tính" not in txt_vi
    assert "1 / 1" in txt_vi

    txt_ja = " ".join(r.text for _, _, r in iter_all_paragraphs_and_runs(prs_ja.slides[0]))
    assert "製造システム開発課" in txt_ja
    assert "機械3課" not in txt_ja
    assert "Iris2024" in txt_ja
    assert "Virgo" not in txt_ja
    assert "Excel VBA" in txt_ja
    assert "1 / 1" in txt_ja


def test_management_questions_and_comparison_clarity():
    """Verify that both VI and JA decks naturally answer the 3 management questions and feature clear comparison tables."""
    prs_vi = Presentation(str(VI_PPTX))
    prs_ja = Presentation(str(JA_PPTX))

    txt_vi = " ".join(r.text for _, _, r in iter_all_paragraphs_and_runs(prs_vi.slides[0]))
    # (1) Old Excel VBA cannot auto-download PLM/SAP R3 (only compares existing files)
    assert "chỉ so sánh tệp có sẵn" in txt_vi
    assert "không tự tải" in txt_vi
    # (2) New Python software business flow & multi-thread superiority
    assert "Python" in txt_vi
    assert "đa luồng" in txt_vi
    assert "Bước 1" in txt_vi and "Bước 4" in txt_vi
    # (3) Multi-department & production-site expansion (MCC, QC, PQC, Shilong KDTCN, KDC)
    assert "phòng ban" in txt_vi
    assert "MCC" in txt_vi
    assert "QC" in txt_vi
    assert "PQC" in txt_vi
    assert "KDTCN" in txt_vi
    assert "KDC" in txt_vi
    # (4) Clear comparison table in Section 4 & Explosion badge
    assert "Excel VBA cũ" in txt_vi
    assert "Python SSBOM" in txt_vi
    assert "Rút ngắn" in txt_vi

    txt_ja = " ".join(r.text for _, _, r in iter_all_paragraphs_and_runs(prs_ja.slides[0]))
    # (1) Old Excel VBA cannot auto-download PLM/SAP R3
    assert "自動取得不可" in txt_ja
    assert "取得済データ照合のみ" in txt_ja
    # (2) New Python software business flow & multi-thread superiority
    assert "Python" in txt_ja
    assert "マルチスレッド" in txt_ja
    assert "ステップ1" in txt_ja and "ステップ4" in txt_ja
    # (3) Multi-department & production-site expansion (MCC, QC, PQC, Shilong KDTCN, KDC)
    assert "他部門" in txt_ja
    assert "MCC" in txt_ja
    assert "QC" in txt_ja
    assert "PQC" in txt_ja
    assert "KDTCN" in txt_ja
    assert "KDC" in txt_ja
    # (4) Clear comparison table in Section 4 & Explosion badge
    assert "旧Excel VBA" in txt_ja
    assert "Python新ソフト" in txt_ja
    assert "大幅短縮" in txt_ja


@pytest.mark.parametrize("pptx_path", [VI_PPTX, JA_PPTX])
def test_no_textbox_or_table_overlaps(pptx_path: Path):
    """Verify that no distinct text boxes or tables unintentionally overlap each other."""
    prs = Presentation(str(pptx_path))
    slide = prs.slides[0]
    shapes = list(slide.shapes)
    for i, s1 in enumerate(shapes):
        b1 = (s1.left.inches, s1.top.inches, s1.left.inches + s1.width.inches, s1.top.inches + s1.height.inches)
        for j, s2 in enumerate(shapes):
            if i >= j:
                continue
            b2 = (s2.left.inches, s2.top.inches, s2.left.inches + s2.width.inches, s2.top.inches + s2.height.inches)
            ix1, iy1 = max(b1[0], b2[0]), max(b1[1], b2[1])
            ix2, iy2 = min(b1[2], b2[2]), min(b1[3], b2[3])
            # Check if there is an overlapping area larger than a slight boundary touch (0.05 in)
            if ix1 < ix2 - 0.05 and iy1 < iy2 - 0.05:
                t1 = s1.has_text_frame and s1.text_frame.text.strip()
                t2 = s2.has_text_frame and s2.text_frame.text.strip()
                # Exclude the explosion badge inner oval which deliberately hosts its text box
                is_explosion_layer = (
                    "Explosion" in s1.name or "Explosion" in s2.name
                    or "Oval" in s1.name or "Oval" in s2.name
                )
                if not is_explosion_layer:
                    if (t1 and t2) or (s1.has_table and t2) or (s2.has_table and t1):
                        pytest.fail(
                            f"Unintentional overlap between shape {s1.name} and {s2.name}: "
                            f"{s1.name} bounds=({b1[0]:.2f}, {b1[1]:.2f}, {b1[2]:.2f}, {b1[3]:.2f}) vs "
                            f"{s2.name} bounds=({b2[0]:.2f}, {b2[1]:.2f}, {b2[2]:.2f}, {b2[3]:.2f})"
                        )


def test_japanese_kinsoku_shori_and_no_orphan_punctuation():
    """Verify that in the Japanese deck, no line starts with banned punctuation, small kana, or particles."""
    banned_starters = (
        "、", "。", "，", "．", "！", "？",
        "ァ", "ィ", "ゥ", "ェ", "ォ", "ッ", "ャ", "ュ", "ョ",
        "を", "が", "は", "に", "で", "と", "から",
    )
    prs_ja = Presentation(str(JA_PPTX))
    slide = prs_ja.slides[0]
    for loc, p, _r in iter_all_paragraphs_and_runs(slide):
        # Check every line (handling explicit newlines in paragraphs/cells)
        for line in p.text.split("\n"):
            line_str = line.strip()
            if not line_str:
                continue
            for starter in banned_starters:
                assert not line_str.startswith(starter), (
                    f"{loc} violates Japanese typography/kinsoku: line starts with '{starter}' in '{line_str}'"
                )


@pytest.mark.parametrize("pptx_path", [VI_PPTX, JA_PPTX])
def test_step_flow_line_balance_and_no_orphan_lines(pptx_path: Path):
    """Verify that all step flow boxes have balanced lines (>=6 chars) with no single-word orphan wraps."""
    prs = Presentation(str(pptx_path))
    slide = prs.slides[0]
    step_desc_boxes = 0
    for loc, p, _r in iter_all_paragraphs_and_runs(slide):
        if "Table" in loc or "[" in loc:
            continue  # Exclude table cells
        if "Bước" in p.text or "ステップ" in p.text or "Quản lý" in p.text or "完全分離" in p.text:
            continue  # Step headers and section intro
        if any(marker in p.text for marker in ("tách tệp", "Tự tải", "Nhập song song", "Tự gộp", "工程別ファイル", "直接データ", "並行入力", "全工程")):
            lines = [l.strip() for l in p.text.split("\n") if l.strip()]
            assert len(lines) == 3, f"{loc} expected exactly 3 lines, got {len(lines)}: {lines}"
            for line in lines:
                assert len(line) >= 6, f"{loc} line too short/orphaned: '{line}'"
                if "JA" in str(pptx_path):
                    zenkaku_len = sum(2 if ord(c) > 127 else 1 for c in line)
                    assert zenkaku_len <= 14, (
                        f"{loc} Japanese line too wide ({zenkaku_len} half-width units > 14), risks auto-wrapping: '{line}'"
                    )
                else:
                    assert len(line) <= 20, f"{loc} Vietnamese line too long ({len(line)} chars > 20), risks auto-wrapping: '{line}'"
            step_desc_boxes += 1
    assert step_desc_boxes >= 4, f"Expected at least 4 step boxes checked, found {step_desc_boxes}"


def test_table_row_headers_fit_cleanly():
    """Verify Section 4 table row headers are concise and fit without awkward wrap."""
    prs_vi = Presentation(str(VI_PPTX))
    slide_vi = prs_vi.slides[0]
    tbl_vi = [s for s in slide_vi.shapes if s.has_table][0].table
    row_0_header = tbl_vi.cell(1, 0).text_frame.text.strip()
    assert row_0_header in ("Tải PLM, R3", "Tải PLM / R3")
    for r_idx in range(1, len(tbl_vi.rows)):
        cell_txt = tbl_vi.cell(r_idx, 0).text_frame.text.strip()
        lines = cell_txt.split("\n")
        for line in lines:
            assert len(line.strip()) > 3, f"Orphaned short line in table header: '{line}'"




