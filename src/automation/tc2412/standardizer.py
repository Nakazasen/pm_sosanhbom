"""TC2412 BOM Canonical 14-Column Standardizer.

Standardizes raw 24-column Teamcenter 2412 Excel BOM exports into the canonical
14-column layout expected by downstream BOM reconciliation tools and legacy Excel macros.
Columns A-N:
  Col A (1): Home (1-based row index)
  Col B (2): Level (integer)
  Col C (3): Item Type ('Parts')
  Col D (4): Item Id (Part Number)
  Col E (5): Has Children (None)
  Col F (6): Quantity (formatted string, e.g. '1.000')
  Col G (7): 1st Parts (None)
  Col H (8): 2nd BOM Flag ('False' / 'True')
  Col I (9): Occurrence Effectivities (None)
  Col J (10): Item Revision Project List (None)
  Col K (11): Item Name (Parts Text)
  Col L (12): Notice No (ECN Notice No)
  Col M (13): Revision (e.g. '01')
  Col N (14): Item Rev Status ('Released')
"""

from __future__ import annotations

import logging
import os
import re
import zipfile
from pathlib import Path
from typing import Any, Callable, List, Optional, Sequence, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from src.core.tc24_roundtrip import (
    TC24RemovedRowsResult,
    filter_tc24_removed_rows,
    find_header_index_by_priority,
    is_tc24_row_empty,
    parse_tc24_level_int,
    resolve_tc24_level_col,
)

logger = logging.getLogger(__name__)

_TC_INTERNAL_CODE_RE = re.compile(r"^(?:CBC|CBA|MBC|MBA)_\d+(?:\s|$)", re.IGNORECASE)
_LEADING_SEQ_PREFIX_RE = re.compile(r"^\d+-")
_PID_HEADER_CANDIDATES: Tuple[str, ...] = (
    "item id",
    "part number",
    "parts no",
    "revision name",
    "name",
    "id",
)


def _part_code_match_variants(raw: Any) -> set[str]:
    """Return normalized exact tokens (and strip optional TC `1-` sequence prefix)."""
    txt = str(raw or "").strip().upper()
    if not txt:
        return set()
    variants = {txt}
    stripped = _LEADING_SEQ_PREFIX_RE.sub("", txt).strip()
    if stripped:
        variants.add(stripped)
    return variants


def validate_raw_plm_root_row(
    data_rows_14: Sequence[Sequence[Any]],
    *,
    expected_part_codes: Optional[Sequence[str] | str] = None,
    require_root_level_zero: bool = True,
) -> Tuple[bool, str]:
    """Verify row 1 of standardized 14-column PLM rows represents the true Level-0 root part."""
    if not data_rows_14:
        return False, "empty_data_rows"
    root_row = data_rows_14[0]
    root_lvl = root_row[1] if len(root_row) > 1 else None
    root_id = str(root_row[3] if len(root_row) > 3 and root_row[3] is not None else "").strip()

    if require_root_level_zero:
        parsed_lvl = parse_tc24_level_int(root_lvl)
        if parsed_lvl != 0:
            return False, f"root_level={root_lvl!r} (expected 0), root_id={root_id!r}"

    if expected_part_codes:
        exp_seq = (
            [expected_part_codes]
            if isinstance(expected_part_codes, str)
            else list(expected_part_codes)
        )
        expected_variants: set[str] = set()
        clean_expected: List[str] = []
        for item in exp_seq:
            txt = str(item or "").strip()
            if txt:
                clean_expected.append(txt)
                expected_variants.update(_part_code_match_variants(txt))
        if expected_variants:
            actual_variants = _part_code_match_variants(root_id)
            if not (actual_variants & expected_variants):
                return False, f"root_id={root_id!r} != expected={tuple(clean_expected)!r}"

    return True, ""


class InvalidPLMExportColumnsError(ValueError):
    """Raised when a raw TC24 export lacks the required KTCT_Trong 'Parts Text / Item Name' column."""
    pass

CANONICAL_14_COLUMNS: List[str] = [
    "Home",
    "Level",
    "Item Type",
    "Item Id",
    "Has Children",
    "Quantity",
    "1st Parts",
    "2nd BOM Flag",
    "Occurrence Effectivities",
    "Item Revision Project List",
    "Item Name",
    "Notice No",
    "Revision",
    "Item Rev Status",
]

CANONICAL_14_WIDTHS: dict[str, float] = {
    "A": 5.7,   # Home
    "B": 19.7,  # Level
    "C": 13.0,  # Item Type
    "D": 15.7,  # Item Id
    "E": 13.0,  # Has Children
    "F": 11.7,  # Quantity
    "G": 18.7,  # 1st Parts
    "H": 20.7,  # 2nd BOM Flag
    "I": 14.8,  # Occurrence Effectivities
    "J": 19.7,  # Item Revision Project List
    "K": 40.7,  # Item Name
    "L": 29.7,  # Notice No
    "M": 23.7,  # Revision
    "N": 26.7,  # Item Rev Status
}

THIN_SIDE = Side(style="thin", color="000000")
ALL_BORDER = Border(top=THIN_SIDE, bottom=THIN_SIDE, left=THIN_SIDE, right=THIN_SIDE)

HEADER_FONT = Font(name="MS Gothic", size=11, bold=True)
HEADER_FILL = PatternFill(fill_type="solid", start_color="C0C0C0", end_color="C0C0C0")
HEADER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=False)
DATA_FONT = Font(name="MS Gothic", size=11, bold=False)

ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=False)
ALIGN_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=False)


def _find_header_index(headers: Sequence[Any], candidates: Sequence[str], default_idx: Optional[int]) -> Optional[int]:
    """Find 0-based column index matching candidate headers in strict priority order."""
    return find_header_index_by_priority(headers, candidates, default_idx=default_idx)


def _is_canonical_14_header(headers: Sequence[Any]) -> bool:
    if len(headers) < 11:
        return False
    first_4 = [str(c or "").strip().lower() for c in headers[:4]]
    return first_4 == ["home", "level", "item type", "item id"]


def _is_tc_internal_code(val: Any) -> bool:
    if val is None:
        return False
    txt = str(val).strip()
    return bool(txt) and _TC_INTERNAL_CODE_RE.match(txt) is not None


def _is_meaningful_part_name(val: Any, reject_tc_internal_codes: bool = False) -> bool:
    if val is None:
        return False
    txt = str(val).strip()
    if not txt or txt.lower() in ("true", "false", "nan", "none"):
        return False
    if reject_tc_internal_codes and _TC_INTERNAL_CODE_RE.match(txt):
        return False
    return True


def _has_explicit_parts_text_header(headers: Sequence[Any]) -> bool:
    return _find_header_index(headers, ("parts text", "item name"), None) is not None


def _has_valid_item_names(raw_headers: Sequence[Any], data_rows: Sequence[Sequence[Any]]) -> bool:
    """Validate that transformed 14-column rows carry real Item Names (not blank/TC internal codes).

    Default 27-column Active Workspace exports lack 'Parts Text' / 'Item Name' and fall back
    to 'Description', which on Teamcenter 2412 is typically empty or populated with internal
    Teamcenter codes (`CBC_...`, `CBA_...`, `MBC_...`, `MBA_...`) mixed with sparse vendor notes.
    """
    has_explicit_pt = _has_explicit_parts_text_header(raw_headers)
    if has_explicit_pt:
        if any(len(r) > 10 and _is_meaningful_part_name(r[10]) for r in data_rows):
            return True
        # Tiny component / sub-assembly BOM (1-4 data rows) where KTCT_Trong 'Parts Text' header
        # is explicitly present in Row 1, even if Teamcenter leaves Parts Text blank on that item.
        return len(data_rows) <= 4

    non_empty = 0
    tc_internal = 0
    meaningful = 0
    for r in data_rows:
        if len(r) <= 10 or not _is_meaningful_part_name(r[10], reject_tc_internal_codes=False):
            continue
        non_empty += 1
        if _is_tc_internal_code(r[10]):
            tc_internal += 1
        else:
            meaningful += 1

    if meaningful == 0:
        return False
    if tc_internal >= 5 and non_empty > 0 and (tc_internal / non_empty) >= 0.35:
        return False
    return True


def _read_raw_plm_sample_rows(file_path: Path, max_sample_rows: int = 200) -> List[List[Any]]:
    """Stream up to max_sample_rows from a TC24/PLM workbook, resetting TC24's <dimension ref='A1'/>."""
    wb = openpyxl.load_workbook(str(file_path), read_only=True, data_only=True)
    try:
        ws = wb.active
        if ws is None and wb.worksheets:
            ws = wb.worksheets[0]
        if ws is None:
            return []
        if hasattr(ws, "reset_dimensions"):
            ws.reset_dimensions()
        sample_rows: List[List[Any]] = []
        for idx, row in enumerate(ws.iter_rows(values_only=True)):
            sample_rows.append(list(row))
            if idx + 1 >= max_sample_rows:
                break
        return sample_rows
    finally:
        wb.close()


def inspect_raw_plm_excel_diagnostics(file_path: Path) -> str:
    """Return compact structural summary for diagnostic logging when validation fails."""
    try:
        p = Path(file_path)
        if not p.is_file():
            return "file_missing"
        size = p.stat().st_size
        is_zip = zipfile.is_zipfile(p)
        if not is_zip:
            return f"size={size}, is_zip=False"
        sheet_title = ""
        wb_meta = openpyxl.load_workbook(str(p), read_only=True, data_only=True)
        try:
            ws_meta = wb_meta.active or (wb_meta.worksheets[0] if wb_meta.worksheets else None)
            sheet_title = ws_meta.title if ws_meta is not None else ""
        finally:
            wb_meta.close()
        rows = _read_raw_plm_sample_rows(p, max_sample_rows=10)
        headers = [str(c).strip() for c in (rows[0] if rows else []) if c is not None][:12]
        root_summary = ""
        if len(rows) >= 2:
            rows_14 = transform_24_to_14_columns(rows, prune_electrical=False)
            if len(rows_14) >= 2:
                root_summary = f", root_level={rows_14[1][1]!r}, root_id={rows_14[1][3]!r}"
        return (
            f"size={size}, sheet={sheet_title!r}, sampled_rows={len(rows)}, "
            f"cols={len(rows[0]) if rows else 0}{root_summary}, headers={headers}"
        )
    except Exception as exc:
        return f"diag_err={exc}"


def is_valid_raw_plm_excel(
    file_path: Path,
    *,
    expected_part_codes: Optional[Sequence[str] | str] = None,
    require_root_level_zero: bool = True,
) -> bool:
    """Verify a cached or freshly exported TC24 Excel file is structurally intact, starts at the
    expected Level-0 root part, AND has Parts Text/Item Name.

    Important: Siemens Teamcenter 2412 writes `<dimension ref="A1"/>` in worksheet XML even on
    6,000-row exports, so `ws.reset_dimensions()` is mandatory before streaming rows in `read_only` mode.
    Also supports valid sub-assembly / single-part BOMs with >= 1 data row.
    """
    try:
        p = Path(file_path)
        if not p.is_file() or p.stat().st_size < 1_000:
            return False
        if not zipfile.is_zipfile(p):
            return False

        sample_rows = _read_raw_plm_sample_rows(p, max_sample_rows=200)
        if len(sample_rows) < 2:
            return False

        headers = sample_rows[0]
        if len(headers) < 7:
            return False

        # Reject exports whose non-empty header row lacks any recognizable Item Name / Parts Text column
        # unless it matches a known canonical / 24-col / 27-col layout with populated names.
        has_any_name_header = (
            _is_canonical_14_header(headers)
            or _find_header_index(headers, ("parts text", "item name", "description", "object name"), None) is not None
        )
        norm_non_empty = [str(c).strip().lower() for c in headers if c is not None and str(c).strip()]
        if norm_non_empty and not has_any_name_header:
            return False

        rows_14 = transform_24_to_14_columns(sample_rows, prune_electrical=False)
        if len(rows_14) < 2:
            return False

        data_rows = rows_14[1:]
        has_any_item_id = any(
            len(r) > 3 and r[3] is not None and str(r[3]).strip()
            for r in data_rows
        )
        if not has_any_item_id:
            return False

        root_ok, root_reason = validate_raw_plm_root_row(
            data_rows,
            expected_part_codes=expected_part_codes,
            require_root_level_zero=require_root_level_zero,
        )
        if not root_ok:
            logger.warning("Rejected raw PLM file %s: %s", p.name, root_reason)
            return False

        return _has_valid_item_names(headers, data_rows)
    except Exception:
        return False


def prune_mechanical_scope(raw_rows: List[List[Any]]) -> List[List[Any]]:
    """Prune electrical units and unneeded accessory sub-levels for PE Dept 2 (Mechanical).

    - Retains Root (Level 0) and all mechanical assemblies under SET ASSY ELEMENTS (DLP, DRIVE, FRAME, etc.)
    - Excludes ELEC UNIT (Level 2 unit handled exclusively by PE Dept 4 / Electrical) and all its sub-children
    - For ACCESSORIES (Level 1): retains Level 1 ACCESSORIES and Level 2 units (FILL UP CONTAINER ASSY,
      WASTE BOTTLE ASSY, AC CORD ASSY) while collapsing their lower-level sub-components (Level >= 3).
    """
    if len(raw_rows) <= 2:
        return raw_rows

    headers = raw_rows[0]
    if _is_canonical_14_header(headers):
        lvl_col, pid_col, pname_col = 1, 3, 10
    else:
        norm_headers = [str(c).strip().lower() for c in headers if c is not None]
        is_27_col = len(headers) >= 25 and ("revision name" in norm_headers or "assembly indicator" in norm_headers)
        lvl_col = resolve_tc24_level_col(
            headers,
            raw_rows[1:],
            is_27_col=is_27_col,
            default_idx=0 if is_27_col else 1,
        )
        pid_col = _find_header_index(headers, _PID_HEADER_CANDIDATES, 3)
        if pid_col is None:
            pid_col = 3
        pname_col = _find_header_index(
            headers,
            ("parts text", "item name", "description", "object name"),
            4 if is_27_col else 7,
        )
        if pname_col is None:
            pname_col = 4 if is_27_col else 7

    res: List[List[Any]] = [raw_rows[0], raw_rows[1]]

    in_elec = False
    in_accessories = False

    for idx in range(2, len(raw_rows)):
        r = raw_rows[idx]
        raw_lvl = r[lvl_col] if len(r) > lvl_col else None
        parsed_lvl = parse_tc24_level_int(raw_lvl)
        if parsed_lvl is None:
            # Skip blank / non-BOM spacer rows without resetting in_elec / in_accessories state
            continue
        lvl = parsed_lvl

        pid = str(r[pid_col] if len(r) > pid_col and r[pid_col] is not None else "").strip()
        pname = str(r[pname_col] if len(r) > pname_col and r[pname_col] is not None else "").strip()

        # Reset state at Level 1 or Level 0
        if lvl <= 1:
            in_elec = False
            in_accessories = ("accessories" in pname.lower())
            res.append(r)
            continue

        # If inside accessories, only keep Level 2 units
        if in_accessories:
            if lvl == 2:
                res.append(r)
            continue

        # At Level 2 (under SET ASSY ELEMENTS):
        if lvl == 2:
            if "elec unit" in pname.lower() or ("3vc" in pid.lower() and "58500" in pid.lower()):
                in_elec = True
                continue
            else:
                in_elec = False

        if in_elec:
            continue

        res.append(r)

    return res


def transform_24_to_14_columns(
    raw_rows: List[List[Any]],
    prune_electrical: bool = True,
) -> List[List[Any]]:
    """Transform raw 24-column or 27-column rows into canonical 14-column format."""
    if not raw_rows:
        return []

    source_rows = prune_mechanical_scope(raw_rows) if prune_electrical else raw_rows

    headers = raw_rows[0]
    if _is_canonical_14_header(headers):
        res_14: List[List[Any]] = [CANONICAL_14_COLUMNS]
        for idx in range(1, len(source_rows)):
            r = list(source_rows[idx]) + [None] * max(0, 14 - len(source_rows[idx]))
            r[0] = idx
            res_14.append(r[:14])
        return res_14

    norm_headers = [str(c).strip().lower() for c in headers if c is not None]
    is_27_col = len(headers) >= 25 and ("revision name" in norm_headers or "assembly indicator" in norm_headers)

    lvl_col = resolve_tc24_level_col(
        headers,
        raw_rows[1:],
        is_27_col=is_27_col,
        default_idx=0 if is_27_col else 1,
    )
    type_col = None if is_27_col else _find_header_index(headers, ("item type", "type"), 2)
    pid_col = _find_header_index(headers, _PID_HEADER_CANDIDATES, 3)
    if pid_col is None:
        pid_col = 3
    qty_col = _find_header_index(headers, ("quantity", "qty"), 7 if is_27_col else 5)
    if qty_col is None:
        qty_col = 7 if is_27_col else 5
    flag_col = None if is_27_col else _find_header_index(headers, ("2nd bom flag",), 6)
    name_col = _find_header_index(
        headers,
        ("parts text", "item name", "description", "object name"),
        4 if is_27_col else 7,
    )
    if name_col is None:
        name_col = 4 if is_27_col else 7
    notice_col = None if is_27_col else _find_header_index(headers, ("notice no", "ecn notice no"), 8)
    rev_col = _find_header_index(headers, ("revision", "item revision"), 2 if is_27_col else 9)
    if rev_col is None:
        rev_col = 2 if is_27_col else 9
    status_col = 25 if is_27_col and len(headers) > 25 else (_find_header_index(headers, ("release status", "item rev status"), 10) or 10)

    res: List[List[Any]] = [CANONICAL_14_COLUMNS]

    def _row_level(row: List[Any]) -> int:
        raw = row[lvl_col] if len(row) > lvl_col else None
        parsed = parse_tc24_level_int(raw)
        return parsed if parsed is not None else 0

    # Decide "Has Children" from the raw tree, before any sub-level collapsing.
    raw_parent_ids: set[int] = set()
    for i in range(1, len(raw_rows) - 1):
        if _row_level(raw_rows[i + 1]) > _row_level(raw_rows[i]):
            raw_parent_ids.add(id(raw_rows[i]))

    for idx in range(1, len(source_rows)):
        r = source_rows[idx]
        home_idx = idx
        has_children_str = "True" if id(r) in raw_parent_ids else "False"

        # Level
        lvl_val = _row_level(r)

        item_type = str(r[type_col]).strip() if type_col is not None and len(r) > type_col and r[type_col] is not None else "Parts"
        item_id = str(r[pid_col]).strip() if len(r) > pid_col and r[pid_col] is not None else ""

        # Quantity
        qty_raw = r[qty_col] if len(r) > qty_col else None
        if qty_raw is not None and str(qty_raw).strip() != "":
            try:
                # Format as string with 3 decimals if float, or keep string
                qty_str = f"{float(qty_raw):.3f}"
            except Exception:
                qty_str = str(qty_raw).strip()
        else:
            qty_str = None

        # 2nd BOM Flag
        flag_raw = r[flag_col] if flag_col is not None and len(r) > flag_col else None
        flag_str = str(flag_raw).strip() if flag_raw is not None and str(flag_raw).strip() != "" else None

        # Item Name (Description / Parts Text)
        name_raw = r[name_col] if len(r) > name_col else None
        name_str = str(name_raw).strip() if name_raw is not None else ""

        # Notice No
        notice_raw = r[notice_col] if notice_col is not None and len(r) > notice_col else None
        notice_str = str(notice_raw).strip() if notice_raw is not None and str(notice_raw).strip() != "" else None

        # Revision
        rev_raw = r[rev_col] if len(r) > rev_col else None
        if rev_raw is not None and str(rev_raw).strip() != "":
            rev_str = str(rev_raw).strip()
            if len(rev_str) == 1 and rev_str.isdigit():
                rev_str = f"0{rev_str}"
        else:
            rev_str = ""

        # Release Status
        status_raw = r[status_col] if len(r) > status_col else None
        status_str = str(status_raw).strip() if status_raw is not None and str(status_raw).strip() != "" else None

        row_14 = [
            home_idx,        # Home (1, 2, 3...)
            lvl_val,         # Level (0, 1, 2...)
            item_type,       # Item Type
            item_id,         # Item Id
            has_children_str,  # Has Children
            qty_str,         # Quantity
            None,            # 1st Parts
            flag_str,        # 2nd BOM Flag
            None,            # Occurrence Effectivities
            None,            # Item Revision Project List
            name_str,        # Item Name
            notice_str,      # Notice No
            rev_str,         # Revision
            status_str,      # Item Rev Status
        ]
        res.append(row_14)

    return res


def write_14_column_workbook(rows_14: List[List[Any]], output_path: Path) -> Path:
    """Save 14-column data with authentic formatting, fonts, and column widths."""
    output_path = Path(output_path).resolve()
    output_path.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.views.sheetView[0].showGridLines = True

    for r in rows_14:
        ws.append(r)

    # Style header (Row 1)
    for col_idx in range(1, 15):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = HEADER_ALIGN
        cell.border = ALL_BORDER

    # Set column widths
    for col_letter, width in CANONICAL_14_WIDTHS.items():
        ws.column_dimensions[col_letter].width = width

    # Style data cells (Row 2 to max_row)
    for r in range(2, ws.max_row + 1):
        for c in range(1, 15):
            cell = ws.cell(row=r, column=c)
            cell.font = DATA_FONT
            cell.border = ALL_BORDER

            # Alignments: Item Name (11) and Notice No (12) are left-aligned; others centered
            if c in (11, 12):
                cell.alignment = ALIGN_LEFT
            else:
                cell.alignment = ALIGN_CENTER

            # Number formats: Col 1 & 2 General, Col 3 to 14 Text (@)
            if c in (1, 2):
                cell.number_format = "General"
            else:
                cell.number_format = "@"

    wb.save(output_path)
    wb.close()
    return output_path


def standardize_plm_file(
    src_file: Path,
    dest_file: Path,
    prune_electrical: bool = True,
    validate_item_names: bool = True,
    on_cm0_filtered: Optional[Callable[[TC24RemovedRowsResult], None]] = None,
    expected_part_codes: Optional[Sequence[str] | str] = None,
    require_root_level_zero: bool = False,
) -> Tuple[int, int]:
    """Standardize a single raw 24-column PLM BOM Excel file into 14-column format.

    Returns:
        (original_row_count, final_row_count)
    """
    src_file = Path(src_file).resolve()
    dest_file = Path(dest_file).resolve()

    temp_dir_obj = None
    if src_file.suffix.lower() not in (".xlsx", ".xlsm", ".xltx", ".xltm"):
        import shutil
        import tempfile

        temp_dir_obj = tempfile.TemporaryDirectory(prefix="ssbom_plm_std_")
        actual_src = Path(temp_dir_obj.name) / f"{src_file.stem}.xlsx"
        shutil.copy2(src_file, actual_src)
    else:
        actual_src = src_file

    try:
        wb_in = openpyxl.load_workbook(actual_src, data_only=True)
        try:
            ws_in = wb_in.active
            if ws_in is None and wb_in.worksheets:
                ws_in = wb_in.worksheets[0]
            if ws_in is not None and hasattr(ws_in, "reset_dimensions"):
                ws_in.reset_dimensions()
            raw_rows = [list(row) for row in ws_in.iter_rows(values_only=True)] if ws_in is not None else []
        finally:
            wb_in.close()

        orig_count = len(raw_rows)
        if raw_rows:
            raw_rows, cm0_res = filter_tc24_removed_rows(actual_src, raw_rows)
            while len(raw_rows) > 1 and is_tc24_row_empty(raw_rows[-1]):
                raw_rows.pop()
            if cm0_res.removed_excel_rows:
                logger.info(
                    "Filtered %d Cm0RemovedLine rows from %s (mode=%s, cascaded=%d)",
                    len(cm0_res.removed_excel_rows),
                    src_file.name,
                    cm0_res.match_mode,
                    cm0_res.subtree_cascaded_count,
                )
            if cm0_res.warning:
                logger.warning("TC24 RoundTripExport warning for %s: %s", src_file.name, cm0_res.warning)
            if on_cm0_filtered is not None:
                on_cm0_filtered(cm0_res)

        if validate_item_names and raw_rows:
            raw_headers = raw_rows[0]
            norm_non_empty = [str(c).strip().lower() for c in raw_headers if c is not None and str(c).strip()]
            has_any_name_header = (
                _is_canonical_14_header(raw_headers)
                or _find_header_index(
                    raw_headers,
                    ("parts text", "item name", "description", "object name"),
                    None,
                )
                is not None
            )
            if norm_non_empty and not has_any_name_header:
                raise InvalidPLMExportColumnsError(
                    f"Tệp PLM gốc '{src_file.name}' thiếu cột 'Parts Text / Item Name' "
                    f"(chưa áp dụng mẫu cột KTCT_Trong)."
                )

        rows_14 = transform_24_to_14_columns(raw_rows, prune_electrical=prune_electrical)
        if (expected_part_codes or require_root_level_zero) and len(rows_14) >= 2:
            root_ok, root_reason = validate_raw_plm_root_row(
                rows_14[1:],
                expected_part_codes=expected_part_codes,
                require_root_level_zero=require_root_level_zero,
            )
            if not root_ok:
                raise InvalidPLMExportColumnsError(
                    f"Tệp PLM gốc '{src_file.name}' sai dòng gốc ({root_reason})."
                )
        if validate_item_names and len(rows_14) >= 2:
            data_rows = rows_14[1:]
            if not _has_valid_item_names(raw_rows[0], data_rows):
                raise InvalidPLMExportColumnsError(
                    f"Tệp PLM gốc '{src_file.name}' thiếu dữ liệu cột 'Parts Text / Item Name' "
                    f"(chưa áp dụng mẫu cột KTCT_Trong)."
                )
        write_14_column_workbook(rows_14, dest_file)

        final_count = len(rows_14)
        return orig_count, final_count
    finally:
        if temp_dir_obj is not None:
            try:
                temp_dir_obj.cleanup()
            except Exception:
                pass
