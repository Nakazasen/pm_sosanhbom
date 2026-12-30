"""CTTT_Total Discrepancy & Member Over/Under-Entry Analyzer + Column K Writer.

Reads BOM_<MachineCode>.xlsm in read-only mode (via openpyxl, never locking LAN
workbooks while viewing) and supports writing manual explanations back into
Sheet 'CTTT_Total' Column K (Excel COM primary + openpyxl keep_vba fallback):
1. Recompute live Sheet 'CTTT_Total' quantities & status (CTTT vs active R3 vs active PLM),
   independent of whether Excel has cached formula results.
2. Read and write back manual discrepancy explanations in CTTT_Total Column K.
3. Learn Unit-to-Member ownership from the workbook's own R3/PLM hierarchy and attribute
   quantity over-entries / under-entries / missing parts (qty=0) to responsible members.
4. Export a formatted 2-sheet Excel summary report when requested.
"""

from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import dataclass, field
import logging
from pathlib import Path
from typing import Any, Iterable

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from src.core.reconciliation import _to_float

logger = logging.getLogger(__name__)

_TOLERANCE = 1e-6
_MIN_UNIT_PURITY = 0.80
_DEFAULT_COL_K_HEADER = "Giải thích sai khác SL CTTT/R3/PLM"
_FORMULA_PREFIXES = ("=", "+", "-", "@")
UNASSIGNED_MEMBER_KEY = "(Chưa gán)"
UNKNOWN_SHARED_MEMBER_KEY = "Chưa xác định (Cụm dùng chung)"


@dataclass
class CtttMemberEntry:
    """Single row entered by a member in Sheet 'CTTT'."""

    sub_unit: str
    page: str
    part_code: str
    part_name: str
    qty: float
    member: str
    explanation: str
    row_index: int


@dataclass
class BomUnitOccurrence:
    """Single structural occurrence of a part in active 'R3' or 'PLM'."""

    source: str  # "R3" | "PLM"
    level: int
    unit_l2: str
    unit_l3: str
    parent_name: str
    qty: float
    inferred_owner: str = ""
    owner_purity: float = 0.0


@dataclass
class MemberAttribution:
    """Attribution of over/under/missing quantity to a specific member for one part."""

    member: str
    actual_qty: float
    expected_qty: float | None
    delta: float | None
    direction: str  # "OVER" | "UNDER" | "SUSPECTED" | "OK"
    confidence: str  # "EXACT" | "UNIT_INFERRED" | "SUSPECTED"
    units: list[str] = field(default_factory=list)
    reference_source: str = "R3"


@dataclass
class CtttTotalPartRow:
    """Reconciled row corresponding to Sheet 'CTTT_Total' plus attribution & drilldown data."""

    part_code: str
    part_name: str
    cttt_qty: float
    r3_qty: float | None
    plm_qty: float | None
    kq_r3: str  # "OK" | "NG" | "#N/A"
    kq_plm: str  # "OK" | "NG" | "#N/A"
    overall_check: str  # "OK" | "NG"
    diff_r3: float | None
    diff_plm: float | None
    discrepancy_type: str  # "OK" | "OVER" | "UNDER" | "MISSING_ZERO" | "MISSING_IN_R3" | "MISSING_IN_PLM" | "REF_MISMATCH"
    in_cttt: bool = True
    all_members: dict[str, float] = field(default_factory=dict)
    attributions: list[MemberAttribution] = field(default_factory=list)
    cttt_entries: list[CtttMemberEntry] = field(default_factory=list)
    r3_occurrences: list[BomUnitOccurrence] = field(default_factory=list)
    plm_occurrences: list[BomUnitOccurrence] = field(default_factory=list)
    explanation_col_k: str = ""
    explanation_cttt: str = ""
    explanation_plm: str = ""

    @property
    def combined_explanation(self) -> str:
        """Return Col K explanation first, falling back to CTTT/PLM notes."""
        parts = [p for p in (self.explanation_col_k, self.explanation_cttt) if p]
        if not parts and self.explanation_plm:
            return self.explanation_plm
        seen: list[str] = []
        for p in parts:
            if p not in seen:
                seen.append(p)
        return " | ".join(seen)

    @property
    def all_members_display(self) -> str:
        if not self.all_members:
            return "-"
        return ", ".join(f"{m} ({_fmt_qty(q)})" for m, q in self.all_members.items())

    @property
    def attributed_members_display(self) -> str:
        flagged = [a for a in self.attributions if a.direction in ("OVER", "UNDER", "SUSPECTED")]
        if not flagged:
            return "-"
        chunks: list[str] = []
        for a in flagged:
            if a.direction == "OVER":
                d_txt = f"+{_fmt_qty(a.delta)}"
            elif a.direction == "UNDER":
                d_txt = f"-{_fmt_qty(abs(a.delta or 0.0))}"
            else:
                d_txt = "?"
            src_tag = f" vs {a.reference_source}" if self.discrepancy_type == "REF_MISMATCH" else ""
            chunks.append(f"{a.member} ({d_txt}{src_tag})")
        return ", ".join(chunks)


@dataclass
class MemberDiscrepancySummary:
    """Aggregated over/under-entry scorecard for a single member."""

    member: str
    owned_units: list[str] = field(default_factory=list)
    total_parts_entered: int = 0
    over_count: int = 0
    over_total_qty: float = 0.0
    under_count: int = 0
    under_total_qty: float = 0.0
    missing_zero_count: int = 0
    suspected_count: int = 0
    unexplained_ng_count: int = 0
    part_codes: list[str] = field(default_factory=list)


@dataclass
class CtttTotalAnalysisReport:
    """Complete read-only analysis output for a BOM workbook."""

    bom_path: Path
    mtime: float
    file_size: int
    reference_mode: str
    has_plm: bool
    has_r3: bool
    rows: list[CtttTotalPartRow]
    member_summaries: list[MemberDiscrepancySummary]
    unit_ownership_r3: dict[str, tuple[str, float, int]]
    unit_ownership_plm: dict[str, tuple[str, float, int]]
    kpi: dict[str, int]


@dataclass
class CtttColKWriteResult:
    """Result of writing Column K explanations back to Sheet 'CTTT_Total'."""

    bom_path: Path
    updated_count: int = 0
    updated_codes: list[str] = field(default_factory=list)
    skipped_codes: list[str] = field(default_factory=list)
    used_excel_com: bool = False
    col_k_index: int = 11
    error: str = ""


def _fmt_qty(val: float | None) -> str:
    if val is None:
        return "#N/A"
    if abs(val - round(val)) < 1e-6:
        return str(int(round(val)))
    return f"{val:g}"


def _clean_code(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    s = str(val).strip().upper()
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    if s in ("NONE", "NAN"):
        return ""
    return s


def _clean_text(val: Any) -> str:
    if val is None:
        return ""
    s = str(val).strip()
    if s.startswith("=") or s.lower() == "nan":
        return ""
    return s


def _cell_at(row: tuple[Any, ...], col_1based: int | None) -> Any:
    if col_1based is None or col_1based <= 0 or col_1based > len(row):
        return None
    return row[col_1based - 1]


def _read_cttt_sheet(
    ws: Any,
) -> tuple[
    dict[str, list[CtttMemberEntry]],
    dict[str, float],
    dict[str, str],
    dict[str, dict[str, float]],
    dict[str, str],
]:
    entries_by_code: dict[str, list[CtttMemberEntry]] = defaultdict(list)
    qty_sum: dict[str, float] = defaultdict(float)
    name_map: dict[str, str] = {}
    member_qty_by_code: dict[str, dict[str, float]] = defaultdict(lambda: defaultdict(float))
    cttt_explanations: dict[str, list[str]] = defaultdict(list)

    header_row_idx = 2
    sub_col, page_col, code_col, name_col, qty_col, pic_col, exp_col = 1, 2, 3, 4, 5, 6, 17
    preview_rows: list[tuple[int, tuple[Any, ...]]] = []
    for idx, row in enumerate(ws.iter_rows(min_row=1, max_row=6, max_col=22, values_only=True), start=1):
        preview_rows.append((idx, row))
        joined = [str(v or "").strip().upper() for v in row[:8]]
        if any("MÃ LINH KIỆN" in c or "MA LINH KIEN" in c or c == "PART CODE" for c in joined):
            header_row_idx = idx
            found_sub = found_page = found_code = found_name = found_qty = found_pic = found_exp = False
            for c_i, cell_v in enumerate(row, start=1):
                h = str(cell_v or "").strip().upper()
                if c_i <= 8:
                    if not found_sub and h in ("SUB", "UNIT"):
                        sub_col, found_sub = c_i, True
                    elif not found_page and "TRANG" in h:
                        page_col, found_page = c_i, True
                    elif not found_code and ("MÃ LINH KIỆN" in h or "MA LINH KIEN" in h or h == "PART CODE"):
                        code_col, found_code = c_i, True
                    elif not found_name and ("TÊN LINH KIỆN" in h or "TEN LINH KIEN" in h or "PART NAME" in h):
                        name_col, found_name = c_i, True
                    elif not found_qty and h in ("SỐ LƯỢNG", "SO LUONG", "QTY", "QUANTITY"):
                        qty_col, found_qty = c_i, True
                    elif not found_pic and ("PHỤ TRÁCH" in h or "PHU TRACH" in h):
                        pic_col, found_pic = c_i, True
                if not found_exp and ("GIẢI THÍCH" in h or "GIAI THICH" in h or "EXPLAIN" in h):
                    exp_col, found_exp = c_i, True
            break

    max_needed_col = max(sub_col, page_col, code_col, name_col, qty_col, pic_col, exp_col, 17)
    empty_streak = 0
    for row_idx, row in enumerate(
        ws.iter_rows(min_row=header_row_idx + 1, max_col=max_needed_col, values_only=True),
        start=header_row_idx + 1,
    ):
        raw_code = _cell_at(row, code_col)
        if raw_code is None and _cell_at(row, sub_col) is None and _cell_at(row, qty_col) is None:
            empty_streak += 1
            if empty_streak >= 500:
                break
            continue

        code = _clean_code(raw_code)
        if not code or code.startswith("=") or code in ("MÃ LINH KIỆN", "PART NUMBER", "PARTS NO", "GRAND TOTAL"):
            empty_streak += 1
            if empty_streak >= 500:
                break
            continue

        empty_streak = 0
        sub_val = _clean_text(_cell_at(row, sub_col))
        page_val = _clean_text(_cell_at(row, page_col))
        part_name = _clean_text(_cell_at(row, name_col))
        qty_val = _to_float(_cell_at(row, qty_col))
        member = _clean_text(_cell_at(row, pic_col)) or UNASSIGNED_MEMBER_KEY
        exp_val = _clean_text(_cell_at(row, exp_col))
        if not exp_val and exp_col != 15:
            # 15-col standalone member form uses col 15 for explanation
            alt_v = _clean_text(_cell_at(row, 15))
            if alt_v and alt_v not in ("OK", "NG", "#N/A"):
                # Only treat col 15 as explanation if header wasn't REV
                hdr15 = _clean_text(_cell_at(dict(preview_rows).get(header_row_idx, ()), 15)).upper()
                if "GIẢI THÍCH" in hdr15 or "EXPLAIN" in hdr15:
                    exp_val = alt_v

        entry = CtttMemberEntry(
            sub_unit=sub_val,
            page=page_val,
            part_code=code,
            part_name=part_name,
            qty=qty_val,
            member=member,
            explanation=exp_val,
            row_index=row_idx,
        )
        entries_by_code[code].append(entry)
        qty_sum[code] += qty_val
        member_qty_by_code[code][member] += qty_val
        if part_name and code not in name_map:
            name_map[code] = part_name
        if exp_val and exp_val not in cttt_explanations[code]:
            cttt_explanations[code].append(exp_val)

    exp_joined = {k: "; ".join(v) for k, v in cttt_explanations.items()}
    return (
        dict(entries_by_code),
        dict(qty_sum),
        name_map,
        {k: dict(v) for k, v in member_qty_by_code.items()},
        exp_joined,
    )


def _extract_unit_labels_from_stack(
    stack: list[tuple[int, str, str]],
    self_lvl: int,
    self_code: str,
    self_name: str,
) -> tuple[str, str, str]:
    """Resolve (unit_l2, unit_l3, parent_name) from current hierarchy stack."""
    unit_l2_node = next((x for x in stack if x[0] == 2), next((x for x in stack if x[0] == 1), None))
    unit_l3_node = next((x for x in stack if x[0] == 3), None)
    if unit_l2_node is not None:
        u2 = f"{unit_l2_node[1]} {unit_l2_node[2]}".strip()
    elif self_lvl <= 2:
        u2 = f"{self_code} {self_name}".strip()
    else:
        u2 = ""

    if unit_l3_node is not None:
        u3 = f"{unit_l3_node[1]} {unit_l3_node[2]}".strip()
    else:
        u3 = ""

    parent_name = (f"{stack[-1][1]} {stack[-1][2]}".strip()) if stack else u2
    return u2, u3, parent_name


def _read_plm_sheet(
    ws: Any,
) -> tuple[dict[str, float], set[str], dict[str, list[BomUnitOccurrence]], dict[str, str], dict[str, str]]:
    qty_sum: dict[str, float] = defaultdict(float)
    present_codes: set[str] = set()
    occurrences: dict[str, list[BomUnitOccurrence]] = defaultdict(list)
    names_map: dict[str, str] = {}
    plm_explanations: dict[str, list[str]] = defaultdict(list)

    lvl_col, code_col, qty_col, name_col, exp_col = 1, 3, 5, 10, 15
    found_item_id = False
    for row in ws.iter_rows(min_row=1, max_row=1, max_col=18, values_only=True):
        for c_i, v in enumerate(row, start=1):
            h = str(v or "").strip().upper()
            if h == "LEVEL":
                lvl_col = c_i
            elif h == "ITEM ID":
                # Prefer raw value col (C) over trailing formula col R ("PART CODE")
                code_col = c_i
                found_item_id = True
            elif h == "PART CODE" and not found_item_id:
                code_col = c_i
            elif h in ("QUANTITY", "QTY", "Q.TY"):
                qty_col = c_i
            elif h in ("ITEM NAME", "PARTS TEXT", "PART NAME"):
                name_col = c_i
            elif "GIẢI THÍCH" in h or "GIAI THICH" in h:
                exp_col = c_i
        break

    max_c = max(lvl_col, code_col, qty_col, name_col, exp_col)
    stack: list[tuple[int, str, str]] = []
    empty_streak = 0
    for row in ws.iter_rows(min_row=2, max_col=max_c, values_only=True):
        raw_code = _cell_at(row, code_col)
        code = _clean_code(raw_code)
        if not code or code.startswith("="):
            empty_streak += 1
            if empty_streak >= 500:
                break
            continue
        empty_streak = 0

        raw_lvl = _cell_at(row, lvl_col)
        try:
            lvl = int(str(raw_lvl).strip().lstrip(".")) if raw_lvl is not None else 1
        except (ValueError, TypeError):
            lvl = 1

        name = _clean_text(_cell_at(row, name_col))
        qty_raw = _cell_at(row, qty_col)
        qty = _to_float(qty_raw) if qty_raw is not None and str(qty_raw).strip() != "" else 0.0
        exp = _clean_text(_cell_at(row, exp_col))

        while stack and stack[-1][0] >= lvl:
            stack.pop()
        u2, u3, parent_name = _extract_unit_labels_from_stack(stack, lvl, code, name)
        stack.append((lvl, code, name))

        present_codes.add(code)
        qty_sum[code] += qty
        if name and code not in names_map:
            names_map[code] = name
        if exp and exp not in plm_explanations[code]:
            plm_explanations[code].append(exp)
        if qty > 0:
            occurrences[code].append(
                BomUnitOccurrence(
                    source="PLM",
                    level=lvl,
                    unit_l2=u2,
                    unit_l3=u3,
                    parent_name=parent_name,
                    qty=qty,
                )
            )

    return (
        dict(qty_sum),
        present_codes,
        dict(occurrences),
        names_map,
        {k: "; ".join(v) for k, v in plm_explanations.items()},
    )


def _read_r3_sheet(
    ws: Any,
) -> tuple[dict[str, float], set[str], dict[str, list[BomUnitOccurrence]], dict[str, str]]:
    qty_sum: dict[str, float] = defaultdict(float)
    present_codes: set[str] = set()
    occurrences: dict[str, list[BomUnitOccurrence]] = defaultdict(list)
    names_map: dict[str, str] = {}

    is_cs12 = False
    start_row = 2
    lev_col: int | None = None
    code_col, desc_col, qty_col, alt_qty_col = 2, 3, 4, None

    for idx, row in enumerate(ws.iter_rows(min_row=1, max_row=14, max_col=21, values_only=True), start=1):
        row_upper = [str(v or "").strip().upper() for v in row]
        if (
            any("COMPONENT NO" in c or "COMPONENT NUMBER" in c or "EXPLOSION LEVEL" in c for c in row_upper)
            or (len(row_upper) >= 20 and row_upper[19] == "PART CODE")
        ):
            is_cs12 = True
            start_row = idx + 1
            lev_col, code_col, desc_col, qty_col, alt_qty_col = 3, 5, 8, 10, 9
            # Adjust if header names sit in nearby columns
            for c_i, cell_u in enumerate(row_upper, start=1):
                if cell_u in ("LEV", "LEVEL") or "EXPLOSION LEVEL" in cell_u:
                    lev_col = c_i
                elif "COMPONENT" in cell_u and "QTY" not in cell_u and "QUANTITY" not in cell_u:
                    code_col = c_i
                elif "OBJECT DESCRIPTION" in cell_u:
                    desc_col = c_i
                elif cell_u in ("QUANTITY", "COMP. QTY", "COMP. QTY (C)", "COMPONENT QUANTITY", "QTY"):
                    qty_col = c_i
            if start_row < 12:
                start_row = 12
            break
        if idx <= 2 and any(c in ("PART CODE", "MÃ LINH KIỆN", "COMPONENT", "ITEM ID", "PART NUMBER", "COMPONENT NUMBER") for c in row_upper):
            for c_i, cell_u in enumerate(row_upper, start=1):
                if cell_u in ("PART CODE", "MÃ LINH KIỆN", "COMPONENT", "ITEM ID", "PART NUMBER", "COMPONENT NUMBER"):
                    code_col = c_i
                elif cell_u in ("QTY", "QUANTITY", "Q.TY", "SỐ LƯỢNG"):
                    qty_col = c_i
                elif cell_u in ("DESCRIPTION", "PART NAME", "TÊN LINH KIỆN"):
                    desc_col = c_i
                elif cell_u in ("LEV", "LEVEL"):
                    lev_col = c_i
            start_row = idx + 1
            break

    max_c = max(code_col, desc_col, qty_col, lev_col or 1, alt_qty_col or 1)
    stack: list[tuple[int, str, str]] = []
    empty_streak = 0
    for row in ws.iter_rows(min_row=start_row, max_col=max_c, values_only=True):
        raw_code = _cell_at(row, code_col)
        code = _clean_code(raw_code)
        if not code or code.startswith("="):
            empty_streak += 1
            if empty_streak >= 500:
                break
            continue
        empty_streak = 0

        if lev_col is not None:
            raw_lev = str(_cell_at(row, lev_col) or "").strip()
            try:
                lvl = int(raw_lev.lstrip(".")) if raw_lev else 1
            except ValueError:
                lvl = 1
        else:
            lvl = 1

        desc = _clean_text(_cell_at(row, desc_col))
        raw_q = _cell_at(row, qty_col)
        if (raw_q is None or str(raw_q).strip() == "") and alt_qty_col is not None:
            raw_q = _cell_at(row, alt_qty_col)
        qty = _to_float(raw_q)

        if is_cs12 or lev_col is not None:
            while stack and stack[-1][0] >= lvl:
                stack.pop()
            u2, u3, parent_name = _extract_unit_labels_from_stack(stack, lvl, code, desc)
            stack.append((lvl, code, desc))
        else:
            u2, u3, parent_name = "", "", ""

        present_codes.add(code)
        qty_sum[code] += qty
        if desc and code not in names_map:
            names_map[code] = desc
        if qty > 0:
            occurrences[code].append(
                BomUnitOccurrence(
                    source="R3",
                    level=lvl,
                    unit_l2=u2,
                    unit_l3=u3,
                    parent_name=parent_name,
                    qty=qty,
                )
            )

    return dict(qty_sum), present_codes, dict(occurrences), names_map


def _detect_cttt_total_col_k(header_row: tuple[Any, ...] | list[Any]) -> tuple[int, bool]:
    """Detect Col K (explanation column >= 10) index and whether header cell is blank."""
    hdr = tuple(header_row)
    limit = min(len(hdr), 15)
    for c_i in range(1, limit + 1):
        h = str(hdr[c_i - 1] or "").strip().upper()
        if c_i >= 10 and ("GIẢI THÍCH" in h or "GIAI THICH" in h or "EXPLAIN" in h):
            return c_i, False
    is_blank = not str(_cell_at(hdr, 11) or "").strip()
    return 11, is_blank


def _index_col_a_code_rows(col_a_values: Iterable[Any], start_row: int = 2) -> dict[str, list[int]]:
    """Map normalized part codes from Col A values to 1-based worksheet row numbers."""
    code_to_rows: dict[str, list[int]] = defaultdict(list)
    for r_idx, raw_code in enumerate(col_a_values, start=start_row):
        code = _clean_code(raw_code)
        if not code or code in ("GRAND TOTAL", "(BLANK)"):
            continue
        code_to_rows[code].append(r_idx)
    return dict(code_to_rows)


def _read_cttt_total_explanations(ws: Any) -> dict[str, str]:
    """Read manual explanations from Sheet 'CTTT_Total' Col K."""
    col_k = 11
    for row in ws.iter_rows(min_row=1, max_row=1, max_col=15, values_only=True):
        col_k, _ = _detect_cttt_total_col_k(row)
        break

    explanations: dict[str, str] = {}
    empty_streak = 0
    for row in ws.iter_rows(min_row=2, max_col=max(col_k, 11), values_only=True):
        code = _clean_code(_cell_at(row, 1))
        if not code:
            empty_streak += 1
            if empty_streak >= 500:
                break
            continue
        empty_streak = 0
        if code in ("GRAND TOTAL", "(BLANK)"):
            continue
        exp_k = _clean_text(_cell_at(row, col_k))
        if exp_k:
            explanations[code] = exp_k
    return explanations


def _learn_unit_ownership(
    occurrences_by_code: dict[str, list[BomUnitOccurrence]],
    member_qty_by_code: dict[str, dict[str, float]],
) -> tuple[dict[str, tuple[str, float, int]], dict[str, tuple[str, float, int]]]:
    """Learn Unit -> Member ownership from single-unit, single-member parts."""
    l2_votes: dict[str, Counter[str]] = defaultdict(Counter)
    l3_votes: dict[str, Counter[str]] = defaultdict(Counter)

    for code, occs in occurrences_by_code.items():
        members = member_qty_by_code.get(code)
        if not members or len(members) != 1:
            continue
        member = next(iter(members))

        u2_set = {o.unit_l2 for o in occs if o.unit_l2}
        if len(u2_set) == 1:
            l2_votes[next(iter(u2_set))][member] += 1

        u3_set = {o.unit_l3 for o in occs if o.unit_l3}
        if len(u3_set) == 1:
            l3_votes[next(iter(u3_set))][member] += 1

    def _summarize(votes_map: dict[str, Counter[str]]) -> dict[str, tuple[str, float, int]]:
        out: dict[str, tuple[str, float, int]] = {}
        for unit, cnt in votes_map.items():
            total = sum(cnt.values())
            if total <= 0:
                continue
            top_owner, top_n = cnt.most_common(1)[0]
            out[unit] = (top_owner, top_n / total, total)
        return out

    return _summarize(l2_votes), _summarize(l3_votes)


def _resolve_occurrence_owners(
    occurrences: list[BomUnitOccurrence],
    l2_map: dict[str, tuple[str, float, int]],
    l3_map: dict[str, tuple[str, float, int]],
) -> None:
    """Populate inferred_owner and owner_purity on each BomUnitOccurrence."""
    for occ in occurrences:
        owner = ""
        purity = 0.0
        if occ.unit_l2 and occ.unit_l2 in l2_map:
            cand_owner, cand_purity, cand_n = l2_map[occ.unit_l2]
            if cand_purity >= _MIN_UNIT_PURITY and (cand_n >= 2 or not occ.unit_l3):
                owner, purity = cand_owner, cand_purity
        if not owner and occ.unit_l3 and occ.unit_l3 in l3_map:
            cand_owner, cand_purity, cand_n = l3_map[occ.unit_l3]
            if cand_purity >= _MIN_UNIT_PURITY and cand_n >= 1:
                owner, purity = cand_owner, cand_purity
        if not owner and occ.unit_l2 and occ.unit_l2 in l2_map:
            cand_owner, cand_purity, cand_n = l2_map[occ.unit_l2]
            if cand_purity == 1.0 and cand_n == 1:
                owner, purity = cand_owner, cand_purity
        occ.inferred_owner = owner
        occ.owner_purity = purity


def _choose_reference_baseline(
    reference_mode: str,
    cttt_qty: float,
    r3_qty: float | None,
    plm_qty: float | None,
    kq_r3: str,
    kq_plm: str,
    r3_occs: list[BomUnitOccurrence],
    plm_occs: list[BomUnitOccurrence],
) -> tuple[str, float | None, list[BomUnitOccurrence]]:
    if reference_mode == "r3":
        return "R3", r3_qty, r3_occs
    if reference_mode == "plm":
        return "PLM", plm_qty, plm_occs

    # reference_mode == "both"
    if kq_r3 == "NG" and kq_plm == "NG":
        # Prefer whichever source has resolved hierarchy units (or R3 by default)
        r3_resolved = sum(1 for o in r3_occs if o.inferred_owner)
        plm_resolved = sum(1 for o in plm_occs if o.inferred_owner)
        if plm_resolved > r3_resolved:
            return "PLM", plm_qty, plm_occs
        if r3_occs:
            return "R3", r3_qty, r3_occs
        if plm_occs:
            return "PLM", plm_qty, plm_occs
        return "R3", r3_qty, r3_occs
    if kq_r3 != "OK" and r3_qty is not None:
        return "R3", r3_qty, r3_occs
    if kq_plm != "OK" and plm_qty is not None:
        return "PLM", plm_qty, plm_occs
    if r3_qty is not None:
        return "R3", r3_qty, r3_occs
    return "PLM", plm_qty, plm_occs


def _infer_member_attributions(
    in_cttt: bool,
    cttt_qty: float,
    all_members: dict[str, float],
    discrepancy_type: str,
    ref_source: str,
    ref_qty: float | None,
    ref_occs: list[BomUnitOccurrence],
) -> list[MemberAttribution]:
    if discrepancy_type in ("OK", "MISSING_IN_R3", "MISSING_IN_PLM"):
        return []
    if ref_qty is None:
        return []

    # Aggregate reference expectations per inferred unit owner
    expected_by_member: dict[str, float] = defaultdict(float)
    units_by_member: dict[str, list[str]] = defaultdict(list)
    unmapped_qty = 0.0
    unmapped_units: list[str] = []

    for occ in ref_occs:
        unit_label = occ.unit_l3 if (occ.unit_l3 and occ.owner_purity > 0 and occ.inferred_owner) else (occ.unit_l2 or occ.parent_name)
        if occ.inferred_owner and occ.owner_purity >= _MIN_UNIT_PURITY:
            expected_by_member[occ.inferred_owner] += occ.qty
            if unit_label and unit_label not in units_by_member[occ.inferred_owner]:
                units_by_member[occ.inferred_owner].append(unit_label)
        else:
            unmapped_qty += occ.qty
            if unit_label and unit_label not in unmapped_units:
                unmapped_units.append(unit_label)

    # Case A: Missing completely from CTTT (SL = 0)
    if not in_cttt:
        attrs: list[MemberAttribution] = []
        if expected_by_member and unmapped_qty < _TOLERANCE:
            for member, exp_q in sorted(expected_by_member.items()):
                attrs.append(
                    MemberAttribution(
                        member=member,
                        actual_qty=0.0,
                        expected_qty=exp_q,
                        delta=-exp_q,
                        direction="UNDER",
                        confidence="UNIT_INFERRED",
                        units=units_by_member.get(member, []),
                        reference_source=ref_source,
                    )
                )
        else:
            for member, exp_q in sorted(expected_by_member.items()):
                attrs.append(
                    MemberAttribution(
                        member=member,
                        actual_qty=0.0,
                        expected_qty=exp_q,
                        delta=-exp_q,
                        direction="UNDER",
                        confidence="UNIT_INFERRED",
                        units=units_by_member.get(member, []),
                        reference_source=ref_source,
                    )
                )
            rem_q = unmapped_qty if ref_occs else ref_qty
            if rem_q >= _TOLERANCE:
                attrs.append(
                    MemberAttribution(
                        member=UNKNOWN_SHARED_MEMBER_KEY,
                        actual_qty=0.0,
                        expected_qty=rem_q,
                        delta=-rem_q,
                        direction="SUSPECTED",
                        confidence="SUSPECTED",
                        units=unmapped_units,
                        reference_source=ref_source,
                    )
                )
        return attrs

    # Check if reference hierarchy cleanly covers this part via unit owners
    all_involved_members = sorted(set(all_members.keys()) | set(expected_by_member.keys()))
    has_other_unit_owners = any(m not in all_members for m in expected_by_member)

    # Case B: Single CTTT member & no other unit owners in ref -> EXACT attribution
    if len(all_members) == 1 and not has_other_unit_owners:
        member = next(iter(all_members))
        delta = cttt_qty - ref_qty
        if abs(delta) < _TOLERANCE:
            return []
        return [
            MemberAttribution(
                member=member,
                actual_qty=cttt_qty,
                expected_qty=ref_qty,
                delta=delta,
                direction="OVER" if delta > 0 else "UNDER",
                confidence="EXACT",
                units=units_by_member.get(member, []),
                reference_source=ref_source,
            )
        ]

    # Case C: Multi-member or cross-unit missing part where ALL ref occurrences map cleanly
    if expected_by_member and unmapped_qty < _TOLERANCE and abs(sum(expected_by_member.values()) - ref_qty) < _TOLERANCE:
        attrs = []
        for member in all_involved_members:
            actual_q = all_members.get(member, 0.0)
            exp_q = expected_by_member.get(member, 0.0)
            delta = actual_q - exp_q
            if abs(delta) < _TOLERANCE:
                direction = "OK"
            elif delta > 0:
                direction = "OVER"
            else:
                direction = "UNDER"
            attrs.append(
                MemberAttribution(
                    member=member,
                    actual_qty=actual_q,
                    expected_qty=exp_q,
                    delta=delta,
                    direction=direction,
                    confidence="UNIT_INFERRED",
                    units=units_by_member.get(member, []),
                    reference_source=ref_source,
                )
            )
        return attrs

    # Case D: Shared / ambiguous units -> flag unmistakable over/under, mark ambiguous as SUSPECTED
    attrs = []
    for member in all_involved_members:
        actual_q = all_members.get(member, 0.0)
        exp_known = expected_by_member.get(member, 0.0)
        # If member is NOT in unmapped ambiguous units and has exact unit expectation? We cannot be certain
        # that unmapped qty doesn't belong to this member, unless actual_q > exp_known + unmapped_qty!
        max_possible_exp = exp_known + unmapped_qty
        if actual_q - max_possible_exp > _TOLERANCE:
            attrs.append(
                MemberAttribution(
                    member=member,
                    actual_qty=actual_q,
                    expected_qty=exp_known if unmapped_qty < _TOLERANCE else None,
                    delta=actual_q - max_possible_exp,
                    direction="OVER",
                    confidence="UNIT_INFERRED" if unmapped_qty < _TOLERANCE else "SUSPECTED",
                    units=units_by_member.get(member, []) + unmapped_units,
                    reference_source=ref_source,
                )
            )
        elif exp_known - actual_q > _TOLERANCE:
            attrs.append(
                MemberAttribution(
                    member=member,
                    actual_qty=actual_q,
                    expected_qty=exp_known,
                    delta=actual_q - exp_known,
                    direction="UNDER",
                    confidence="UNIT_INFERRED",
                    units=units_by_member.get(member, []),
                    reference_source=ref_source,
                )
            )
        else:
            attrs.append(
                MemberAttribution(
                    member=member,
                    actual_qty=actual_q,
                    expected_qty=exp_known if exp_known > 0 else None,
                    delta=None,
                    direction="SUSPECTED",
                    confidence="SUSPECTED",
                    units=units_by_member.get(member, []) or unmapped_units,
                    reference_source=ref_source,
                )
            )
    return attrs


def analyze_bom_cttt_total(
    bom_path: str | Path,
    reference_mode: str = "both",
) -> CtttTotalAnalysisReport:
    """Read BOM_*.xlsm in read-only mode and produce live CTTT_Total & member attribution analysis."""
    path = Path(bom_path)
    if not path.is_file():
        raise FileNotFoundError(f"Workbook not found: {path}")

    ref_mode = reference_mode if reference_mode in ("both", "r3", "plm") else "both"
    stat = path.stat()

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        sheet_names = set(wb.sheetnames)
        if "CTTT" in sheet_names:
            cttt_entries_map, cttt_qty_map, cttt_names, member_qty_by_code, cttt_exp_map = _read_cttt_sheet(
                wb["CTTT"]
            )
        else:
            cttt_entries_map, cttt_qty_map, cttt_names, member_qty_by_code, cttt_exp_map = {}, {}, {}, {}, {}

        has_plm = "PLM" in sheet_names
        if has_plm:
            plm_qty_map, plm_present, plm_occs_map, plm_names, plm_exp_map = _read_plm_sheet(wb["PLM"])
        else:
            plm_qty_map, plm_present, plm_occs_map, plm_names, plm_exp_map = {}, set(), {}, {}, {}

        has_r3 = "R3" in sheet_names
        if has_r3:
            r3_qty_map, r3_present, r3_occs_map, r3_names = _read_r3_sheet(wb["R3"])
        else:
            r3_qty_map, r3_present, r3_occs_map, r3_names = {}, set(), {}, {}

        col_k_exp_map = _read_cttt_total_explanations(wb["CTTT_Total"]) if "CTTT_Total" in sheet_names else {}
    finally:
        wb.close()

    # Learn Unit -> Member ownership from both R3 and PLM
    r3_l2_map, r3_l3_map = _learn_unit_ownership(r3_occs_map, member_qty_by_code)
    plm_l2_map, plm_l3_map = _learn_unit_ownership(plm_occs_map, member_qty_by_code)

    for occs in r3_occs_map.values():
        _resolve_occurrence_owners(occs, r3_l2_map, r3_l3_map)
    for occs in plm_occs_map.values():
        _resolve_occurrence_owners(occs, plm_l2_map, plm_l3_map)

    all_codes_ordered = list(cttt_qty_map.keys())
    if ref_mode == "r3":
        ref_missing_pool = set(r3_qty_map.keys()) - set(cttt_qty_map.keys())
        extra_missing_codes = [c for c in sorted(ref_missing_pool) if r3_qty_map.get(c, 0.0) > _TOLERANCE]
    elif ref_mode == "plm":
        ref_missing_pool = set(plm_qty_map.keys()) - set(cttt_qty_map.keys())
        extra_missing_codes = [c for c in sorted(ref_missing_pool) if plm_qty_map.get(c, 0.0) > _TOLERANCE]
    else:
        ref_missing_pool = (set(r3_qty_map.keys()) | set(plm_qty_map.keys())) - set(cttt_qty_map.keys())
        extra_missing_codes = [
            c for c in sorted(ref_missing_pool)
            if r3_qty_map.get(c, 0.0) > _TOLERANCE or plm_qty_map.get(c, 0.0) > _TOLERANCE
        ]
    all_codes = all_codes_ordered + extra_missing_codes

    rows: list[CtttTotalPartRow] = []
    for code in all_codes:
        in_cttt = code in cttt_qty_map
        cttt_qty = cttt_qty_map.get(code, 0.0)
        r3_qty = r3_qty_map.get(code) if code in r3_present else None
        plm_qty = plm_qty_map.get(code) if code in plm_present else None

        if has_r3:
            if r3_qty is None:
                kq_r3 = "#N/A"
                diff_r3 = None
            else:
                diff_r3 = cttt_qty - r3_qty
                kq_r3 = "OK" if abs(diff_r3) < _TOLERANCE else "NG"
        else:
            kq_r3 = "OK"
            diff_r3 = None

        if has_plm:
            if plm_qty is None:
                kq_plm = "#N/A"
                diff_plm = None
            else:
                diff_plm = cttt_qty - plm_qty
                kq_plm = "OK" if abs(diff_plm) < _TOLERANCE else "NG"
        else:
            kq_plm = "OK"
            diff_plm = None

        if ref_mode == "r3":
            overall_check = "OK" if kq_r3 == "OK" else "NG"
        elif ref_mode == "plm":
            overall_check = "OK" if kq_plm == "OK" else "NG"
        else:
            overall_check = "OK" if (kq_r3 == "OK" and kq_plm == "OK") else "NG"

        # Classify discrepancy type
        if not in_cttt:
            discrepancy_type = "MISSING_ZERO"
        elif overall_check == "OK":
            discrepancy_type = "OK"
        elif ref_mode == "r3":
            if kq_r3 == "#N/A":
                discrepancy_type = "MISSING_IN_R3"
            else:
                discrepancy_type = "OVER" if (diff_r3 or 0.0) > 0 else "UNDER"
        elif ref_mode == "plm":
            if kq_plm == "#N/A":
                discrepancy_type = "MISSING_IN_PLM"
            else:
                discrepancy_type = "OVER" if (diff_plm or 0.0) > 0 else "UNDER"
        else:
            # Both R3 & PLM checked
            if kq_r3 == "#N/A" and kq_plm == "OK":
                discrepancy_type = "MISSING_IN_R3"
            elif kq_plm == "#N/A" and kq_r3 == "OK":
                discrepancy_type = "MISSING_IN_PLM"
            elif kq_r3 == "#N/A" and kq_plm == "#N/A":
                discrepancy_type = "MISSING_IN_R3"
            elif kq_r3 == "#N/A" and kq_plm == "NG":
                discrepancy_type = "OVER" if (diff_plm or 0.0) > 0 else "UNDER"
            elif kq_plm == "#N/A" and kq_r3 == "NG":
                discrepancy_type = "OVER" if (diff_r3 or 0.0) > 0 else "UNDER"
            elif r3_qty is not None and plm_qty is not None and abs(r3_qty - plm_qty) >= _TOLERANCE:
                if kq_r3 == "OK" or kq_plm == "OK":
                    discrepancy_type = "REF_MISMATCH"
                elif cttt_qty > max(r3_qty, plm_qty) + _TOLERANCE:
                    discrepancy_type = "OVER"
                elif cttt_qty < min(r3_qty, plm_qty) - _TOLERANCE:
                    discrepancy_type = "UNDER"
                else:
                    discrepancy_type = "REF_MISMATCH"
            else:
                d_val = diff_r3 if diff_r3 is not None else (diff_plm or 0.0)
                discrepancy_type = "OVER" if d_val > 0 else "UNDER"

        r3_occs = r3_occs_map.get(code, [])
        plm_occs = plm_occs_map.get(code, [])
        all_members = member_qty_by_code.get(code, {})
        ref_src, ref_q, ref_occs = _choose_reference_baseline(
            ref_mode, cttt_qty, r3_qty, plm_qty, kq_r3, kq_plm, r3_occs, plm_occs
        )
        attributions = _infer_member_attributions(
            in_cttt=in_cttt,
            cttt_qty=cttt_qty,
            all_members=all_members,
            discrepancy_type=discrepancy_type,
            ref_source=ref_src,
            ref_qty=ref_q,
            ref_occs=ref_occs,
        )

        part_name = cttt_names.get(code) or r3_names.get(code) or plm_names.get(code) or ""
        rows.append(
            CtttTotalPartRow(
                part_code=code,
                part_name=part_name,
                cttt_qty=cttt_qty,
                r3_qty=r3_qty,
                plm_qty=plm_qty,
                kq_r3=kq_r3,
                kq_plm=kq_plm,
                overall_check=overall_check,
                diff_r3=diff_r3,
                diff_plm=diff_plm,
                discrepancy_type=discrepancy_type,
                in_cttt=in_cttt,
                all_members=all_members,
                attributions=attributions,
                cttt_entries=cttt_entries_map.get(code, []),
                r3_occurrences=r3_occs,
                plm_occurrences=plm_occs,
                explanation_col_k=col_k_exp_map.get(code, ""),
                explanation_cttt=cttt_exp_map.get(code, ""),
                explanation_plm=plm_exp_map.get(code, ""),
            )
        )

    # Build per-member scorecard
    owned_units_by_member: dict[str, list[str]] = defaultdict(list)
    for unit_name, (owner, purity, count) in sorted(
        list(r3_l2_map.items()) + list(plm_l2_map.items()),
        key=lambda kv: (-kv[1][2], kv[0]),
    ):
        if purity >= _MIN_UNIT_PURITY and count >= 2:
            if unit_name not in owned_units_by_member[owner]:
                owned_units_by_member[owner].append(unit_name)

    member_stats: dict[str, MemberDiscrepancySummary] = {}

    def _get_summary(m_name: str) -> MemberDiscrepancySummary:
        if m_name not in member_stats:
            member_stats[m_name] = MemberDiscrepancySummary(
                member=m_name,
                owned_units=owned_units_by_member.get(m_name, []),
            )
        return member_stats[m_name]

    for row_obj in rows:
        for m_name in row_obj.all_members:
            _get_summary(m_name).total_parts_entered += 1

        is_confirmed_over_under = row_obj.discrepancy_type in ("OVER", "UNDER", "MISSING_ZERO")
        for attr in row_obj.attributions:
            if attr.direction == "OK":
                continue
            ms = _get_summary(attr.member)
            if not row_obj.in_cttt:
                if attr.direction == "UNDER":
                    ms.missing_zero_count += 1
                else:
                    ms.suspected_count += 1
            elif is_confirmed_over_under and attr.direction == "OVER":
                ms.over_count += 1
                ms.over_total_qty += abs(attr.delta or 0.0)
            elif is_confirmed_over_under and attr.direction == "UNDER":
                ms.under_count += 1
                ms.under_total_qty += abs(attr.delta or 0.0)
            else:
                # SUSPECTED or REF_MISMATCH (R3 != PLM, CTTT matches one source)
                ms.suspected_count += 1
            if row_obj.part_code not in ms.part_codes:
                ms.part_codes.append(row_obj.part_code)

    member_summaries = sorted(
        member_stats.values(),
        key=lambda s: (-(s.over_count + s.under_count), -s.suspected_count, -s.missing_zero_count, s.member.lower()),
    )

    cttt_rows = [r for r in rows if r.in_cttt]
    kpi = {
        "total_cttt_parts": len(cttt_rows),
        "ok_count": sum(1 for r in cttt_rows if r.overall_check == "OK"),
        "ng_count": sum(1 for r in cttt_rows if r.overall_check == "NG"),
        "over_count": sum(1 for r in cttt_rows if r.discrepancy_type == "OVER"),
        "under_count": sum(1 for r in cttt_rows if r.discrepancy_type == "UNDER"),
        "missing_zero_count": sum(1 for r in rows if not r.in_cttt),
        "unexplained_ng_count": 0,
    }

    report = CtttTotalAnalysisReport(
        bom_path=path,
        mtime=stat.st_mtime,
        file_size=stat.st_size,
        reference_mode=ref_mode,
        has_plm=has_plm,
        has_r3=has_r3,
        rows=rows,
        member_summaries=member_summaries,
        unit_ownership_r3=r3_l2_map,
        unit_ownership_plm=plm_l2_map,
        kpi=kpi,
    )
    recompute_report_explanation_stats(report)
    return report


def recompute_report_explanation_stats(report: CtttTotalAnalysisReport) -> None:
    """Recompute KPI and per-member unexplained NG counts from current row explanations."""
    report.kpi["unexplained_ng_count"] = sum(
        1 for r in report.rows if r.in_cttt and r.overall_check == "NG" and not r.combined_explanation
    )
    by_member = {ms.member: ms for ms in report.member_summaries}
    for ms in report.member_summaries:
        ms.unexplained_ng_count = 0

    for row_obj in report.rows:
        if row_obj.combined_explanation:
            continue
        for attr in row_obj.attributions:
            if attr.direction == "OK":
                continue
            ms = by_member.get(attr.member)
            if ms is not None:
                ms.unexplained_ng_count += 1


def export_cttt_total_analysis_to_excel(
    report: CtttTotalAnalysisReport,
    out_path: str | Path,
    rows_to_export: list[CtttTotalPartRow] | None = None,
) -> Path:
    """Export Member Scorecard and CTTT_Total discrepancies to a formatted 2-sheet Excel workbook."""
    target = Path(out_path)
    target.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()
    header_fill = PatternFill(start_color="1E3A5F", end_color="1E3A5F", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    thin = Side(border_style="thin", color="CBD5E1")
    border_thin = Border(left=thin, right=thin, top=thin, bottom=thin)
    align_center = Alignment(horizontal="center", vertical="center")

    # Sheet 1: Tong_Hop_Phu_Trach
    ws_m = wb.active
    ws_m.title = "Tong_Hop_Phu_Trach"
    m_headers = [
        "STT",
        "Phụ trách",
        "Cụm Unit chính",
        "Tổng mã nhập",
        "Mã nhập thừa",
        "Tổng SL thừa",
        "Mã nhập thiếu",
        "Tổng SL thiếu",
        "Quên nhập (SL=0)",
        "Cần kiểm tra chéo",
        "NG chưa giải thích",
    ]
    for col_i, h in enumerate(m_headers, start=1):
        c = ws_m.cell(row=1, column=col_i, value=h)
        c.fill = header_fill
        c.font = header_font
        c.alignment = align_center
        c.border = border_thin

    for idx, ms in enumerate(report.member_summaries, start=2):
        vals = [
            idx - 1,
            ms.member,
            ", ".join(ms.owned_units[:4]),
            ms.total_parts_entered,
            ms.over_count,
            ms.over_total_qty,
            ms.under_count,
            ms.under_total_qty,
            ms.missing_zero_count,
            ms.suspected_count,
            ms.unexplained_ng_count,
        ]
        for col_i, v in enumerate(vals, start=1):
            c = ws_m.cell(row=idx, column=col_i, value=v)
            c.border = border_thin
            if col_i not in (2, 3):
                c.alignment = align_center

    # Sheet 2: Chi_Tiet_CTTT_Total
    ws_d = wb.create_sheet(title="Chi_Tiet_CTTT_Total")
    d_headers = [
        "Mã linh kiện",
        "Tên linh kiện",
        "SL CTTT",
        "SL R3",
        "Δ R3",
        "SL PLM",
        "Δ PLM",
        "Check",
        "Phân loại",
        "Phụ trách thừa/thiếu",
        "Tất cả phụ trách nhập",
        "Giải thích",
    ]
    for col_i, h in enumerate(d_headers, start=1):
        c = ws_d.cell(row=1, column=col_i, value=h)
        c.fill = header_fill
        c.font = header_font
        c.alignment = align_center
        c.border = border_thin

    export_rows = rows_to_export if rows_to_export is not None else [r for r in report.rows if r.overall_check == "NG"]
    for idx, row_obj in enumerate(export_rows, start=2):
        vals = [
            row_obj.part_code,
            row_obj.part_name,
            row_obj.cttt_qty,
            row_obj.r3_qty if row_obj.r3_qty is not None else "#N/A",
            row_obj.diff_r3 if row_obj.diff_r3 is not None else "#N/A",
            row_obj.plm_qty if row_obj.plm_qty is not None else "#N/A",
            row_obj.diff_plm if row_obj.diff_plm is not None else "#N/A",
            row_obj.overall_check,
            row_obj.discrepancy_type,
            row_obj.attributed_members_display,
            row_obj.all_members_display,
            row_obj.combined_explanation,
        ]
        for col_i, v in enumerate(vals, start=1):
            c = ws_d.cell(row=idx, column=col_i, value=v)
            c.border = border_thin

    for ws_curr in (ws_m, ws_d):
        for col_idx in range(1, ws_curr.max_column + 1):
            col_let = get_column_letter(col_idx)
            max_len = max(
                len(str(ws_curr.cell(row=r, column=col_idx).value or ""))
                for r in range(1, min(ws_curr.max_row + 1, 150))
            )
            ws_curr.column_dimensions[col_let].width = min(max(max_len + 4, 12), 45)
        ws_curr.auto_filter.ref = f"A1:{get_column_letter(ws_curr.max_column)}{max(ws_curr.max_row, 2)}"

    wb.save(target)
    wb.close()
    return target


def _check_bom_writable(path: Path) -> str | None:
    """Check whether BOM workbook exists and is not write-locked by another process."""
    if not path.is_file():
        return f"File does not exist: {path}"
    try:
        with open(path, "r+b"):
            return None
    except PermissionError:
        return f"File is currently locked/opened by another program: {path.name}"
    except OSError as exc:
        return f"Cannot open file for writing ({path.name}): {exc}"


def _write_col_k_via_excel_com(
    excel: Any,
    bom_p: Path,
    normalized_updates: dict[str, str],
) -> CtttColKWriteResult:
    """Write Column K cells via Windows Excel COM (preserves VBA macros, PivotTables, and formulas)."""
    wb_com = None
    try:
        wb_com = excel.Workbooks.Open(str(bom_p.resolve()), UpdateLinks=0, ReadOnly=False)
        ws_target = None
        for ws in wb_com.Worksheets:
            if str(ws.Name).strip().upper() == "CTTT_TOTAL":
                ws_target = ws
                break
        if ws_target is None:
            return CtttColKWriteResult(
                bom_path=bom_p,
                error="Sheet 'CTTT_Total' not found in workbook.",
            )

        raw_hdr = ws_target.Range(ws_target.Cells(1, 1), ws_target.Cells(1, 15)).Value
        hdr_tuple = tuple(raw_hdr[0]) if isinstance(raw_hdr, tuple) and raw_hdr and isinstance(raw_hdr[0], tuple) else ()
        col_k, need_header = _detect_cttt_total_col_k(hdr_tuple)

        last_row = int(ws_target.Cells(ws_target.Rows.Count, 1).End(-4162).Row)  # xlUp
        col_a_values: list[Any] = []
        if last_row >= 2:
            raw_col_a = ws_target.Range(ws_target.Cells(2, 1), ws_target.Cells(last_row, 1)).Value
            if last_row == 2 and not isinstance(raw_col_a, tuple):
                col_a_values = [raw_col_a]
            else:
                col_a_values = [r[0] if isinstance(r, tuple) else r for r in (raw_col_a or ())]

        code_to_rows = _index_col_a_code_rows(col_a_values, start_row=2)
        updated_codes = [c for c in normalized_updates if c in code_to_rows]
        skipped_codes = [c for c in normalized_updates if c not in code_to_rows]

        if updated_codes:
            if need_header:
                hdr_cell = ws_target.Cells(1, col_k)
                hdr_cell.Value = _DEFAULT_COL_K_HEADER
                hdr_cell.Font.Bold = True
                hdr_cell.WrapText = True
                try:
                    if float(ws_target.Columns(col_k).ColumnWidth or 0) < 34:
                        ws_target.Columns(col_k).ColumnWidth = 34
                except Exception:
                    pass

            for code in updated_codes:
                val = normalized_updates[code]
                for r_idx in code_to_rows[code]:
                    cell = ws_target.Cells(r_idx, col_k)
                    cell.NumberFormat = "@"
                    if not val:
                        cell.Value = None
                    elif val[0] in _FORMULA_PREFIXES:
                        cell.Value = "'" + val
                    else:
                        cell.Value = val

            wb_com.Save()

        return CtttColKWriteResult(
            bom_path=bom_p,
            updated_count=len(updated_codes),
            updated_codes=updated_codes,
            skipped_codes=skipped_codes,
            used_excel_com=True,
            col_k_index=col_k,
        )
    finally:
        if wb_com is not None:
            try:
                wb_com.Close(SaveChanges=False)
            except Exception:
                pass


def _write_col_k_via_openpyxl(
    bom_p: Path,
    normalized_updates: dict[str, str],
) -> CtttColKWriteResult:
    """Fallback Column K writer preserving VBA macros via openpyxl(..., keep_vba=True)."""
    is_vba = bom_p.suffix.lower() == ".xlsm"
    wb = openpyxl.load_workbook(str(bom_p), keep_vba=is_vba)
    try:
        ws_name = next((s for s in wb.sheetnames if s.strip().upper() == "CTTT_TOTAL"), None)
        if ws_name is None:
            return CtttColKWriteResult(
                bom_path=bom_p,
                error="Sheet 'CTTT_Total' not found in workbook.",
            )
        ws = wb[ws_name]

        hdr_vals = tuple(ws.cell(row=1, column=c_i).value for c_i in range(1, 16))
        col_k, need_header = _detect_cttt_total_col_k(hdr_vals)

        col_a_values = [ws.cell(row=r_idx, column=1).value for r_idx in range(2, ws.max_row + 1)]
        code_to_rows = _index_col_a_code_rows(col_a_values, start_row=2)
        updated_codes = [c for c in normalized_updates if c in code_to_rows]
        skipped_codes = [c for c in normalized_updates if c not in code_to_rows]

        if updated_codes:
            if need_header:
                hc = ws.cell(row=1, column=col_k, value=_DEFAULT_COL_K_HEADER)
                hc.font = Font(name="Calibri", size=11, bold=True)
                hc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                thin = Side(border_style="thin", color="000000")
                hc.border = Border(left=thin, right=thin, top=thin, bottom=thin)
                col_let = get_column_letter(col_k)
                if (ws.column_dimensions[col_let].width or 0) < 34:
                    ws.column_dimensions[col_let].width = 34

            for code in updated_codes:
                val = normalized_updates[code]
                for r_idx in code_to_rows[code]:
                    cell = ws.cell(row=r_idx, column=col_k)
                    cell.number_format = "@"
                    if not val:
                        cell.value = None
                    else:
                        cell.value = val
                        if val[0] in ("=", "+", "-", "@"):
                            cell.data_type = "s"

            wb.save(str(bom_p))
            from src.reporting.excel_generator import ensure_valid_xlsm_file

            ensure_valid_xlsm_file(bom_p)

        return CtttColKWriteResult(
            bom_path=bom_p,
            updated_count=len(updated_codes),
            updated_codes=updated_codes,
            skipped_codes=skipped_codes,
            used_excel_com=False,
            col_k_index=col_k,
        )
    finally:
        wb.close()


def save_cttt_total_explanations_to_bom(
    bom_path: str | Path,
    updates: dict[str, str],
    com_session: Any | None = None,
) -> CtttColKWriteResult:
    """Persist edited Column K explanations back into Sheet 'CTTT_Total' of BOM_*.xlsm."""
    bom_p = Path(bom_path)
    normalized: dict[str, str] = {}
    for raw_k, raw_v in (updates or {}).items():
        code = _clean_code(raw_k)
        if code:
            normalized[code] = str(raw_v or "").strip()

    if not normalized:
        return CtttColKWriteResult(bom_path=bom_p)

    lock_err = _check_bom_writable(bom_p)
    if lock_err:
        return CtttColKWriteResult(bom_path=bom_p, error=lock_err)

    if com_session is not None and getattr(com_session, "excel", None) is not None:
        try:
            return _write_col_k_via_excel_com(com_session.excel, bom_p, normalized)
        except Exception as exc:
            logger.warning("Excel COM Col K write failed for %s (%s); falling back to openpyxl.", bom_p.name, exc)
    else:
        from src.reporting.form_ssbom_builder import FormSsbomBatchSession

        with FormSsbomBatchSession() as own_session:
            if own_session.excel is not None:
                try:
                    return _write_col_k_via_excel_com(own_session.excel, bom_p, normalized)
                except Exception as exc:
                    logger.warning(
                        "Excel COM Col K write failed for %s (%s); falling back to openpyxl.",
                        bom_p.name,
                        exc,
                    )

    try:
        return _write_col_k_via_openpyxl(bom_p, normalized)
    except Exception as exc:
        logger.error("Failed to save Col K explanations to %s: %s", bom_p, exc)
        return CtttColKWriteResult(bom_path=bom_p, error=str(exc))
